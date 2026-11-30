Imports System.ComponentModel
Imports System.IO
Imports System.IO.Ports
Imports System.Runtime.InteropServices
Imports System.Text

''' <summary>
''' Cổng COM dành cho cân. Ưu tiên SerialPort của .NET và tự chuyển sang
''' Win32 khi driver USB-COM cũ từ chối bước SetupComm của .NET.
''' </summary>
Friend NotInheritable Class ScaleSerialPort
    Private ReadOnly _managedPort As New SerialPort()
    Private _nativeHandle As IntPtr = INVALID_HANDLE_VALUE
    Private _portName As String = ""
    Private _baudRate As Integer = 4800
    Private _dataBits As Integer = 8
    Private _parity As Parity = Parity.None
    Private _stopBits As StopBits = StopBits.One
    Private _usingDriverSettings As Boolean = False

    Public Sub Configure(ByVal portName As String, _
                         ByVal baudRate As Integer, _
                         ByVal dataBits As Integer, _
                         ByVal parity As Parity, _
                         ByVal stopBits As StopBits)
        ScaleSerialConnection.Configure(_managedPort, portName, baudRate, dataBits, parity, stopBits)

        _portName = _managedPort.PortName
        _baudRate = _managedPort.BaudRate
        _dataBits = _managedPort.DataBits
        _parity = _managedPort.Parity
        _stopBits = _managedPort.StopBits
    End Sub

    Public ReadOnly Property BaudRate() As Integer
        Get
            Return _baudRate
        End Get
    End Property

    Public ReadOnly Property DataBits() As Integer
        Get
            Return _dataBits
        End Get
    End Property

    Public ReadOnly Property StopBits() As StopBits
        Get
            Return _stopBits
        End Get
    End Property

    Public ReadOnly Property IsOpen() As Boolean
        Get
            Return _managedPort.IsOpen OrElse IsNativeOpen()
        End Get
    End Property

    Public ReadOnly Property UsingDriverSettings() As Boolean
        Get
            Return _usingDriverSettings
        End Get
    End Property

    Public Sub Open()
        Close()
        _usingDriverSettings = False

        Try
            _managedPort.Open()
            Return
        Catch managedError As IOException
            ' Một số driver USB-COM mở được bằng Hercules nhưng từ chối
            ' SetupComm/DCB do System.IO.Ports tạo. Thử lại bằng Win32 thuần.
            Try
                If _managedPort.IsOpen Then _managedPort.Close()
            Catch
            End Try

            Try
                OpenNative()
                Return
            Catch nativeError As Exception
                Throw New IOException(managedError.Message & vbCrLf & _
                                      "Mở tương thích Win32 cũng thất bại: " & nativeError.Message, nativeError)
            End Try
        End Try
    End Sub

    Public Function ReadExisting() As String
        If _managedPort.IsOpen Then Return _managedPort.ReadExisting()
        If Not IsNativeOpen() Then Return ""

        Dim errors As UInteger = 0UI
        Dim status As New COMSTAT()
        If Not ClearCommError(_nativeHandle, errors, status) Then
            Throw New Win32Exception(Marshal.GetLastWin32Error())
        End If

        If status.cbInQue = 0UI Then Return ""

        Dim count As Integer = CInt(Math.Min(status.cbInQue, 4096UI))
        Dim buffer(count - 1) As Byte
        Dim bytesRead As UInteger = 0UI
        If Not ReadFile(_nativeHandle, buffer, CUInt(buffer.Length), bytesRead, IntPtr.Zero) Then
            Throw New Win32Exception(Marshal.GetLastWin32Error())
        End If

        If bytesRead = 0UI Then Return ""
        Return Encoding.ASCII.GetString(buffer, 0, CInt(bytesRead))
    End Function

    Public Sub Close()
        Try
            If _managedPort.IsOpen Then _managedPort.Close()
        Catch
        End Try

        If IsNativeOpen() Then
            CloseHandle(_nativeHandle)
            _nativeHandle = INVALID_HANDLE_VALUE
        End If
    End Sub

    Private Function IsNativeOpen() As Boolean
        Return _nativeHandle <> IntPtr.Zero AndAlso _nativeHandle <> INVALID_HANDLE_VALUE
    End Function

    Private Sub OpenNative()
        Dim devicePath As String = "\\.\" & _portName
        Dim handle As IntPtr = CreateFile(devicePath, GENERIC_READ Or GENERIC_WRITE, 0UI, IntPtr.Zero, OPEN_EXISTING, 0UI, IntPtr.Zero)
        If handle = INVALID_HANDLE_VALUE Then
            Throw New Win32Exception(Marshal.GetLastWin32Error())
        End If

        Try
            Dim state As New DCB()
            state.DCBlength = CUInt(Marshal.SizeOf(GetType(DCB)))
            If Not GetCommState(handle, state) Then
                Throw CreateWin32StepError("GetCommState")
            End If

            state.BaudRate = CUInt(_baudRate)
            state.ByteSize = CByte(_dataBits)
            state.Parity = CByte(_parity)
            state.StopBits = ToNativeStopBits(_stopBits)
            ' Một số driver trả cả hai ký tự bằng 0. SetCommState của Windows
            ' luôn từ chối XON = XOFF, kể cả khi XON/XOFF đang tắt.
            state.XonChar = &H11
            state.XoffChar = &H13
            state.EofChar = &H1A

            ' Tạo DCB sạch: các bit/field dành riêng bắt buộc bằng 0. Một số
            ' driver trả dữ liệu riêng trong GetCommState rồi lại từ chối chính
            ' dữ liệu đó khi SetCommState được gọi lại.
            state.Flags = &H1UI
            If _parity <> Parity.None Then state.Flags = state.Flags Or &H2UI
            state.wReserved = 0US
            state.wReserved1 = 0US

            If Not SetCommState(handle, state) Then
                Dim setStateError As Integer = Marshal.GetLastWin32Error()
                If setStateError = 87 Then
                    ' Driver không nhận toàn bộ DCB. Thử đặt riêng Baud bằng
                    ' IOCTL để giá trị người dùng chọn trong ComboBox vẫn có hiệu lực.
                    _usingDriverSettings = Not TryApplyNativeBaudAndLineSettings(handle)
                Else
                    Throw CreateWin32StepError("SetCommState", setStateError)
                End If
            End If

            ' Không gọi SetupComm/SetCommTimeouts: một số driver USB-COM cũ
            ' báo ERROR_INVALID_PARAMETER ở các lệnh tùy chọn này. ReadExisting
            ' dùng ClearCommError để chỉ ReadFile khi chắc chắn đã có dữ liệu.
            PurgeComm(handle, PURGE_RXCLEAR Or PURGE_TXCLEAR)
            _nativeHandle = handle
        Catch
            CloseHandle(handle)
            Throw
        End Try
    End Sub

    Private Function TryApplyNativeBaudAndLineSettings(ByVal handle As IntPtr) As Boolean
        Try
            Dim bytesReturned As UInteger = 0UI
            Dim baudBuffer As Byte() = BitConverter.GetBytes(CUInt(_baudRate))
            If Not DeviceIoControl(handle, IOCTL_SERIAL_SET_BAUD_RATE, baudBuffer, CUInt(baudBuffer.Length), IntPtr.Zero, 0UI, bytesReturned, IntPtr.Zero) Then
                Return False
            End If

            ' SERIAL_LINE_CONTROL: StopBits, Parity, WordLength.
            Dim lineBuffer As Byte() = {ToNativeStopBits(_stopBits), CByte(_parity), CByte(_dataBits)}
            DeviceIoControl(handle, IOCTL_SERIAL_SET_LINE_CONTROL, lineBuffer, CUInt(lineBuffer.Length), IntPtr.Zero, 0UI, bytesReturned, IntPtr.Zero)
            Return True
        Catch
            Return False
        End Try
    End Function

    Private Shared Function CreateWin32StepError(ByVal stepName As String, Optional ByVal errorCode As Integer = -1) As Win32Exception
        If errorCode < 0 Then errorCode = Marshal.GetLastWin32Error()
        Return New Win32Exception(errorCode, stepName & " (Win32 " & errorCode.ToString() & "): " & New Win32Exception(errorCode).Message)
    End Function

    Private Shared Function ToNativeStopBits(ByVal value As StopBits) As Byte
        Select Case value
            Case StopBits.OnePointFive
                Return 1
            Case StopBits.Two
                Return 2
            Case Else
                Return 0
        End Select
    End Function

    Private Shared ReadOnly INVALID_HANDLE_VALUE As New IntPtr(-1)
    Private Const GENERIC_READ As UInteger = &H80000000UI
    Private Const GENERIC_WRITE As UInteger = &H40000000UI
    Private Const OPEN_EXISTING As UInteger = 3UI
    Private Const PURGE_TXCLEAR As UInteger = &H4UI
    Private Const PURGE_RXCLEAR As UInteger = &H8UI
    Private Const IOCTL_SERIAL_SET_BAUD_RATE As UInteger = &H1B0004UI
    Private Const IOCTL_SERIAL_SET_LINE_CONTROL As UInteger = &H1B000CUI

    <StructLayout(LayoutKind.Sequential)> _
    Private Structure DCB
        Public DCBlength As UInteger
        Public BaudRate As UInteger
        Public Flags As UInteger
        Public wReserved As UShort
        Public XonLim As UShort
        Public XoffLim As UShort
        Public ByteSize As Byte
        Public Parity As Byte
        Public StopBits As Byte
        Public XonChar As Byte
        Public XoffChar As Byte
        Public ErrorChar As Byte
        Public EofChar As Byte
        Public EvtChar As Byte
        Public wReserved1 As UShort
    End Structure

    <StructLayout(LayoutKind.Sequential)> _
    Private Structure COMSTAT
        Public Flags As UInteger
        Public cbInQue As UInteger
        Public cbOutQue As UInteger
    End Structure

    <DllImport("kernel32.dll", CharSet:=CharSet.Auto, SetLastError:=True)> _
    Private Shared Function CreateFile(ByVal fileName As String, _
                                       ByVal desiredAccess As UInteger, _
                                       ByVal shareMode As UInteger, _
                                       ByVal securityAttributes As IntPtr, _
                                       ByVal creationDisposition As UInteger, _
                                       ByVal flagsAndAttributes As UInteger, _
                                       ByVal templateFile As IntPtr) As IntPtr
    End Function

    <DllImport("kernel32.dll", SetLastError:=True)> _
    Private Shared Function GetCommState(ByVal handle As IntPtr, ByRef state As DCB) As Boolean
    End Function

    <DllImport("kernel32.dll", SetLastError:=True)> _
    Private Shared Function SetCommState(ByVal handle As IntPtr, ByRef state As DCB) As Boolean
    End Function

    <DllImport("kernel32.dll", SetLastError:=True)> _
    Private Shared Function ClearCommError(ByVal handle As IntPtr, ByRef errors As UInteger, ByRef status As COMSTAT) As Boolean
    End Function

    <DllImport("kernel32.dll", SetLastError:=True)> _
    Private Shared Function ReadFile(ByVal handle As IntPtr, _
                                     ByVal buffer As Byte(), _
                                     ByVal bytesToRead As UInteger, _
                                     ByRef bytesRead As UInteger, _
                                     ByVal overlapped As IntPtr) As Boolean
    End Function

    <DllImport("kernel32.dll", SetLastError:=True)> _
    Private Shared Function PurgeComm(ByVal handle As IntPtr, ByVal flags As UInteger) As Boolean
    End Function

    <DllImport("kernel32.dll", SetLastError:=True)> _
    Private Shared Function DeviceIoControl(ByVal deviceHandle As IntPtr, _
                                            ByVal controlCode As UInteger, _
                                            ByVal inBuffer As Byte(), _
                                            ByVal inBufferSize As UInteger, _
                                            ByVal outBuffer As IntPtr, _
                                            ByVal outBufferSize As UInteger, _
                                            ByRef bytesReturned As UInteger, _
                                            ByVal overlapped As IntPtr) As Boolean
    End Function

    <DllImport("kernel32.dll", SetLastError:=True)> _
    Private Shared Function CloseHandle(ByVal handle As IntPtr) As Boolean
    End Function
End Class

