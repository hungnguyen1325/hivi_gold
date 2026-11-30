Imports System.IO.Ports

''' <summary>
''' Cấu hình cổng nối tiếp dùng chung cho màn hình thiết lập và màn hình nhập cân.
''' </summary>
Friend NotInheritable Class ScaleSerialConnection
    Private Sub New()
    End Sub

    Public Shared Sub Configure(ByVal port As SerialPort, _
                                ByVal portName As String, _
                                ByVal baudRate As Integer, _
                                ByVal dataBits As Integer, _
                                ByVal parity As Parity, _
                                ByVal stopBits As StopBits)
        If port Is Nothing Then Throw New ArgumentNullException("port")
        If String.IsNullOrEmpty(portName) Then Throw New ArgumentException("Chưa chọn cổng COM.", "portName")

        port.PortName = portName.Trim()
        port.BaudRate = If(baudRate > 0, baudRate, 9600)
        port.DataBits = NormalizeDataBits(dataBits)
        port.Parity = parity
        port.StopBits = NormalizeStopBits(port.DataBits, stopBits)
        port.Handshake = Handshake.None

        ' Cân gửi dữ liệu liên tục không dùng bắt tay phần cứng. Một số driver
        ' USB-COM không hỗ trợ ép RTS/DTR và trả ERROR_INVALID_PARAMETER khi Open().
        port.RtsEnable = False
        port.DtrEnable = False
        port.ReadTimeout = 500
    End Sub

    Private Shared Function NormalizeDataBits(ByVal dataBits As Integer) As Integer
        If dataBits < 5 OrElse dataBits > 8 Then Return 8
        Return dataBits
    End Function

    Private Shared Function NormalizeStopBits(ByVal dataBits As Integer, ByVal stopBits As StopBits) As StopBits
        If stopBits = StopBits.None Then Return StopBits.One

        ' Windows không chấp nhận 5 data bits + 2 stop bits, hoặc
        ' 6/7/8 data bits + 1.5 stop bits.
        If dataBits = 5 AndAlso stopBits = StopBits.Two Then Return StopBits.One
        If dataBits <> 5 AndAlso stopBits = StopBits.OnePointFive Then Return StopBits.One

        Return stopBits
    End Function
End Class

