Imports System.Data.SqlClient
Imports System.Data.SQLite
Imports System.Globalization
Imports System.IO.Ports
Imports System.Text
Imports System.Text.RegularExpressions
Imports Microsoft.VisualBasic.CompilerServices
Imports hg3.hg3

Public Class FrmConfig
    Private sConn As SQLiteConnection
    Private aConn As SqlConnection
    Private oOption As Collection
    Private oVar As Collection

    Private _testBuffer As String = ""
    Private ReadOnly _scalePort As New ScaleSerialPort()
    Private _savedBaudRate As Integer = 4800
    Private _savedParity As String = "None"
    Private _savedDataBits As Integer = 8
    Private _savedStopBits As String = "One"
    Private _loadingInformation As Boolean = False

    Private _lastValue As Decimal = -1D
    Private _consecutiveCount As Integer = 0

    Private Shared ReadOnly ScaleRegex As New Regex("[-+]?\s*(\d+(?:[.,]\d+)?)", RegexOptions.Compiled)

    Public Sub New()
        InitializeComponent()
    End Sub

    Public Sub New(ByVal sysConn As SQLiteConnection, ByVal appConn As SqlConnection, ByVal oOptions As Collection, ByVal oVars As Collection)
        InitializeComponent()
        sConn = sysConn
        aConn = appConn
        oOption = oOptions
        oVar = oVars
    End Sub

    Private Sub FrmConfig_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        If Me.DesignMode OrElse System.ComponentModel.LicenseManager.UsageMode = System.ComponentModel.LicenseUsageMode.Designtime Then Return
        Me.LoadInformation()
    End Sub

    Private Sub LoadInformation()
        _loadingInformation = True
        Try
            RefreshPortList()
            LoadBaudRates()

            Dim savedPort As String = GetOptionValue("Scale_portcom", "")
            SelectComPort(savedPort)

            Dim weighStr As String = GetOptionValue("Scale_weigh", "1")
            Dim weighVal As Decimal = 1D
            If Decimal.TryParse(weighStr.Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, weighVal) Then
                nWeigh.Value = weighVal
            Else
                nWeigh.Value = 1D
            End If

            Dim baudStr As String = GetOptionValue("Scale_baudrate", "4800")
            Integer.TryParse(baudStr, _savedBaudRate)
            If _savedBaudRate <= 0 Then _savedBaudRate = 4800
            SelectBaudRate(_savedBaudRate)

            _savedParity = GetOptionValue("Scale_parity", "None")
            Dim dbStr As String = GetOptionValue("Scale_databits", "8")
            Integer.TryParse(dbStr, _savedDataBits)
            If _savedDataBits <= 0 Then _savedDataBits = 8

            _savedStopBits = GetOptionValue("Scale_stopbits", "One")

        Catch ex As Exception
        Finally
            _loadingInformation = False
        End Try
    End Sub

    Private Sub LoadBaudRates()
        cbBaudRate.Items.Clear()
        Dim baudRates As Integer() = {1200, 2400, 4800, 9600, 19200, 38400, 57600, 115200}
        For Each baudRate As Integer In baudRates
            cbBaudRate.Items.Add(baudRate.ToString())
        Next
    End Sub

    Private Sub SelectBaudRate(ByVal baudRate As Integer)
        Dim baudText As String = baudRate.ToString()
        For i As Integer = 0 To cbBaudRate.Items.Count - 1
            If cbBaudRate.Items(i).ToString() = baudText Then
                cbBaudRate.SelectedIndex = i
                Return
            End If
        Next

        cbBaudRate.Items.Add(baudText)
        cbBaudRate.SelectedItem = baudText
    End Sub

    Private Sub cbBaudRate_SelectedIndexChanged(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cbBaudRate.SelectedIndexChanged
        If _loadingInformation Then Return

        Dim selectedBaudRate As Integer
        If Not Integer.TryParse(cbBaudRate.Text, selectedBaudRate) OrElse selectedBaudRate <= 0 Then Return
        _savedBaudRate = selectedBaudRate

        ' Nếu đang test cân thì đổi Baud phải đóng/mở lại cổng ngay;
        ' cổng COM đang mở không tự nhận cấu hình mới chỉ vì ComboBox đổi.
        If _scalePort.IsOpen Then
            StopTest()
            StartTest()
        Else
            lblTrangThai.Text = "Trạng thái: Đã chọn Baud " & _savedBaudRate.ToString()
            lblTrangThai.ForeColor = SystemColors.ControlDarkDark
        End If
    End Sub

    Private Sub RefreshPortList()
        cbCOM.Items.Clear()
        Dim ports As String() = SerialPort.GetPortNames()
        Array.Sort(ports)
        For Each port As String In ports
            cbCOM.Items.Add(port)
        Next
        If cbCOM.Items.Count > 0 AndAlso cbCOM.SelectedIndex < 0 Then
            cbCOM.SelectedIndex = 0
        End If
    End Sub

    Private Sub btnRefreshCOM_Click(sender As Object, e As EventArgs) Handles btnRefreshCOM.Click
        Dim curPort As String = cbCOM.Text.Trim()
        RefreshPortList()
        SelectComPort(curPort)
    End Sub

    Private Function GetOptionValue(ByVal optionName As String, ByVal defaultValue As String) As String
        If sConn Is Nothing Then Return defaultValue
        Try
            Dim value As String = sqlite.GetValue(sConn, "Options", "val", "name = '" & optionName.Replace("'", "''") & "'")
            If value Is Nothing OrElse value.Trim() = "" Then
                Return defaultValue
            End If
            Return value.Trim()
        Catch
            Return defaultValue
        End Try
    End Function

    Private Sub SelectComPort(ByVal portName As String)
        If String.IsNullOrEmpty(portName) Then Return

        For i As Integer = 0 To cbCOM.Items.Count - 1
            If String.Compare(cbCOM.Items(i).ToString(), portName.Trim(), True) = 0 Then
                cbCOM.SelectedIndex = i
                Return
            End If
        Next
        If cbCOM.Items.Count > 0 AndAlso cbCOM.SelectedIndex < 0 Then
            cbCOM.SelectedIndex = 0
        End If
    End Sub

    Private Sub btnConnect_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnConnect.Click
        Try
            If _scalePort.IsOpen Then
                StopTest()
            Else
                StartTest()
            End If
        Catch ex As Exception
            msg.Alert("Lỗi khi kết nối cân: " & ex.Message)
            StopTest()
        End Try
    End Sub

    Private Sub StartTest()
        Dim portName As String = cbCOM.Text.Trim()
        If String.IsNullOrEmpty(portName) Then
            msg.Alert("Vui lòng chọn Cổng COM kết nối cân!")
            Return
        End If

        Dim selectedBaudRate As Integer
        If Not Integer.TryParse(cbBaudRate.Text, selectedBaudRate) OrElse selectedBaudRate <= 0 Then
            msg.Alert("Vui lòng chọn tốc độ Baud hợp lệ!")
            Return
        End If
        _savedBaudRate = selectedBaudRate

        Try
            If _scalePort.IsOpen Then
                _scalePort.Close()
            End If

            _scalePort.Configure(portName, _savedBaudRate, _savedDataBits, ParseParity(_savedParity), ParseStopBits(_savedStopBits))

            ' Lưu lại giá trị đã được hiệu chỉnh để không tái tạo cấu hình COM
            ' không hợp lệ trong lần kết nối sau.
            _savedBaudRate = _scalePort.BaudRate
            _savedDataBits = _scalePort.DataBits
            _savedStopBits = _scalePort.StopBits.ToString()

            _scalePort.Open()

            _testBuffer = ""
            _lastValue = -1D
            _consecutiveCount = 0
            txtGiaTri.Clear()
            txtGiaTri2.Text = "0.0000"
            If _scalePort.UsingDriverSettings Then
                lblTrangThai.Text = "Trạng thái: Đã mở " & portName & " bằng cấu hình driver (yêu cầu " & _savedBaudRate.ToString() & ")"
                lblTrangThai.ForeColor = System.Drawing.Color.DarkOrange
            Else
                lblTrangThai.Text = "Trạng thái: Đang kết nối " & portName & " / " & _savedBaudRate.ToString() & " baud..."
                lblTrangThai.ForeColor = SystemColors.ControlDarkDark
            End If

            Timer1.Interval = 100
            Timer1.Start()

            btnConnect.Text = "Ngắt kết nối"

        Catch ex As Exception
            msg.Alert("Không thể mở cổng " & portName & vbCrLf & ex.Message)
            StopTest()
        End Try
    End Sub

    Private Sub StopTest()
        Try
            Timer1.Stop()
            If _scalePort.IsOpen Then
                _scalePort.Close()
            End If
        Catch
        End Try

        btnConnect.Text = "Test kết nối"
        lblTrangThai.Text = "Trạng thái: Đã ngắt kết nối"
        lblTrangThai.ForeColor = SystemColors.ControlDarkDark
    End Sub

    Private Sub Timer1_Tick(sender As Object, e As EventArgs) Handles Timer1.Tick
        If Not _scalePort.IsOpen Then Return

        Try
            Dim incoming As String = _scalePort.ReadExisting()
            If String.IsNullOrEmpty(incoming) Then Return

            ' Hiển thị trực tiếp 100% dữ liệu thô liên tiếp
            AppendRawTerminal(incoming)

            ' Lưu luồng dữ liệu vào buffer để trích xuất số
            _testBuffer &= incoming
            If _testBuffer.Length > 1024 Then
                _testBuffer = _testBuffer.Substring(_testBuffer.Length - 512)
            End If

            ' Làm sạch toàn bộ ký tự rác, dấu ?, ký tự điều khiển
            Dim cleanBuffer As String = Regex.Replace(_testBuffer, "[\?\x00-\x1F\x7F-\xFF]", "")
            Dim matches As MatchCollection = ScaleRegex.Matches(cleanBuffer)

            If matches.Count > 0 Then
                Dim lastMatch As Match = matches(matches.Count - 1)
                Dim numStr As String = lastMatch.Groups(1).Value.Replace(",", ".")
                Dim rawNum As Decimal = 0

                If Decimal.TryParse(numStr, NumberStyles.Any, CultureInfo.InvariantCulture, rawNum) Then
                    Dim calculated As Decimal = Math.Round(rawNum * nWeigh.Value, 4)
                    txtGiaTri2.Text = calculated.ToString("0.####")

                    ' Kiểm tra cờ báo ổn định (S / ST) trong đoạn chuỗi quanh số đọc được
                    Dim matchIndex As Integer = lastMatch.Index
                    Dim matchLen As Integer = lastMatch.Length
                    Dim tailText As String = ""
                    If matchIndex + matchLen <= cleanBuffer.Length Then
                        tailText = cleanBuffer.Substring(matchIndex + matchLen).Trim()
                        If tailText.Length > 10 Then tailText = tailText.Substring(0, 10)
                    End If

                    Dim isProtocolStable As Boolean = False
                    If tailText.Contains("S") AndAlso Not tailText.Contains("US") AndAlso Not tailText.Contains("U") AndAlso Not tailText.Contains("D") Then
                        isProtocolStable = True
                    ElseIf cleanBuffer.Contains("ST,") OrElse cleanBuffer.Contains("ST ") Then
                        isProtocolStable = True
                    End If

                    ' Kiểm tra bộ lọc chống rung (lặp lại giá trị)
                    If rawNum = _lastValue Then
                        _consecutiveCount += 1
                    Else
                        _lastValue = rawNum
                        _consecutiveCount = 1
                    End If

                    If isProtocolStable OrElse _consecutiveCount >= 3 Then
                        lblTrangThai.Text = "Trạng thái: Ổn định (Cân bằng)"
                        lblTrangThai.ForeColor = System.Drawing.Color.DarkGreen
                    Else
                        lblTrangThai.Text = "Trạng thái: Đang dao động..."
                        lblTrangThai.ForeColor = System.Drawing.Color.DarkOrange
                    End If
                End If
            End If

        Catch ex As Exception
        End Try
    End Sub

    Private Sub AppendRawTerminal(ByVal text As String)
        If String.IsNullOrEmpty(text) Then Return
        If txtGiaTri.TextLength > 6000 Then
            txtGiaTri.Text = txtGiaTri.Text.Substring(txtGiaTri.TextLength - 2500)
        End If
        txtGiaTri.AppendText(text)
        txtGiaTri.SelectionStart = txtGiaTri.TextLength
        txtGiaTri.ScrollToCaret()
    End Sub

    Private Function ParseParity(ByVal p As String) As Parity
        Select Case p.Trim().ToUpper()
            Case "EVEN" : Return Parity.Even
            Case "ODD" : Return Parity.Odd
            Case "MARK" : Return Parity.Mark
            Case "SPACE" : Return Parity.Space
            Case Else : Return Parity.None
        End Select
    End Function

    Private Function ParseStopBits(ByVal s As String) As StopBits
        Select Case s.Trim().ToUpper()
            Case "TWO", "2" : Return StopBits.Two
            Case "ONEPOINTFIVE", "1.5" : Return StopBits.OnePointFive
            Case Else : Return StopBits.One
        End Select
    End Function

    Private Sub cmdOk_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cmdOk.Click
        SaveScaleConfig()
        StopTest()
        Me.DialogResult = Windows.Forms.DialogResult.OK
        Me.Close()
    End Sub

    Private Sub SaveScaleConfig()
        If sConn Is Nothing Then Return

        Dim portName As String = cbCOM.Text.Trim()
        Dim selectedBaudRate As Integer
        If Integer.TryParse(cbBaudRate.Text, selectedBaudRate) AndAlso selectedBaudRate > 0 Then
            _savedBaudRate = selectedBaudRate
        End If
        Dim multiplier As String = nWeigh.Value.ToString(CultureInfo.InvariantCulture)

        Try
            sqlite.SQLExecute(sConn, "DELETE FROM Options WHERE name IN ('Scale_yn', 'Scale_portcom', 'Scale_baudrate', 'Scale_parity', 'Scale_stopbits', 'Scale_databits', 'Scale_replace', 'Scale_weigh', 'Scale_readmode')")

            sqlite.SQLExecute(sConn, "INSERT INTO Options (attribute,name,type,descript,descript2,val,defaul,inputmask,datetime0,datetime2,user_id0,user_id2) VALUES ('1','Scale_yn','C','Kết nối cân','E','1','0','','16/06/2015','16/06/2015',0,0)")
            sqlite.SQLExecute(sConn, "INSERT INTO Options (attribute,name,type,descript,descript2,val,defaul,inputmask,datetime0,datetime2,user_id0,user_id2) VALUES ('1','Scale_portcom','C','Cổng COM kết nối','E','" + portName.Replace("'", "''") + "','COM1','','16/06/2015','16/06/2015',0,0)")
            sqlite.SQLExecute(sConn, "INSERT INTO Options (attribute,name,type,descript,descript2,val,defaul,inputmask,datetime0,datetime2,user_id0,user_id2) VALUES ('1','Scale_baudrate','C','Baudrate kết nối','E','" + _savedBaudRate.ToString() + "','4800','','16/06/2015','16/06/2015',0,0)")
            sqlite.SQLExecute(sConn, "INSERT INTO Options (attribute,name,type,descript,descript2,val,defaul,inputmask,datetime0,datetime2,user_id0,user_id2) VALUES ('1','Scale_parity','C','Parity kết nối','E','" + _savedParity + "','None','','16/06/2015','16/06/2015',0,0)")
            sqlite.SQLExecute(sConn, "INSERT INTO Options (attribute,name,type,descript,descript2,val,defaul,inputmask,datetime0,datetime2,user_id0,user_id2) VALUES ('1','Scale_stopbits','C','Stopbits kết nối','E','" + _savedStopBits + "','One','','16/06/2015','16/06/2015',0,0)")
            sqlite.SQLExecute(sConn, "INSERT INTO Options (attribute,name,type,descript,descript2,val,defaul,inputmask,datetime0,datetime2,user_id0,user_id2) VALUES ('1','Scale_databits','C','Databits kết nối','E','" + _savedDataBits.ToString() + "','8','','16/06/2015','16/06/2015',0,0)")
            sqlite.SQLExecute(sConn, "INSERT INTO Options (attribute,name,type,descript,descript2,val,defaul,inputmask,datetime0,datetime2,user_id0,user_id2) VALUES ('1','Scale_readmode','C','Chế độ đọc dữ liệu','E','ReadExisting','ReadExisting','','16/06/2015','16/06/2015',0,0)")
            sqlite.SQLExecute(sConn, "INSERT INTO Options (attribute,name,type,descript,descript2,val,defaul,inputmask,datetime0,datetime2,user_id0,user_id2) VALUES ('1','Scale_replace','C','Các chuỗi loại bỏ','E','','','','16/06/2015','16/06/2015',0,0)")
            sqlite.SQLExecute(sConn, "INSERT INTO Options (attribute,name,type,descript,descript2,val,defaul,inputmask,datetime0,datetime2,user_id0,user_id2) VALUES ('1','Scale_weigh','C','Hệ số nhân','E','" + multiplier + "','1','','16/06/2015','16/06/2015',0,0)")

            If oOption IsNot Nothing Then
                UpdateCollectionOption("Scale_yn", "1")
                UpdateCollectionOption("Scale_portcom", portName)
                UpdateCollectionOption("Scale_baudrate", _savedBaudRate.ToString())
                UpdateCollectionOption("Scale_parity", _savedParity)
                UpdateCollectionOption("Scale_stopbits", _savedStopBits)
                UpdateCollectionOption("Scale_databits", _savedDataBits.ToString())
                UpdateCollectionOption("Scale_readmode", "ReadExisting")
                UpdateCollectionOption("Scale_replace", "")
                UpdateCollectionOption("Scale_weigh", multiplier)
            End If

        Catch ex As Exception
            msg.Alert("Lỗi khi lưu cấu hình: " & ex.Message)
        End Try
    End Sub

    Private Sub UpdateCollectionOption(ByVal key As String, ByVal val As String)
        If oOption Is Nothing Then Return
        Try
            If oOption.Contains(key) Then
                oOption.Remove(key)
            End If
            oOption.Add(val, key)
        Catch
        End Try
    End Sub

    Private Sub cmdCancel_Click(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cmdCancel.Click
        StopTest()
        Me.DialogResult = Windows.Forms.DialogResult.Cancel
        Me.Close()
    End Sub

    Private Sub FrmConfig_FormClosing(ByVal sender As Object, ByVal e As System.Windows.Forms.FormClosingEventArgs) Handles MyBase.FormClosing
        StopTest()
    End Sub
End Class
