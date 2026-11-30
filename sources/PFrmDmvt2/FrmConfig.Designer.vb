<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class FrmConfig
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()> _
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then
                components.Dispose()
            End If
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> _
    Private Sub InitializeComponent()
        Me.components = New System.ComponentModel.Container()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(FrmConfig))
        Me.cbCOM = New System.Windows.Forms.ComboBox()
        Me.lblComport = New System.Windows.Forms.Label()
        Me.btnRefreshCOM = New System.Windows.Forms.Button()
        Me.lblBaudRate = New System.Windows.Forms.Label()
        Me.cbBaudRate = New System.Windows.Forms.ComboBox()
        Me.lblWeigh = New System.Windows.Forms.Label()
        Me.nWeigh = New System.Windows.Forms.NumericUpDown()
        Me.btnConnect = New System.Windows.Forms.Button()
        Me.gbRawTerminal = New System.Windows.Forms.GroupBox()
        Me.txtGiaTri = New System.Windows.Forms.TextBox()
        Me.gbResultTerminal = New System.Windows.Forms.GroupBox()
        Me.lblTrangThai = New System.Windows.Forms.Label()
        Me.txtGiaTri2 = New System.Windows.Forms.TextBox()
        Me.cmdOk = New System.Windows.Forms.Button()
        Me.cmdCancel = New System.Windows.Forms.Button()
        Me.SerialPort1 = New System.IO.Ports.SerialPort(Me.components)
        Me.Timer1 = New System.Windows.Forms.Timer(Me.components)
        Me.ToolTip1 = New System.Windows.Forms.ToolTip(Me.components)
        CType(Me.nWeigh, System.ComponentModel.ISupportInitialize).BeginInit()
        Me.gbRawTerminal.SuspendLayout()
        Me.gbResultTerminal.SuspendLayout()
        Me.SuspendLayout()
        '
        'lblComport
        '
        Me.lblComport.AutoSize = True
        Me.lblComport.Location = New System.Drawing.Point(12, 15)
        Me.lblComport.Name = "lblComport"
        Me.lblComport.Size = New System.Drawing.Size(60, 13)
        Me.lblComport.TabIndex = 0
        Me.lblComport.Text = "Cổng COM:"
        '
        'cbCOM
        '
        Me.cbCOM.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cbCOM.FormattingEnabled = True
        Me.cbCOM.Location = New System.Drawing.Point(78, 12)
        Me.cbCOM.Name = "cbCOM"
        Me.cbCOM.Size = New System.Drawing.Size(82, 21)
        Me.cbCOM.TabIndex = 1
        Me.ToolTip1.SetToolTip(Me.cbCOM, "Chọn cổng COM kết nối với cân")
        '
        'btnRefreshCOM
        '
        Me.btnRefreshCOM.Location = New System.Drawing.Point(166, 10)
        Me.btnRefreshCOM.Name = "btnRefreshCOM"
        Me.btnRefreshCOM.Size = New System.Drawing.Size(28, 23)
        Me.btnRefreshCOM.TabIndex = 2
        Me.btnRefreshCOM.Text = "🔄"
        Me.ToolTip1.SetToolTip(Me.btnRefreshCOM, "Quét lại danh sách cổng COM")
        Me.btnRefreshCOM.UseVisualStyleBackColor = True
        '
        'lblBaudRate
        '
        Me.lblBaudRate.AutoSize = True
        Me.lblBaudRate.Location = New System.Drawing.Point(202, 15)
        Me.lblBaudRate.Name = "lblBaudRate"
        Me.lblBaudRate.Size = New System.Drawing.Size(35, 13)
        Me.lblBaudRate.TabIndex = 3
        Me.lblBaudRate.Text = "Baud:"
        '
        'cbBaudRate
        '
        Me.cbBaudRate.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList
        Me.cbBaudRate.FormattingEnabled = True
        Me.cbBaudRate.Location = New System.Drawing.Point(241, 12)
        Me.cbBaudRate.Name = "cbBaudRate"
        Me.cbBaudRate.Size = New System.Drawing.Size(72, 21)
        Me.cbBaudRate.TabIndex = 4
        Me.ToolTip1.SetToolTip(Me.cbBaudRate, "Tốc độ truyền dữ liệu của cân (Hercules đang dùng 4800)")
        '
        'lblWeigh
        '
        Me.lblWeigh.AutoSize = True
        Me.lblWeigh.Location = New System.Drawing.Point(320, 15)
        Me.lblWeigh.Name = "lblWeigh"
        Me.lblWeigh.Size = New System.Drawing.Size(63, 13)
        Me.lblWeigh.TabIndex = 5
        Me.lblWeigh.Text = "Hệ số nhân:"
        '
        'nWeigh
        '
        Me.nWeigh.DecimalPlaces = 4
        Me.nWeigh.Location = New System.Drawing.Point(385, 12)
        Me.nWeigh.Maximum = New Decimal(New Integer() {100000, 0, 0, 0})
        Me.nWeigh.Minimum = New Decimal(New Integer() {100000, 0, 0, -2147483648})
        Me.nWeigh.Name = "nWeigh"
        Me.nWeigh.Size = New System.Drawing.Size(78, 20)
        Me.nWeigh.TabIndex = 6
        Me.ToolTip1.SetToolTip(Me.nWeigh, "Hệ số nhân kết quả cân (mặc định = 1)")
        '
        'btnConnect
        '
        Me.btnConnect.Location = New System.Drawing.Point(470, 10)
        Me.btnConnect.Name = "btnConnect"
        Me.btnConnect.Size = New System.Drawing.Size(90, 25)
        Me.btnConnect.TabIndex = 7
        Me.btnConnect.Text = "Test kết nối"
        Me.ToolTip1.SetToolTip(Me.btnConnect, "Bắt đầu đọc thử dữ liệu từ cân")
        Me.btnConnect.UseVisualStyleBackColor = True
        '
        'gbRawTerminal
        '
        Me.gbRawTerminal.Controls.Add(Me.txtGiaTri)
        Me.gbRawTerminal.Location = New System.Drawing.Point(12, 42)
        Me.gbRawTerminal.Name = "gbRawTerminal"
        Me.gbRawTerminal.Size = New System.Drawing.Size(548, 150)
        Me.gbRawTerminal.TabIndex = 6
        Me.gbRawTerminal.TabStop = False
        Me.gbRawTerminal.Text = "Dữ liệu thô từ cân (Raw Data)"
        '
        'txtGiaTri
        '
        Me.txtGiaTri.Font = New System.Drawing.Font("Consolas", 9.75!, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.txtGiaTri.Location = New System.Drawing.Point(10, 20)
        Me.txtGiaTri.Multiline = True
        Me.txtGiaTri.Name = "txtGiaTri"
        Me.txtGiaTri.ReadOnly = True
        Me.txtGiaTri.ScrollBars = System.Windows.Forms.ScrollBars.Vertical
        Me.txtGiaTri.Size = New System.Drawing.Size(528, 120)
        Me.txtGiaTri.TabIndex = 0
        '
        'gbResultTerminal
        '
        Me.gbResultTerminal.Controls.Add(Me.lblTrangThai)
        Me.gbResultTerminal.Controls.Add(Me.txtGiaTri2)
        Me.gbResultTerminal.Location = New System.Drawing.Point(12, 198)
        Me.gbResultTerminal.Name = "gbResultTerminal"
        Me.gbResultTerminal.Size = New System.Drawing.Size(548, 90)
        Me.gbResultTerminal.TabIndex = 7
        Me.gbResultTerminal.TabStop = False
        Me.gbResultTerminal.Text = "Kết quả đã cân (Đã nhân hệ số)"
        '
        'lblTrangThai
        '
        Me.lblTrangThai.AutoSize = True
        Me.lblTrangThai.Font = New System.Drawing.Font("Microsoft Sans Serif", 8.25!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.lblTrangThai.ForeColor = System.Drawing.SystemColors.ControlDarkDark
        Me.lblTrangThai.Location = New System.Drawing.Point(10, 68)
        Me.lblTrangThai.Name = "lblTrangThai"
        Me.lblTrangThai.Size = New System.Drawing.Size(175, 13)
        Me.lblTrangThai.TabIndex = 1
        Me.lblTrangThai.Text = "Trạng thái: Đang chờ dữ liệu..."
        '
        'txtGiaTri2
        '
        Me.txtGiaTri2.Font = New System.Drawing.Font("Microsoft Sans Serif", 18.0!, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, CType(0, Byte))
        Me.txtGiaTri2.Location = New System.Drawing.Point(10, 22)
        Me.txtGiaTri2.Name = "txtGiaTri2"
        Me.txtGiaTri2.ReadOnly = True
        Me.txtGiaTri2.Size = New System.Drawing.Size(528, 35)
        Me.txtGiaTri2.TabIndex = 0
        Me.txtGiaTri2.Text = "0.0000"
        Me.txtGiaTri2.TextAlign = System.Windows.Forms.HorizontalAlignment.Center
        '
        'cmdOk
        '
        Me.cmdOk.DialogResult = System.Windows.Forms.DialogResult.OK
        Me.cmdOk.Location = New System.Drawing.Point(375, 298)
        Me.cmdOk.Name = "cmdOk"
        Me.cmdOk.Size = New System.Drawing.Size(88, 26)
        Me.cmdOk.TabIndex = 8
        Me.cmdOk.Text = "&Nhận"
        Me.ToolTip1.SetToolTip(Me.cmdOk, "Lưu cấu hình cân và đóng")
        Me.cmdOk.UseVisualStyleBackColor = True
        '
        'cmdCancel
        '
        Me.cmdCancel.DialogResult = System.Windows.Forms.DialogResult.Cancel
        Me.cmdCancel.Location = New System.Drawing.Point(472, 298)
        Me.cmdCancel.Name = "cmdCancel"
        Me.cmdCancel.Size = New System.Drawing.Size(88, 26)
        Me.cmdCancel.TabIndex = 9
        Me.cmdCancel.Text = "&Bỏ qua"
        Me.cmdCancel.UseVisualStyleBackColor = True
        '
        'Timer1
        '
        Me.Timer1.Interval = 100
        '
        'FrmConfig
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(572, 335)
        Me.Controls.Add(Me.cmdCancel)
        Me.Controls.Add(Me.cmdOk)
        Me.Controls.Add(Me.gbResultTerminal)
        Me.Controls.Add(Me.gbRawTerminal)
        Me.Controls.Add(Me.btnConnect)
        Me.Controls.Add(Me.nWeigh)
        Me.Controls.Add(Me.lblWeigh)
        Me.Controls.Add(Me.btnRefreshCOM)
        Me.Controls.Add(Me.cbBaudRate)
        Me.Controls.Add(Me.lblBaudRate)
        Me.Controls.Add(Me.lblComport)
        Me.Controls.Add(Me.cbCOM)
        Me.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Name = "FrmConfig"
        Me.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
        Me.Text = "Cấu hình kết nối Cân điện tử"
        CType(Me.nWeigh, System.ComponentModel.ISupportInitialize).EndInit()
        Me.gbRawTerminal.ResumeLayout(False)
        Me.gbRawTerminal.PerformLayout()
        Me.gbResultTerminal.ResumeLayout(False)
        Me.gbResultTerminal.PerformLayout()
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
    Friend WithEvents cbCOM As System.Windows.Forms.ComboBox
    Friend WithEvents lblComport As System.Windows.Forms.Label
    Friend WithEvents btnRefreshCOM As System.Windows.Forms.Button
    Friend WithEvents lblBaudRate As System.Windows.Forms.Label
    Friend WithEvents cbBaudRate As System.Windows.Forms.ComboBox
    Friend WithEvents lblWeigh As System.Windows.Forms.Label
    Friend WithEvents nWeigh As System.Windows.Forms.NumericUpDown
    Friend WithEvents btnConnect As System.Windows.Forms.Button
    Friend WithEvents gbRawTerminal As System.Windows.Forms.GroupBox
    Friend WithEvents txtGiaTri As System.Windows.Forms.TextBox
    Friend WithEvents gbResultTerminal As System.Windows.Forms.GroupBox
    Friend WithEvents txtGiaTri2 As System.Windows.Forms.TextBox
    Friend WithEvents lblTrangThai As System.Windows.Forms.Label
    Friend WithEvents cmdOk As System.Windows.Forms.Button
    Friend WithEvents cmdCancel As System.Windows.Forms.Button
    Friend WithEvents SerialPort1 As System.IO.Ports.SerialPort
    Friend WithEvents Timer1 As System.Windows.Forms.Timer
    Friend WithEvents ToolTip1 As System.Windows.Forms.ToolTip
End Class
