<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Class employee_information_form_report
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()>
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
    <System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(employee_information_form_report))
        Me.CrystalReportViewer1 = New CrystalDecisions.Windows.Forms.CrystalReportViewer()
        Me.employee_information_report1 = New college_project.employee_information_report()
        Me.CrystalReport15 = New college_project.employee_information_report()
        Me.CrystalReport14 = New college_project.employee_information_report()
        Me.CrystalReport13 = New college_project.employee_information_report()
        Me.CrystalReport12 = New college_project.employee_information_report()
        Me.CrystalReport11 = New college_project.employee_information_report()
        Me.CrystalReport16 = New college_project.employee_information_report()
        Me.SuspendLayout()
        '
        'CrystalReportViewer1
        '
        Me.CrystalReportViewer1.ActiveViewIndex = 0
        Me.CrystalReportViewer1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.CrystalReportViewer1.Cursor = System.Windows.Forms.Cursors.Default
        Me.CrystalReportViewer1.Dock = System.Windows.Forms.DockStyle.Fill
        Me.CrystalReportViewer1.Location = New System.Drawing.Point(0, 0)
        Me.CrystalReportViewer1.Name = "CrystalReportViewer1"
        Me.CrystalReportViewer1.ReportSource = Me.employee_information_report1
        Me.CrystalReportViewer1.Size = New System.Drawing.Size(989, 691)
        Me.CrystalReportViewer1.TabIndex = 0
        Me.CrystalReportViewer1.ToolPanelView = CrystalDecisions.Windows.Forms.ToolPanelViewType.None
        '
        'CrystalReport15
        '
        Me.CrystalReport15.FileName = "rassdk://C:\Users\qqqpp\AppData\Local\Temp\temp_53baa58c-0635-416e-98e3-65b916c19" &
    "3af.rpt"
        '
        'CrystalReport14
        '
        Me.CrystalReport14.FileName = "rassdk://C:\Users\qqqpp\AppData\Local\Temp\temp_cf9a0015-d127-41e8-a891-ca760e581" &
    "76e.rpt"
        '
        'CrystalReport13
        '
        Me.CrystalReport13.FileName = "rassdk://C:\Users\qqqpp\AppData\Local\Temp\temp_92e18bd3-9519-4511-aeef-6097a6f1a" &
    "b19.rpt"
        '
        'CrystalReport12
        '
        Me.CrystalReport12.FileName = "rassdk://C:\Users\qqqpp\AppData\Local\Temp\temp_b0d12309-f9a2-4eca-a13d-75154367a" &
    "761.rpt"
        '
        'CrystalReport11
        '
        Me.CrystalReport11.FileName = "rassdk://C:\Users\qqqpp\AppData\Local\Temp\temp_2d043eef-cb1c-4d20-bb68-c5a7b33b0" &
    "9a5.rpt"
        '
        'CrystalReport16
        '
        Me.CrystalReport16.FileName = "rassdk://C:\Users\qqqpp\AppData\Local\Temp\temp_da831229-da2e-4c56-9b42-77e79b566" &
    "26f.rpt"
        '
        'testform3
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.BackColor = System.Drawing.Color.White
        Me.ClientSize = New System.Drawing.Size(989, 691)
        Me.Controls.Add(Me.CrystalReportViewer1)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "testform3"
        Me.Text = "display_employees"
        Me.WindowState = System.Windows.Forms.FormWindowState.Minimized
        Me.ResumeLayout(False)

    End Sub

    Friend WithEvents CrystalReportViewer1 As CrystalDecisions.Windows.Forms.CrystalReportViewer
    Friend WithEvents CrystalReport11 As employee_information_report
    Friend WithEvents CrystalReport12 As employee_information_report
    Friend WithEvents CrystalReport13 As employee_information_report
    Friend WithEvents CrystalReport14 As employee_information_report
    Friend WithEvents CrystalReport15 As employee_information_report
    Friend WithEvents CrystalReport16 As employee_information_report
    Friend WithEvents employee_information_report1 As employee_information_report
End Class
