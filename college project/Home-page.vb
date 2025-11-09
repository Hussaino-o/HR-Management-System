Imports System.Data.OleDb
Imports System.Globalization

Public Class home_page

    '------------------------------------------------------------------------------------
    ' بداية شريط العنوان
    '------------------------------------------------------------------------------------

    ' تغيير مظهر الزر Button1 عند مرور المؤشر
    Private Sub Button1_MouseEnter(sender As Object, e As EventArgs) Handles Button1.MouseEnter
        Button1.BackColor = Color.Red ' تغيير خلفية الزر إلى الأحمر
        Button1.ForeColor = Color.White ' تغيير لون النص إلى الأبيض
    End Sub

    ' إعادة مظهر الزر Button1 عند مغادرة المؤشر
    Private Sub Button1_Leave(sender As Object, e As EventArgs) Handles Button1.MouseLeave
        Button1.BackColor = Color.Transparent ' إعادة الخلفية إلى الشفافة
        Button1.ForeColor = Color.Silver ' إعادة لون النص إلى الفضي
    End Sub

    ' إغلاق التطبيق عند الضغط على الزر Button1
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Application.Exit() ' إغلاق التطبيق
    End Sub

    ' تغيير مظهر الزر Button12 عند مرور المؤشر
    Private Sub Button12_MouseEnter(sender As Object, e As EventArgs) Handles Button12.MouseEnter
        Button12.BackColor = Color.Gray ' تغيير خلفية الزر إلى الرمادي
        Button12.ForeColor = Color.White ' تغيير لون النص إلى الأبيض
    End Sub

    ' إعادة مظهر الزر Button12 عند مغادرة المؤشر
    Private Sub Button12_Leave(sender As Object, e As EventArgs) Handles Button12.MouseLeave
        Button12.BackColor = Color.Transparent ' إعادة الخلفية إلى الشفافة
        Button12.ForeColor = Color.Silver ' إعادة لون النص إلى الفضي
    End Sub

    ' تصغير نافذة التطبيق عند الضغط على الزر Button12
    Private Sub Button12_Click(sender As Object, e As EventArgs) Handles Button12.Click
        Me.WindowState = FormWindowState.Minimized ' تصغير النافذة
    End Sub

    '------------------------------------------------------------------------------------
    ' نهاية شريط العنوان
    '------------------------------------------------------------------------------------


    '------------------------------------------------------------------------------------
    ' بداية ازار ادخال و عرض البيانات
    '------------------------------------------------------------------------------------




    ' تغيير لون MyCustomPanel2 عند مرور المؤشر عليه أو على العناصر المرتبطة به
    Private Sub MyCustomPanel2_MouseEnter(sender As Object, e As EventArgs) Handles MyCustomPanel2.MouseEnter, TableLayoutPanel9.MouseEnter, PictureBox4.MouseEnter, Label5.MouseEnter, Label6.MouseEnter
        MyCustomPanel2.BackColor = Color.FromArgb(231, 242, 246) ' تغيير اللون عند مرور المؤشر
    End Sub

    ' إعادة اللون الأصلي لـ MyCustomPanel2 عند مغادرة المؤشر
    Private Sub MyCustomPanel2_MouseLeave(sender As Object, e As EventArgs) Handles MyCustomPanel2.MouseLeave, TableLayoutPanel9.MouseLeave, PictureBox4.MouseLeave, Label5.MouseLeave, Label6.MouseLeave
        MyCustomPanel2.BackColor = Color.Transparent ' إعادة اللون الأصلي
    End Sub

    ' تغيير لون MyCustomPanel1 عند مرور المؤشر عليه أو على العناصر المرتبطة به
    Private Sub MyCustomPanel1_MouseEnter(sender As Object, e As EventArgs) Handles MyCustomPanel1.MouseEnter, TableLayoutPanel8.MouseEnter, PictureBox3.MouseEnter, Label3.MouseEnter, Label4.MouseEnter
        MyCustomPanel1.BackColor = Color.FromArgb(231, 242, 246) ' تغيير اللون عند مرور المؤشر
    End Sub

    ' إعادة اللون الأصلي لـ MyCustomPanel1 عند مغادرة المؤشر
    Private Sub MyCustomPanel1_MouseLeave(sender As Object, e As EventArgs) Handles MyCustomPanel1.MouseLeave, TableLayoutPanel8.MouseLeave, PictureBox3.MouseLeave, Label3.MouseLeave, Label4.MouseLeave
        MyCustomPanel1.BackColor = Color.Transparent ' إعادة اللون الأصلي
    End Sub

    ' فتح نافذة معلومات الموظف عند الضغط على العناصر المرتبطة
    Private Sub Label5_Click(sender As Object, e As EventArgs) Handles Label5.Click, Label6.Click, TableLayoutPanel9.Click, PictureBox4.Click, MyCustomPanel2.Click
        employee_information.Show() ' عرض نافذة معلومات الموظف
        employee_information.WindowState = FormWindowState.Maximized ' تكبير النافذة
        Timer1.Start()
    End Sub

    ' فتح نافذة عرض معلومات الموظف عند الضغط على العناصر المرتبطة
    Private Sub display_form(sender As Object, e As EventArgs) Handles Label3.Click, Label4.Click, TableLayoutPanel8.Click, PictureBox3.Click, MyCustomPanel1.Click
        PictureBox5.Visible = False
        frmEmployeeDetails.Show() ' عرض نافذة معلومات الموظف
        frmEmployeeDetails.WindowState = FormWindowState.Maximized ' تكبير النافذة
        Timer1.Start()
    End Sub

    Protected Overrides Sub OnLoad(e As EventArgs)
        MyBase.OnLoad(e)
        Me.DoubleBuffered = True
    End Sub

    Private Sub Timer1_Tick(sender As Object, e As EventArgs) Handles Timer1.Tick
        Timer1.Stop()
        Me.Hide()
    End Sub

    '------------------------------------------------------------------------------------
    ' بداية ازار ادخال و عرض البيانات
    '------------------------------------------------------------------------------------

    Private Sub MainForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim selectQuery As String = "SELECT ID, date_of_oppointment FROM years_of_service"

        Using connection As New OleDbConnection(connectionString)
            Using command As New OleDbCommand(selectQuery, connection)
                Try
                    connection.Open()
                    Dim reader As OleDbDataReader = command.ExecuteReader()

                    Dim updateQuery As String = "UPDATE years_of_service SET years = @Years, months = @Months, days = @Days WHERE ID = @ID"

                    While reader.Read()
                        Dim employeeID As String = reader("ID").ToString()
                        Dim hireDateStr As String = reader("date_of_oppointment").ToString()

                        Dim hireDate As Date
                        If Date.TryParse(hireDateStr, hireDate) Then
                            ' حساب مدة الخدم ة
                            Dim currentDate As Date = DateTime.Today
                            Dim years As Integer = currentDate.Year - hireDate.Year
                            Dim months As Integer = currentDate.Month - hireDate.Month
                            Dim days As Integer = currentDate.Day - hireDate.Day

                            ' تعديل الأيام إذا كانت سالبة
                            If days < 0 Then
                                months -= 1
                                Dim previousMonth As Integer = currentDate.Month - 1
                                Dim previousYear As Integer = currentDate.Year
                                If previousMonth = 0 Then
                                    previousMonth = 12
                                    previousYear -= 1
                                End If
                                days += DateTime.DaysInMonth(previousYear, previousMonth)
                            End If

                            ' تعديل الأشهر إذا كانت سالبة
                            If months < 0 Then
                                years -= 1
                                months += 12
                            End If

                            ' تحويل القيم إلى نصوص للتخزين
                            Dim yearsText As String = years.ToString()
                            Dim monthsText As String = months.ToString()
                            Dim daysText As String = days.ToString()

                            ' تحديث البيانات في قاعدة البيانات
                            Using updateCommand As New OleDbCommand(updateQuery, connection)
                                updateCommand.Parameters.AddWithValue("@Years", yearsText)
                                updateCommand.Parameters.AddWithValue("@Months", monthsText)
                                updateCommand.Parameters.AddWithValue("@Days", daysText)
                                updateCommand.Parameters.AddWithValue("@ID", employeeID)
                                updateCommand.ExecuteNonQuery()
                            End Using
                        End If
                    End While

                    reader.Close()
                Catch ex As Exception
                    MessageBox.Show("حدث خطأ أثناء حساب سنوات الخدمة: " & ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
                End Try
            End Using
        End Using
    End Sub


    Private Sub frmMain_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' يمكنك استدعاء الروتين هنا أو في أي موضع مناسب
        MarkDuringViewingAsViewed()
        MarkEmptyAsNotViewedIfDuePassed()
        showNotifcation()
    End Sub

    '------------------------------------------------------------------------------------
    ' 1) استبدال أي حقل Notice = "During Viewing" ليصبح "Viewed"
    '------------------------------------------------------------------------------------
    Private Sub MarkDuringViewingAsViewed()
        Dim connString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Using conn As New OleDbConnection(connString)
            conn.Open()

            ' تحديث عُمود bonus_due_date_notice
            Dim sql1 As String = "UPDATE promotion_and_bonus " &
                                 "SET bonus_due_date_notice='Viewed' " &
                                 "WHERE bonus_due_date_notice='During Viewing'"

            Using cmd As New OleDbCommand(sql1, conn)
                cmd.ExecuteNonQuery()
            End Using

            ' تحديث عُمود promotion_due_date_notice
            Dim sql2 As String = "UPDATE promotion_and_bonus " &
                                 "SET promotion_due_date_notice='Viewed' " &
                                 "WHERE promotion_due_date_notice='During Viewing'"

            Using cmd As New OleDbCommand(sql2, conn)
                cmd.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    '------------------------------------------------------------------------------------
    ' 2) إذا التاريخ حان/فات وليس للعمود قيمة، نضع "Not Viewed"
    '------------------------------------------------------------------------------------
    Private Sub MarkEmptyAsNotViewedIfDuePassed()
        Dim connString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Using conn As New OleDbConnection(connString)
            conn.Open()

            '--------------------------------------------------------
            ' (A) معالجة bonus_due_date_notice
            '--------------------------------------------------------
            ' نجلب السجلات التي لا تحوي قيمة للـ notice مع الأخذ بعين الاعتبار promotionAndBonusID
            Dim selectSql As String =
            "SELECT promotionAndBonusID, ID, bonus_due_date " &
            "FROM promotion_and_bonus " &
            "WHERE (bonus_due_date_notice IS NULL OR bonus_due_date_notice='')"

            Using cmd As New OleDbCommand(selectSql, conn)
                Using rdr As OleDbDataReader = cmd.ExecuteReader()
                    While rdr.Read()
                        ' جلب قيم الأعمدة الثلاثة
                        Dim recId As Integer = Convert.ToInt32(rdr("ID"))
                        Dim promotionAndBonusID As Integer = Convert.ToInt32(rdr("promotionAndBonusID"))
                        Dim bonusDateStr As String = Convert.ToString(rdr("bonus_due_date"))

                        ' تحويل النص إلى DateTime
                        If Not String.IsNullOrEmpty(bonusDateStr) Then
                            Dim bonusDate As DateTime
                            If DateTime.TryParseExact(
                                bonusDateStr, "yyyy-MM-dd",
                                CultureInfo.InvariantCulture,
                                DateTimeStyles.None,
                                bonusDate) Then

                                ' الشرط: إذا تاريخ اليوم >= bonusDate
                                If DateTime.Now.Date >= bonusDate.Date Then
                                    ' نحدّث الصف بقيمة "Not Viewed"
                                    Dim updateSql As String =
                                    "UPDATE promotion_and_bonus " &
                                    "SET bonus_due_date_notice='Not Viewed' " &
                                    "WHERE ID=@id AND promotionAndBonusID=@promotionAndBonusID"

                                    Using updCmd As New OleDbCommand(updateSql, conn)
                                        updCmd.Parameters.AddWithValue("@id", recId)
                                        updCmd.Parameters.AddWithValue("@promotionAndBonusID", promotionAndBonusID)
                                        updCmd.ExecuteNonQuery()
                                    End Using
                                End If
                            End If
                        End If
                    End While
                End Using
            End Using

            '--------------------------------------------------------
            ' (B) معالجة promotion_due_date_notice
            '--------------------------------------------------------
            Dim selectSql2 As String =
            "SELECT promotionAndBonusID, ID, promotion_due_date " &
            "FROM promotion_and_bonus " &
            "WHERE (promotion_due_date_notice IS NULL OR promotion_due_date_notice='')"

            Using cmd2 As New OleDbCommand(selectSql2, conn)
                Using rdr2 As OleDbDataReader = cmd2.ExecuteReader()
                    While rdr2.Read()
                        ' جلب قيم الأعمدة الثلاثة
                        Dim recId As Integer = Convert.ToInt32(rdr2("ID"))
                        Dim promotionAndBonusID As Integer = Convert.ToInt32(rdr2("promotionAndBonusID"))
                        Dim promoDateStr As String = Convert.ToString(rdr2("promotion_due_date"))

                        ' تحويل النص إلى DateTime
                        If Not String.IsNullOrEmpty(promoDateStr) Then
                            Dim promoDate As DateTime
                            If DateTime.TryParseExact(
                                promoDateStr, "yyyy-MM-dd",
                                CultureInfo.InvariantCulture,
                                DateTimeStyles.None,
                                promoDate) Then

                                ' الشرط: إذا تاريخ اليوم >= promoDate
                                If DateTime.Now.Date >= promoDate.Date Then
                                    ' تحديث الصف بقيمة "Not Viewed"
                                    Dim updateSql2 As String =
                                    "UPDATE promotion_and_bonus " &
                                    "SET promotion_due_date_notice='Not Viewed' " &
                                    "WHERE ID=@id AND promotionAndBonusID=@promotionAndBonusID"

                                    Using updCmd2 As New OleDbCommand(updateSql2, conn)
                                        updCmd2.Parameters.AddWithValue("@id", recId)
                                        updCmd2.Parameters.AddWithValue("@promotionAndBonusID", promotionAndBonusID)
                                        updCmd2.ExecuteNonQuery()
                                    End Using
                                End If
                            End If
                        End If
                    End While
                End Using
            End Using
        End Using
    End Sub


    Private Sub showNotifcation()
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"

        ' التحقق من أن رقم المعرف غير مكرر
        Dim checkQuery As String = "SELECT COUNT(*) FROM promotion_and_bonus WHERE bonus_due_date_notice = 'Not Viewed' OR promotion_due_date_notice = 'Not Viewed'"
        Using connection As New OleDbConnection(connectionString)
            Using checkCommand As New OleDbCommand(checkQuery, connection)

                Try
                    connection.Open()
                    Dim count As Integer = Convert.ToInt32(checkCommand.ExecuteScalar())

                    If count > 0 Then
                        PictureBox5.Visible = True
                        Exit Sub
                    End If
                Catch ex As Exception
                    MessageBox.Show("حدث خطأ: " & ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
                    Exit Sub
                End Try

            End Using
        End Using
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs)
        employee_information_form_report.Show()
        employee_information_form_report.WindowState = WindowState.Maximized
    End Sub

    Private Sub TableLayoutPanel2_Paint(sender As Object, e As PaintEventArgs) Handles TableLayoutPanel2.Paint

    End Sub
End Class