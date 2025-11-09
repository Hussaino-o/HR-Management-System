Imports System.Data.OleDb
Imports System.Globalization

Public Class frmEmployeeDetails


    '------------------------------------------------------------------------------------
    ' بداية شريط العنوان
    '------------------------------------------------------------------------------------

    ' غلق النموذج
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button2.Click
        Application.Exit()
    End Sub

    ' تأثيرات الزر (Button1)
    Private Sub Button1_MouseEnter(sender As Object, e As EventArgs) Handles Button2.MouseEnter
        Button2.BackColor = Color.Red
        Button2.ForeColor = Color.White
    End Sub

    Private Sub Button1_Leave(sender As Object, e As EventArgs) Handles Button2.MouseLeave
        Button2.BackColor = Color.Transparent
        Button2.ForeColor = Color.Silver
    End Sub

    ' تصغير النافذة
    Private Sub Button12_Click(sender As Object, e As EventArgs) Handles Button3.Click
        Me.WindowState = FormWindowState.Minimized
    End Sub

    Private Sub Button12_MouseEnter(sender As Object, e As EventArgs) Handles Button3.MouseEnter
        Button3.BackColor = Color.Gray
        Button3.ForeColor = Color.White
    End Sub

    Private Sub Button12_Leave(sender As Object, e As EventArgs) Handles Button3.MouseLeave
        Button3.BackColor = Color.Transparent
        Button3.ForeColor = Color.Silver
    End Sub

    '------------------------------------------------------------------------------------
    ' نهاية شريط العنوان
    '------------------------------------------------------------------------------------

    '------------------------------------------------------------------------------------
    ' بداية الرأس
    '------------------------------------------------------------------------------------

    Private Sub txtSearch_TextChanged(sender As Object, e As EventArgs) Handles txtSearch.TextChanged
        ' الحصول على النص المدخل
        Dim searchText As String = txtSearch.Text.Trim()

        ' نص الـ Placeholder
        Dim placeholderText As String = "ابحث عن الموظف هنا"

        ' التحقق من أن DataGridView1 يحتوي على مصدر بيانات
        If DataGridView1.DataSource Is Nothing Then
            ' لا تفعل شيئًا إذا لم يكن هناك مصدر بيانات
            Return
        End If

        ' التحقق من أن النص المدخل ليس النص الافتراضي أو فارغًا
        If String.IsNullOrEmpty(searchText) OrElse searchText = placeholderText Then
            ' إذا كان النص فارغًا أو النص الافتراضي، إزالة التصفية
            CType(DataGridView1.DataSource, DataTable).DefaultView.RowFilter = String.Empty
            Return
        End If

        ' البحث في DataTable المربوط بـ DataGridView
        Dim dataTable As DataTable = CType(DataGridView1.DataSource, DataTable)

        ' التحقق من أن dataTable ليس فارغًا
        If dataTable Is Nothing Then
            ' لا تفعل شيئًا إذا لم يكن هناك DataTable
            Return
        End If

        ' إنشاء استعلام تصفية ديناميكي يعتمد على نوع البيانات
        Dim filterExpressions As New List(Of String)()

        For Each col As DataColumn In dataTable.Columns
            If col.DataType Is GetType(String) Then
                ' استخدام LIKE للأعمدة النصية
                filterExpressions.Add($"{col.ColumnName} LIKE '%{searchText}%'")
            ElseIf col.DataType Is GetType(Integer) OrElse col.DataType Is GetType(Double) Then
                ' استخدام مقارنة رقمية للأعمدة الرقمية
                If IsNumeric(searchText) Then
                    filterExpressions.Add($"{col.ColumnName} = {searchText}")
                End If
            End If
        Next

        ' دمج شروط التصفية
        Dim filterExpression As String = String.Join(" OR ", filterExpressions)

        ' تطبيق التصفية على DataTable
        dataTable.DefaultView.RowFilter = filterExpression
    End Sub

    ' النص الإرشادي لـ TextBox
    Private placeholderText As String = "ابحث عن الموظف هنا"

    ' عند تحميل الفورم
    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' تعيين النص الافتراضي لـ TextBox1
        SetPlaceholder(txtSearch)

        ' تعيين التركيز لـ TextBox1 عند بدء التشغيل
        txtSearch.Focus()
    End Sub

    ' عندما يحصل TextBox على التركيز
    Private Sub TextBox1_GotFocus(sender As Object, e As EventArgs) Handles txtSearch.GotFocus
        If txtSearch.ForeColor = Color.FromArgb(117, 117, 117) Then
            txtSearch.Text = "" ' إزالة النص الافتراضي
            txtSearch.ForeColor = Color.FromArgb(30, 41, 59)
        End If
    End Sub

    ' عندما يفقد TextBox التركيز
    Private Sub TextBox1_LostFocus(sender As Object, e As EventArgs) Handles txtSearch.LostFocus
        If String.IsNullOrWhiteSpace(txtSearch.Text.Trim()) Then
            SetPlaceholder(txtSearch)
        End If
    End Sub

    ' إجراء لإعداد النص الافتراضي لـ TextBox
    Private Sub SetPlaceholder(txt As TextBox)
        txt.Text = placeholderText
        txt.ForeColor = Color.FromArgb(117, 117, 117)
    End Sub

    Private Sub PictureBox6_Click(sender As Object, e As EventArgs) Handles PictureBox6.Click
        home_page.Show()
        Timer1.Start()
    End Sub

    Private Sub Timer1_Tick(sender As Object, e As EventArgs) Handles Timer1.Tick
        Timer1.Stop()
        Me.Close()
    End Sub

    Private Sub PictureBox4_Click(sender As Object, e As EventArgs) Handles PictureBox4.Click
        home_page.Show()
        Timer1.Start()
    End Sub


    '------------------------------------------------------------------------------------
    ' نهاية الرأس
    '------------------------------------------------------------------------------------

    '------------------------------------------------------------------------------------
    ' بداية الجسم
    '------------------------------------------------------------------------------------

    ' الرسم على Panel
    Private Sub Panel_Paint(sender As Object, e As PaintEventArgs) Handles Panel1.Paint

        Using pen As New Pen(Color.FromArgb(181, 181, 181), 1)
            e.Graphics.DrawRectangle(pen, 0, 0, Panel1.ClientRectangle.Width - 1, Panel1.ClientRectangle.Height - 1)
        End Using
    End Sub

    ' متغير لتتبع الزر النشط
    Private activeButton As Button = Nothing

    ' قائمة من DataGridViews
    Private allDataGrids As List(Of DataGridView)

    ' على مستوى الفورم (خارج أي دالة) نعرّف متغيرًا من نوع Boolean
    Private showCircle As Boolean = False

    ' عند تحميل الفورم
    Private Sub Form1_Load2(sender As Object, e As EventArgs) Handles MyBase.Load
        ' إضافة جميع DataGridViews إلى القائمة
        allDataGrids = New List(Of DataGridView) From {
    DataGridView1, DataGridView2, DataGridView3, DataGridView4,
    DataGridView5, DataGridView6, DataGridView7, DataGridView8,
    DataGridView9
}

        ' إخفاء جميع DataGridViews
        For Each dgv As DataGridView In allDataGrids
            dgv.Visible = False
        Next

        ' تفعيل DataGridView الأولى فقط
        DataGridView1.Visible = True

        ' تعيين الزر الأول كزر نشط
        activeButton = dataButton1

        ' إعادة رسم الأزرار لتحديث حالتها
        dataButton1.Invalidate()
        dataButton2.Invalidate()
        dataButton3.Invalidate()
        dataButton4.Invalidate()
        dataButton5.Invalidate()
        dataButton6.Invalidate()
        dataButton7.Invalidate()
        dataButton8.Invalidate()
        dataButton9.Invalidate()


        showNotifcation()
    End Sub

    ' عند النقر على أي زر
    Private Sub dataButton_Click(sender As Object, e As EventArgs) Handles dataButton9.Click, dataButton7.Click, dataButton6.Click, dataButton5.Click, dataButton4.Click, dataButton3.Click, dataButton2.Click, dataButton1.Click, dataButton8.Click _
        ' تعيين الزر النشط إلى الزر الذي تم النقر عليه
        activeButton = CType(sender, Button)

        ' ربط كل زر بـ DataGridView المقابلة
        Dim associatedDataGrid As DataGridView = Nothing
        Select Case activeButton.Name
            Case "dataButton1"
                associatedDataGrid = DataGridView1
            Case "dataButton2"
                associatedDataGrid = DataGridView2
            Case "dataButton3"
                associatedDataGrid = DataGridView3
            Case "dataButton4"
                associatedDataGrid = DataGridView4
            Case "dataButton5"
                associatedDataGrid = DataGridView5
            Case "dataButton6"
                associatedDataGrid = DataGridView6
            Case "dataButton7"
                associatedDataGrid = DataGridView7
            Case "dataButton8"
                associatedDataGrid = DataGridView8
            Case "dataButton9"
                associatedDataGrid = DataGridView9
        End Select

        ' إخفاء جميع DataGridViews
        For Each dgv As DataGridView In allDataGrids
            dgv.Visible = False
        Next

        ' عرض DataGridView المرتبطة بالزر النشط
        If associatedDataGrid IsNot Nothing Then
            associatedDataGrid.Visible = True
        End If

        ' إعادة رسم جميع الأزرار لتحديث حالتها
        dataButton1.Invalidate()
        dataButton2.Invalidate()
        dataButton3.Invalidate()
        dataButton4.Invalidate()
        dataButton5.Invalidate()
        dataButton6.Invalidate()
        dataButton7.Invalidate()
        dataButton8.Invalidate()
        dataButton9.Invalidate()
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
                        showCircle = True
                        Exit Sub
                    End If
                Catch ex As Exception
                    MessageBox.Show("حدث خطأ: " & ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
                    Exit Sub
                End Try
            End Using
        End Using
    End Sub

    Private Sub dataButton8_Click(sender As Object, e As EventArgs) Handles dataButton8.Click
        ' نغير المتغير ليشير إلى أنه لا نريد رسم الدائرة
        showCircle = False
        ' نطلب من الزر إعادة الرسم لإزالة الدائرة
        dataButton8.Invalidate()
    End Sub

    ' الرسم المخصص لكل زر
    Private Sub dataButton_Paint(sender As Object, e As PaintEventArgs) Handles dataButton9.Paint, dataButton8.Paint, dataButton7.Paint, dataButton6.Paint, dataButton5.Paint, dataButton4.Paint, dataButton3.Paint, dataButton2.Paint, dataButton1.Paint


        Dim btn As Button = CType(sender, Button)

        ' التحقق إذا كان هذا الزر هو الزر النشط
        If btn Is activeButton Then
            ' تغيير لون النص إلى الأزرق
            btn.ForeColor = Color.FromArgb(59, 130, 246)

            ' رسم الخط السفلي
            Using pen As New Pen(Color.FromArgb(59, 130, 246), 3)
                e.Graphics.DrawLine(pen, 0, btn.Height - 2, btn.Width, btn.Height - 2)
            End Using
        Else
            ' إعادة لون النص إلى الافتراضي
            btn.ForeColor = Color.Gray
        End If
    End Sub



    Private Sub dataButton8_Paint(sender As Object, e As PaintEventArgs) Handles dataButton8.Paint
        If showCircle Then
            Dim circleColor As Color = ColorTranslator.FromHtml("#FF2A2A")
            Using circleBrush As New SolidBrush(circleColor)
                ' هنا يتم رسم دائرة صغيرة في الركن العلوي الأيمن من الزر
                e.Graphics.FillEllipse(circleBrush, dataButton8.Width - 10, 0, 10, 10)
            End Using
        End If
    End Sub



    Private Sub dataButton_border_bottom(sender As Object, e As PaintEventArgs) Handles TableLayoutPanel4.Paint
        Using pen As New Pen(Color.FromArgb(181, 181, 181), 1)
            e.Graphics.DrawLine(pen, 0, TableLayoutPanel4.Height - 1, TableLayoutPanel4.Width, TableLayoutPanel4.Height - 1)
        End Using
    End Sub

    Private Sub LoadTableData(tableName As String, targetGrid As DataGridView)
        ' سلسلة الاتصال بقاعدة البيانات
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"

        ' استعلام SQL لجلب الأعمدة
        Dim query As String

        ' إذا كان الجدول "employee_information"، نحدد الأعمدة المطلوبة
        If tableName.ToLower() = "employee_information" Then
            query = "SELECT ID, employee_name, address, specialty, phone_number, unit FROM [" & tableName & "]"
        Else
            ' جلب جميع الأعمدة لباقي الجداول
            query = "SELECT * FROM [" & tableName & "]"
        End If

        Using connection As New OleDbConnection(connectionString)
            Using command As New OleDbCommand(query, connection)
                Try
                    connection.Open()

                    ' تعبئة البيانات في DataTable
                    Dim adapter As New OleDbDataAdapter(command)
                    Dim dataTable As New DataTable()
                    adapter.Fill(dataTable)

                    ' إسناد البيانات للـ DataGridView
                    targetGrid.DataSource = dataTable

                    ' ======== إخفاء العمود الأول (مثلاً عمود الـ ID) =========
                    Dim tblNameLower = tableName.ToLower()
                    If tblNameLower <> "employee_information" AndAlso tblNameLower <> "years_of_service" Then
                        If targetGrid.Columns.Count > 0 Then
                            targetGrid.Columns(0).Visible = False
                        End If
                    End If
                    If tblNameLower = "promotion_and_bonus" Then
                        targetGrid.Columns(11).Visible = False
                        targetGrid.Columns(12).Visible = False
                    End If
                    ' =====================================================

                    ' تخصيص الـ DataGridView حسب الحاجة
                    If targetGrid Is DataGridView2 Then CustomizeDataGridView1Headers(targetGrid)
                    If targetGrid Is DataGridView9 Then CustomizeDataGridView2Headers(targetGrid)
                    If targetGrid Is DataGridView4 Then CustomizeDataGridView3Headers(targetGrid)
                    If targetGrid Is DataGridView3 Then CustomizeDataGridView4Headers(targetGrid)
                    If targetGrid Is DataGridView6 Then CustomizeDataGridView5Headers(targetGrid)
                    If targetGrid Is DataGridView5 Then CustomizeDataGridView6Headers(targetGrid)
                    If targetGrid Is DataGridView7 Then CustomizeDataGridView7Headers(targetGrid)
                    If targetGrid Is DataGridView8 Then CustomizeDataGridView8Headers(targetGrid)
                    If targetGrid Is DataGridView1 Then CustomizeDataGridView9Headers(targetGrid)

                Catch ex As Exception
                    MessageBox.Show("حدث خطأ أثناء جلب البيانات من جدول " & tableName & ": " & ex.Message,
                            "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
                End Try
            End Using
        End Using
    End Sub




    ' تخصيص عناوين الأعمدة لـ DataGridView1
    Private Sub CustomizeDataGridView1Headers(targetGrid As DataGridView)
        If targetGrid.Columns.Contains("ID") Then targetGrid.Columns("ID").HeaderText = "المعرف"
        If targetGrid.Columns.Contains("employee_name") Then targetGrid.Columns("employee_name").HeaderText = "اسم الموظف"
        If targetGrid.Columns.Contains("total") Then targetGrid.Columns("total").HeaderText = "المجموع"
        If targetGrid.Columns.Contains("warning") Then targetGrid.Columns("warning").HeaderText = "التحذير"
        If targetGrid.Columns.Contains("from_date") Then targetGrid.Columns("from_date").HeaderText = "من تاريخ"
        If targetGrid.Columns.Contains("to_date") Then targetGrid.Columns("to_date").HeaderText = "إلى تاريخ"
        If targetGrid.Columns.Contains("duration") Then targetGrid.Columns("duration").HeaderText = "المدة"
    End Sub

    ' تخصيص عناوين الأعمدة لـ DataGridView2
    Private Sub CustomizeDataGridView2Headers(targetGrid As DataGridView)
        If targetGrid.Columns.Contains("ID") Then targetGrid.Columns("ID").HeaderText = "المعرف"
        If targetGrid.Columns.Contains("employee_name") Then targetGrid.Columns("employee_name").HeaderText = "اسم الموظف"
        If targetGrid.Columns.Contains("Date_of_oppointment") Then targetGrid.Columns("Date_of_oppointment").HeaderText = "تاريخ التعيين"
        If targetGrid.Columns.Contains("years") Then targetGrid.Columns("years").HeaderText = "ملخص الخدمة (عدد السنوات)"
        If targetGrid.Columns.Contains("months") Then targetGrid.Columns("months").HeaderText = "ملخص الخدمة (عدد الاشهر)"
        If targetGrid.Columns.Contains("days") Then targetGrid.Columns("days").HeaderText = "ملخص الخدمة (عدد الايام)"
    End Sub

    ' تخصيص عناوين الأعمدة لـ DataGridView3
    Private Sub CustomizeDataGridView3Headers(targetGrid As DataGridView)
        If targetGrid.Columns.Contains("ID") Then targetGrid.Columns("ID").HeaderText = "المعرف"
        If targetGrid.Columns.Contains("employee_name") Then targetGrid.Columns("employee_name").HeaderText = "اسم الموظف"
        If targetGrid.Columns.Contains("course_name") Then targetGrid.Columns("course_name").HeaderText = "اسم الدورة"
        If targetGrid.Columns.Contains("result") Then targetGrid.Columns("result").HeaderText = "النتيجة"
        If targetGrid.Columns.Contains("from_date") Then targetGrid.Columns("from_date").HeaderText = "من تاريخ"
        If targetGrid.Columns.Contains("to_date") Then targetGrid.Columns("to_date").HeaderText = "إلى تاريخ"
    End Sub

    ' تخصيص عناوين الأعمدة لـ DataGridView4
    Private Sub CustomizeDataGridView4Headers(targetGrid As DataGridView)
        If targetGrid.Columns.Contains("ID") Then targetGrid.Columns("ID").HeaderText = "المعرف"
        If targetGrid.Columns.Contains("employee_name") Then targetGrid.Columns("employee_name").HeaderText = "اسم الموظف"
        If targetGrid.Columns.Contains("evaluation_score") Then targetGrid.Columns("evaluation_score").HeaderText = "نتيجة التقييم"
        If targetGrid.Columns.Contains("evaluation_date") Then targetGrid.Columns("evaluation_date").HeaderText = "تاريخ التقييم"
        If targetGrid.Columns.Contains("evaluation_rate") Then targetGrid.Columns("evaluation_rate").HeaderText = "تقييم الأداء"
    End Sub

    ' تخصيص عناوين الأعمدة لـ DataGridView5
    Private Sub CustomizeDataGridView5Headers(targetGrid As DataGridView)
        If targetGrid.Columns.Contains("ID") Then targetGrid.Columns("ID").HeaderText = "المعرف"
        If targetGrid.Columns.Contains("employee_name") Then targetGrid.Columns("employee_name").HeaderText = "اسم الموظف"
        If targetGrid.Columns.Contains("type_of_leave") Then targetGrid.Columns("type_of_leave").HeaderText = "نوع الإجازة"
        If targetGrid.Columns.Contains("leave_date") Then targetGrid.Columns("leave_date").HeaderText = "تاريخ الإجازة"
        If targetGrid.Columns.Contains("leave_duration") Then targetGrid.Columns("leave_duration").HeaderText = "مدة الإجازة"
        If targetGrid.Columns.Contains("available_balance") Then targetGrid.Columns("available_balance").HeaderText = "الرصيد المتاح"
        If targetGrid.Columns.Contains("total") Then targetGrid.Columns("total").HeaderText = "المجموع"
    End Sub

    ' تخصيص عناوين الأعمدة لـ DataGridView6
    Private Sub CustomizeDataGridView6Headers(targetGrid As DataGridView)
        If targetGrid.Columns.Contains("ID") Then targetGrid.Columns("ID").HeaderText = "المعرف"
        If targetGrid.Columns.Contains("employee_name") Then targetGrid.Columns("employee_name").HeaderText = "اسم الموظف"
        If targetGrid.Columns.Contains("book_number") Then targetGrid.Columns("book_number").HeaderText = "رقم الكتاب"
        If targetGrid.Columns.Contains("book_date") Then targetGrid.Columns("book_date").HeaderText = "تاريخ الكتاب"
        If targetGrid.Columns.Contains("book_issuing_authority") Then targetGrid.Columns("book_issuing_authority").HeaderText = "جهة إصدار الكتاب"
        If targetGrid.Columns.Contains("type_of_thank_you_book") Then targetGrid.Columns("type_of_thank_you_book").HeaderText = "نوع كتاب الشكر"
    End Sub

    ' تخصيص عناوين الأعمدة لـ DataGridView7
    Private Sub CustomizeDataGridView7Headers(targetGrid As DataGridView)
        If targetGrid.Columns.Contains("ID") Then targetGrid.Columns("ID").HeaderText = "المعرف"
        If targetGrid.Columns.Contains("employee_name") Then targetGrid.Columns("employee_name").HeaderText = "اسم الموظف"
        If targetGrid.Columns.Contains("book_number") Then targetGrid.Columns("book_number").HeaderText = "رقم الكتاب"
        If targetGrid.Columns.Contains("type_of_penalty") Then targetGrid.Columns("type_of_penalty").HeaderText = "نوع العقوبة"
        If targetGrid.Columns.Contains("date_of_penalty") Then targetGrid.Columns("date_of_penalty").HeaderText = "تاريخ العقوبة"
        If targetGrid.Columns.Contains("name_of_the_person_who_recommended_the_penalty") Then
            targetGrid.Columns("name_of_the_person_who_recommended_the_penalty").HeaderText = "اسم الموصي بالعقوبة"
        End If
    End Sub

    ' تخصيص عناوين الأعمدة لـ DataGridView8
    Private Sub CustomizeDataGridView8Headers(targetGrid As DataGridView)
        If targetGrid.Columns.Contains("ID") Then targetGrid.Columns("ID").HeaderText = "المعرف"
        If targetGrid.Columns.Contains("employee_name") Then targetGrid.Columns("employee_name").HeaderText = "اسم الموظف"
        If targetGrid.Columns.Contains("educational_attainment") Then targetGrid.Columns("educational_attainment").HeaderText = "التحصيل الدراسي"
        If targetGrid.Columns.Contains("bonus_date") Then targetGrid.Columns("bonus_date").HeaderText = "تاريخ المكافأة"
        If targetGrid.Columns.Contains("bonus_due_date") Then targetGrid.Columns("bonus_due_date").HeaderText = "تاريخ استحقاق المكافأة"
        If targetGrid.Columns.Contains("promotion_due_date") Then targetGrid.Columns("promotion_due_date").HeaderText = "تاريخ استحقاق الترقية"
        If targetGrid.Columns.Contains("stage") Then targetGrid.Columns("stage").HeaderText = "المرحلة"
        If targetGrid.Columns.Contains("grade") Then targetGrid.Columns("grade").HeaderText = "الدرجة"
        If targetGrid.Columns.Contains("number_of_letters_of_appreciation") Then
            targetGrid.Columns("number_of_letters_of_appreciation").HeaderText = "عدد كتب الشكر"
        End If
        If targetGrid.Columns.Contains("number_of_penalty_letters") Then
            targetGrid.Columns("number_of_penalty_letters").HeaderText = "عدد كتب العقوبات"
        End If
    End Sub

    ' تخصيص عناوين الأعمدة لـ DataGridView8
    Private Sub CustomizeDataGridView9Headers(targetGrid As DataGridView)
        If targetGrid.Columns.Contains("ID") Then targetGrid.Columns("ID").HeaderText = "المعرف"
        If targetGrid.Columns.Contains("employee_name") Then targetGrid.Columns("employee_name").HeaderText = "اسم الموظف"
        If targetGrid.Columns.Contains("address") Then targetGrid.Columns("address").HeaderText = "العنوان"
        If targetGrid.Columns.Contains("specialty") Then targetGrid.Columns("specialty").HeaderText = "التخصص"
        If targetGrid.Columns.Contains("phone_number") Then targetGrid.Columns("phone_number").HeaderText = "رقم الموبايل"
        If targetGrid.Columns.Contains("unit") Then targetGrid.Columns("unit").HeaderText = "الوحدة"
    End Sub

    ' عند تحميل النموذج، نستدعي الدالة لكل جدول
    Private Sub Form1_Load4(sender As Object, e As EventArgs) Handles MyBase.Load
        ' عيّن الرقم المعرف الذي تريد عرضه في كل الجداول

        LoadTableData("employee_information", DataGridView1)
        LoadTableData("absence", DataGridView2)
        LoadTableData("courses", DataGridView4)
        LoadTableData("evaluation", DataGridView3)
        LoadTableData("holidays", DataGridView6)
        LoadTableData("letter_of_thanks", DataGridView5)
        LoadTableData("penalties", DataGridView7)
        LoadTableData("promotion_and_bonus", DataGridView8)
        LoadTableData("years_of_service", DataGridView9)
    End Sub


    Private Sub frmPromotionAndBonus_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' مبدئيًا (اختياري) نلوّن الخلايا إن وجدت قيَمًا
        ColorCells()
    End Sub

    ''' <summary>
    ''' عند تغيّر خاصية Visible للداتا جريد
    ''' إذا أصبحت True، نفحص كل صف:
    '''   - إذا كانت notice = "Not Viewed" → نجعلها "During Viewing" ونحدّث قاعدة البيانات.
    '''   - إذا كانت "Viewed" نلوّن الخلية بلون معين، وإذا كانت "During Viewing" نلوّن بلون آخر.
    ''' </summary>
    Private Sub DataGridView1_VisibleChanged(sender As Object, e As EventArgs) Handles DataGridView8.VisibleChanged
        If DataGridView8.Visible Then
            ' نمرّ على الصفوف ونضبط القيم والتلوين
            UpdateNoticesAndColor()
        End If
    End Sub

    Private Sub UpdateNoticesAndColor()
        ' اسمي الأعمدة في الجدول
        Dim bonusNoticeCol As String = "bonus_due_date_notice"
        Dim promoNoticeCol As String = "promotion_due_date_notice"
        Dim bonusDateCol As String = "bonus_due_date"
        Dim promoDateCol As String = "promotion_due_date"

        ' اجتياز كل صف في DataGridView
        For Each row As DataGridViewRow In DataGridView8.Rows
            If row.IsNewRow Then Continue For ' تجاهل الصف الفارغ

            ' قراءة قيم notice
            Dim bonusNotice As String = Convert.ToString(row.Cells(bonusNoticeCol).Value)
            Dim promoNotice As String = Convert.ToString(row.Cells(promoNoticeCol).Value)

            ' قراءة المعرف الأساسي (ID) و promotionAndBonusID لعمل UPDATE عليهما
            Dim idValue = row.Cells("ID").Value
            Dim promoBonusIDValue = row.Cells("promotionAndBonusID").Value
            If idValue Is Nothing OrElse promoBonusIDValue Is Nothing Then Continue For

            Dim recordID As Integer = CInt(idValue)
            Dim promotionAndBonusID As Integer = CInt(promoBonusIDValue)

            ' ========================
            ' 1) تعديل "Not Viewed" → "During Viewing"
            ' ========================
            Dim needDBUpdate As Boolean = False
            Dim newBonusNotice As String = bonusNotice
            Dim newPromoNotice As String = promoNotice

            If bonusNotice = "Not Viewed" Then
                newBonusNotice = "During Viewing"
                row.Cells(bonusNoticeCol).Value = newBonusNotice
                needDBUpdate = True
            End If

            If promoNotice = "Not Viewed" Then
                newPromoNotice = "During Viewing"
                row.Cells(promoNoticeCol).Value = newPromoNotice
                needDBUpdate = True
            End If

            ' لو حصل تعديل في أي من notice، نعمل استعلام UPDATE لقاعدة البيانات:
            If needDBUpdate Then
                UpdateNoticeInDB(recordID, promotionAndBonusID, newBonusNotice, newPromoNotice)
            End If

            ' ========================
            ' 2) تلوين الخلايا
            ' ========================
            ' إعطاء لون افتراضي للأعمدة
            row.Cells(bonusDateCol).Style.BackColor = Color.White
            row.Cells(promoDateCol).Style.BackColor = Color.White

            ' إذا "During Viewing" → أحمر داكن
            If newBonusNotice = "During Viewing" Then
                row.Cells(bonusDateCol).Style.BackColor = Color.FromArgb(255, 78, 78)
                row.Cells(bonusDateCol).Style.ForeColor = Color.White
            ElseIf newBonusNotice = "Viewed" Then
                row.Cells(bonusDateCol).Style.BackColor = Color.FromArgb(255, 177, 177)
            End If

            If newPromoNotice = "During Viewing" Then
                row.Cells(promoDateCol).Style.BackColor = Color.FromArgb(255, 78, 78)
                row.Cells(promoDateCol).Style.ForeColor = Color.White
            ElseIf newPromoNotice = "Viewed" Then
                row.Cells(promoDateCol).Style.BackColor = Color.FromArgb(255, 177, 177)
            End If
        Next
    End Sub

    ''' <summary>
    ''' تحديث قيم notice في قاعدة البيانات بناءً على ID و promotionAndBonusID
    ''' </summary>
    ''' <param name="id">قيمة عمود ID للسجل</param>
    ''' <param name="promotionAndBonusID">المعرف الفريد لكل سجل</param>
    ''' <param name="bonusVal">القيمة الجديدة لـ bonus_notice</param>
    ''' <param name="promoVal">القيمة الجديدة لـ promo_notice</param>
    Private Sub UpdateNoticeInDB(id As Integer, promotionAndBonusID As Integer, bonusVal As String, promoVal As String)
        Dim connString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim sql As String =
        "UPDATE promotion_and_bonus " &
        "SET bonus_due_date_notice = @bonusVal, " &
        "    promotion_due_date_notice = @promoVal " &
        "WHERE ID = @recordID AND promotionAndBonusID = @promotionAndBonusID"

        Using conn As New OleDbConnection(connString)
            Using cmd As New OleDbCommand(sql, conn)
                cmd.Parameters.AddWithValue("@bonusVal", bonusVal)
                cmd.Parameters.AddWithValue("@promoVal", promoVal)
                cmd.Parameters.AddWithValue("@recordID", id)
                cmd.Parameters.AddWithValue("@promotionAndBonusID", promotionAndBonusID)

                conn.Open()
                cmd.ExecuteNonQuery()
            End Using
        End Using
    End Sub


    ''' <summary>
    ''' إجراء إضافي في حال أردت إعادة تلوين الخلايا دون تعديل notices
    ''' (مثلًا تستدعيه بعد التحميل).
    ''' </summary>
    Private Sub ColorCells()
        Dim bonusDateCol As String = "bonus_due_date"
        Dim promoDateCol As String = "promotion_due_date"
        Dim bonusNoticeCol As String = "bonus_due_date_notice"
        Dim promoNoticeCol As String = "promotion_due_date_notice"

        For Each row As DataGridViewRow In DataGridView8.Rows
            If row.IsNewRow Then Continue For

            Dim bNotice As String = Convert.ToString(row.Cells(bonusNoticeCol).Value)
            Dim pNotice As String = Convert.ToString(row.Cells(promoNoticeCol).Value)

            row.Cells(bonusDateCol).Style.BackColor = Color.White
            row.Cells(promoDateCol).Style.BackColor = Color.White

            If bNotice = "During Viewing" Then
                row.Cells(bonusDateCol).Style.BackColor = Color.FromArgb(255, 78, 78)
                row.Cells(bonusDateCol).Style.ForeColor = Color.White
            ElseIf bNotice = "Viewed" Then
                row.Cells(bonusDateCol).Style.BackColor = Color.FromArgb(255, 177, 177)
            End If

            If pNotice = "During Viewing" Then
                row.Cells(promoDateCol).Style.BackColor = Color.FromArgb(255, 78, 78)
                row.Cells(promoDateCol).Style.ForeColor = Color.White
            ElseIf pNotice = "Viewed" Then
                row.Cells(promoDateCol).Style.BackColor = Color.FromArgb(255, 177, 177)
            End If
        Next
    End Sub


    ' دالة لتحديث ارتفاع Panel8 بناءً على DataGridView المرئية
    Private Sub AdjustPanelHeight(mainPanel As Panel, dataGrids As List(Of DataGridView))
        ' ارتفاع كل صف (ثابت)
        Dim rowHeight As Integer = 55

        ' ارتفاع العناوين
        Dim headerHeight As Integer = 30

        ' هامش إضافي داخل Panel
        Dim padding As Integer = 20

        ' البحث عن DataGridView المرئية
        Dim visibleDataGrid As DataGridView = dataGrids.FirstOrDefault(Function(dgv) dgv.Visible)

        If visibleDataGrid IsNot Nothing Then
            ' حساب عدد الصفوف
            Dim rowCount As Integer = visibleDataGrid.Rows.Count

            ' حساب الارتفاع الجديد للـ Panel
            Dim newHeight As Integer = (rowCount * rowHeight) + headerHeight + padding

            ' تعيين الارتفاع الجديد للـ Panel8
            mainPanel.Height = Math.Max(newHeight, mainPanel.MinimumSize.Height) ' لضمان الحد الأدنى للارتفاع
        Else
            ' إذا لم يكن هناك DataGridView مرئية، اضبط Panel8 إلى الحد الأدنى
            mainPanel.Height = mainPanel.MinimumSize.Height
        End If
    End Sub

    ' استدعاء تحديث الارتفاع عند تغيير رؤية الـ DataGridView
    Private Sub DataGridView_VisibilityChanged(sender As Object, e As EventArgs) _
Handles DataGridView8.VisibleChanged, DataGridView9.VisibleChanged, DataGridView7.VisibleChanged, DataGridView6.VisibleChanged, DataGridView5.VisibleChanged, DataGridView4.VisibleChanged, DataGridView3.VisibleChanged, DataGridView2.VisibleChanged, DataGridView1.VisibleChanged

        ' تحديث ارتفاع Panel8 بناءً على DataGridView المرئية
        AdjustPanelHeight(Panel8, New List(Of DataGridView) From {
    DataGridView1, DataGridView2, DataGridView3, DataGridView4,
    DataGridView5, DataGridView6, DataGridView7, DataGridView8, DataGridView9
})
    End Sub


    ' استدعاء تحديث الارتفاع عند إضافة أو إزالة صفوف
    Private Sub DataGridView_RowsChanged(sender As Object, e As EventArgs) _
Handles DataGridView1.RowsAdded, DataGridView2.RowsAdded, DataGridView3.RowsAdded, DataGridView4.RowsAdded,
        DataGridView5.RowsAdded, DataGridView6.RowsAdded, DataGridView7.RowsAdded, DataGridView8.RowsAdded,
        DataGridView9.RowsAdded, DataGridView1.RowsRemoved, DataGridView2.RowsRemoved, DataGridView3.RowsRemoved,
        DataGridView4.RowsRemoved, DataGridView5.RowsRemoved, DataGridView6.RowsRemoved, DataGridView7.RowsRemoved,
        DataGridView8.RowsRemoved, DataGridView9.RowsRemoved

        ' تحديث ارتفاع Panel8 بناءً على DataGridView المرئية
        AdjustPanelHeight(Panel8, New List(Of DataGridView) From {
    DataGridView1, DataGridView2, DataGridView3, DataGridView4,
    DataGridView5, DataGridView6, DataGridView7, DataGridView8, DataGridView9
})
    End Sub

    ' استدعاء تحديث الارتفاع عند تحميل النموذج
    Private Sub Form1_Load3(sender As Object, e As EventArgs) Handles MyBase.Load
        ' تحديث ارتفاع Panel8 عند التحميل الأولي
        AdjustPanelHeight(Panel8, New List(Of DataGridView) From {
    DataGridView1, DataGridView2, DataGridView3, DataGridView4,
    DataGridView5, DataGridView6, DataGridView7, DataGridView8, DataGridView9
})
    End Sub

    Private Sub DataGridView_RowPostPaint(sender As Object, e As DataGridViewRowPostPaintEventArgs) Handles DataGridView9.RowPostPaint, DataGridView8.RowPostPaint, DataGridView7.RowPostPaint, DataGridView6.RowPostPaint, DataGridView5.RowPostPaint, DataGridView4.RowPostPaint, DataGridView3.RowPostPaint, DataGridView2.RowPostPaint, DataGridView1.RowPostPaint _


        ' حوّل sender إلى DataGridView
        Dim currentGrid As DataGridView = DirectCast(sender, DataGridView)

        ' تحقّق إن كان الصف الحالي هو الأخير في الـcurrentGrid
        If e.RowIndex = currentGrid.Rows.Count - 1 Then
            ' أنشئ قلم لتحديد اللون والسمك
            Using pen As New Pen(Color.FromArgb(160, 160, 160), 1)
                ' الإحداثي الرأسي عند أسفل الصف
                Dim bottomY As Integer = e.RowBounds.Bottom - 6

                ' الحدين الأيسر والأيمن ضمن حدود الصف
                Dim leftX As Integer = e.RowBounds.Left
                Dim rightX As Integer = e.RowBounds.Right

                ' ارسم خطًّا أفقيًّا أسفل الصف الأخير
                e.Graphics.DrawLine(pen, leftX, bottomY, rightX, bottomY)
            End Using
        End If
    End Sub

    Private Sub DataGridView_CellPainting2(sender As Object, e As DataGridViewCellPaintingEventArgs) Handles DataGridView9.CellPainting, DataGridView8.CellPainting, DataGridView7.CellPainting, DataGridView6.CellPainting, DataGridView5.CellPainting, DataGridView4.CellPainting, DataGridView3.CellPainting, DataGridView2.CellPainting, DataGridView1.CellPainting _


        ' تحويل sender إلى DataGridView
        Dim currentGrid As DataGridView = DirectCast(sender, DataGridView)

        ' تحديد شرط التحقق بناءً على اسم الـ DataGridView
        Dim isTargetCell As Boolean = False

        If currentGrid.Name = "DataGridView1" Or currentGrid.Name = "DataGridView9" Then
            isTargetCell = (e.ColumnIndex = 0 AndAlso e.RowIndex >= 0)
        Else
            isTargetCell = (e.ColumnIndex = 1 AndAlso e.RowIndex >= 0)
        End If

        ' إذا تحققت الشروط نقوم بالرسم
        If isTargetCell Then
            ' رسم الخلية بالشكل الافتراضي (الخلفية، النص، ... إلخ)
            e.Paint(e.CellBounds, DataGridViewPaintParts.All)

            ' إنشاء القلم للرسم (لون وسمك الخط)
            Using pen As New Pen(Color.FromArgb(160, 160, 160), 1)
                ' الحصول على الإحداثي X للنهاية (يمين الخلية)
                Dim x As Integer = e.CellBounds.Right - 1
                ' رسم خط عمودي يمثل الحد الأيمن للخلية
                e.Graphics.DrawLine(pen, x, e.CellBounds.Top, x, e.CellBounds.Bottom)
            End Using

            ' منع الرسم الافتراضي مرة أخرى
            e.Handled = True
        End If
    End Sub


    ' تعريف قاموس لتخزين حالة Hover لكل DataGridView
    Private hoverIndices As New Dictionary(Of DataGridView, Point)

    ' إجراء لإضافة الأعمدة المخصصة ومعالجات الأحداث لأي DataGridView
    Private Sub AddCustomButtonColumns(ByVal dgv As DataGridView)
        '--- 1) عمود "عرض التفاصيل" ---
        If Not dgv.Columns.Contains("ActionButton") Then
            Dim actionButtonColumn As New DataGridViewButtonColumn()
            actionButtonColumn.Name = "ActionButton"
            actionButtonColumn.HeaderText = ""
            actionButtonColumn.UseColumnTextForButtonValue = False
            dgv.Columns.Add(actionButtonColumn)
            dgv.Columns("ActionButton").Width = 45
        End If

        '--- 2) عمود "تعديل" ---
        If Not dgv.Columns.Contains("EditButton") Then
            Dim editButtonColumn As New DataGridViewButtonColumn()
            editButtonColumn.Name = "EditButton"
            editButtonColumn.HeaderText = ""
            editButtonColumn.UseColumnTextForButtonValue = False
            dgv.Columns.Add(editButtonColumn)
            dgv.Columns("EditButton").Width = 40
        End If

        '--- 3) عمود "حذف" ---
        If Not dgv.Columns.Contains("DeleteButton") Then
            Dim deleteButtonColumn As New DataGridViewButtonColumn()
            deleteButtonColumn.Name = "DeleteButton"
            deleteButtonColumn.HeaderText = ""
            deleteButtonColumn.UseColumnTextForButtonValue = False
            dgv.Columns.Add(deleteButtonColumn)
            dgv.Columns("DeleteButton").Width = 45
        End If

        ' تأكد من تهيئة حالة Hover لهذا الـ DataGridView في القاموس
        If Not hoverIndices.ContainsKey(dgv) Then
            hoverIndices.Add(dgv, New Point(-1, -1))
        End If

        ' إضافة معالجات الأحداث للـ DataGridView ديناميكيًا
        AddHandler dgv.CellPainting, AddressOf DataGridView_CellPainting
        AddHandler dgv.CellMouseEnter, AddressOf DataGridView_CellMouseEnter
        AddHandler dgv.CellMouseLeave, AddressOf DataGridView_CellMouseLeave
    End Sub

    ' معالج رسم الخلايا (CellPainting)
    Private Sub DataGridView_CellPainting(sender As Object, e As DataGridViewCellPaintingEventArgs)
        Dim dgv As DataGridView = DirectCast(sender, DataGridView)

        ' تخطي الخلايا التي ليست ضمن الأعمدة (مثل RowHeader)
        If e.ColumnIndex < 0 Then Exit Sub

        Dim colName As String = dgv.Columns(e.ColumnIndex).Name.ToLower()

        ' رسم رؤوس الأعمدة لزر التعديل وزر الحذف
        If e.RowIndex = -1 AndAlso (colName = "deletebutton" OrElse colName = "editbutton") Then
            e.Handled = True
            e.PaintBackground(e.ClipBounds, True)
            Using borderPen As New Pen(Color.FromArgb(37, 99, 235), 5)
                e.Graphics.DrawLine(borderPen, e.CellBounds.Right, e.CellBounds.Top + 2, e.CellBounds.Right, e.CellBounds.Bottom - 1)
            End Using
            Exit Sub
        End If

        ' رسم خلايا الأزرار في الأعمدة المخصصة
        If e.RowIndex >= 0 AndAlso (colName = "actionbutton" OrElse colName = "editbutton" OrElse colName = "deletebutton") Then
            e.Handled = True

            ' الحصول على حالة Hover لهذا DataGridView
            Dim currentHover As Point = hoverIndices(dgv)
            Dim isHovered As Boolean = (e.ColumnIndex = currentHover.X AndAlso e.RowIndex = currentHover.Y)

            ' إذا كان الزر هو زر العرض أو التعديل، يتم رسم خط أبيض على الجانب الأيسر
            If colName = "actionbutton" OrElse colName = "editbutton" Then
                e.PaintBackground(e.ClipBounds, True)
                e.Graphics.DrawLine(Pens.White, e.CellBounds.Left, e.CellBounds.Top + 1, e.CellBounds.Left, e.CellBounds.Bottom)
            Else
                e.PaintBackground(e.ClipBounds, True)
            End If

            ' إعداد حجم وموقع الزر داخل الخلية
            Dim buttonSize As Integer = 30  ' يمكنك تعديل الحجم حسب الحاجة
            Dim buttonX As Integer = e.CellBounds.X + (e.CellBounds.Width - buttonSize) \ 2
            Dim buttonY As Integer = e.CellBounds.Y + (e.CellBounds.Height - buttonSize) \ 2
            Dim buttonRect As New Rectangle(buttonX, buttonY, buttonSize, buttonSize)

            Dim buttonColor As Color
            Dim icon As Image = Nothing

            ' تحديد اللون والأيقونة بناءً على العمود وحالة Hover
            Select Case colName
                Case "actionbutton"
                    buttonColor = If(isHovered, Color.FromArgb(25, 80, 200), Color.FromArgb(37, 99, 235))
                    icon = My.Resources.actionIcon
                Case "editbutton"
                    buttonColor = If(isHovered, Color.FromArgb(159, 171, 189), Color.FromArgb(101, 110, 123))
                    icon = My.Resources.editIcon
                Case "deletebutton"
                    buttonColor = If(isHovered, Color.FromArgb(190, 40, 40), Color.FromArgb(218, 51, 51))
                    icon = My.Resources.deleteIcon
            End Select

            ' رسم خلفية الزر
            Using brush As New SolidBrush(buttonColor)
                e.Graphics.FillRectangle(brush, buttonRect)
            End Using

            ' رسم الأيقونة إذا كانت متوفرة
            If icon IsNot Nothing Then
                Dim iconSize As Integer = 16
                Dim iconX As Integer = buttonRect.X + (buttonRect.Width - iconSize) \ 2
                Dim iconY As Integer = buttonRect.Y + (buttonRect.Height - iconSize) \ 2
                e.Graphics.DrawImage(icon, New Rectangle(iconX, iconY, iconSize, iconSize))
            End If
        End If
    End Sub

    ' معالج دخول الفأرة على الخلية (CellMouseEnter)
    Private Sub DataGridView_CellMouseEnter(sender As Object, e As DataGridViewCellEventArgs)
        Dim dgv As DataGridView = DirectCast(sender, DataGridView)
        If e.RowIndex >= 0 AndAlso e.ColumnIndex >= 0 Then
            Dim colName As String = dgv.Columns(e.ColumnIndex).Name.ToLower()
            If colName = "actionbutton" OrElse colName = "editbutton" OrElse colName = "deletebutton" Then
                hoverIndices(dgv) = New Point(e.ColumnIndex, e.RowIndex)
                dgv.InvalidateCell(e.ColumnIndex, e.RowIndex)
            End If
        End If
    End Sub

    ' معالج خروج الفأرة من الخلية (CellMouseLeave)
    Private Sub DataGridView_CellMouseLeave(sender As Object, e As DataGridViewCellEventArgs)
        Dim dgv As DataGridView = DirectCast(sender, DataGridView)
        If hoverIndices.ContainsKey(dgv) Then
            Dim temp As Point = hoverIndices(dgv)
            If temp.X <> -1 AndAlso temp.Y <> -1 Then
                hoverIndices(dgv) = New Point(-1, -1)
                dgv.InvalidateCell(temp.X, temp.Y)
            End If
        End If
    End Sub

    ' استدعاء الإجراء لكل DataGridView عند تحميل الفورم
    Private Sub Form1_Load6(sender As Object, e As EventArgs) Handles MyBase.Load
        ' تأكد من أن لديك 9 DataGridView في الفورم وأنها مسماة بشكل صحيح
        AddCustomButtonColumns(DataGridView1)
        AddCustomButtonColumns(DataGridView2)
        AddCustomButtonColumns(DataGridView3)
        AddCustomButtonColumns(DataGridView4)
        AddCustomButtonColumns(DataGridView5)
        AddCustomButtonColumns(DataGridView6)
        AddCustomButtonColumns(DataGridView7)
        AddCustomButtonColumns(DataGridView8)
        AddCustomButtonColumns(DataGridView9)
    End Sub

    Private Sub DataGrids_CellMouseMove(sender As Object, e As DataGridViewCellMouseEventArgs) Handles DataGridView9.CellMouseMove, DataGridView8.CellMouseMove, DataGridView7.CellMouseMove, DataGridView6.CellMouseMove, DataGridView5.CellMouseMove, DataGridView4.CellMouseMove, DataGridView3.CellMouseMove, DataGridView2.CellMouseMove, DataGridView1.CellMouseMove _


        ' الحصول على DataGridView المرسل
        Dim dgv As DataGridView = CType(sender, DataGridView)

        If e.RowIndex >= 0 AndAlso e.ColumnIndex >= 0 Then
            Dim colName As String = dgv.Columns(e.ColumnIndex).Name.ToLower()
            If colName = "actionbutton" OrElse colName = "editbutton" OrElse colName = "deletebutton" Then
                dgv.Cursor = Cursors.Hand
                Exit Sub
            End If
        End If

        ' بخلاف ذلك نرجع للمؤشر الافتراضي
        dgv.Cursor = Cursors.Default
    End Sub


    '===========================================
    ' الدوال المشتركة للتعامل مع العمليات:
    '===========================================

    ' دالة عرض التفاصيل (تفتح نموذج display_one_employee)
    Private Sub ShowDisplayForm(selectedID As Integer)
        Dim frmDisplay As New display_one_employee()
        frmDisplay.ReceivedText = selectedID
        frmDisplay.Show()
        frmDisplay.WindowState = FormWindowState.Maximized
        Me.Hide()
    End Sub

    ' دالة فتح نموذج التعديل (في حالة وجود نموذج يقبل معرّف واحد فقط)
    Private Sub OpenEditForm(selectedID As Integer, editForm As Form)
        ' مثال: في حالة نموذج employee_information الذي يستخدم الخاصية ReceivedText
        If TypeOf editForm Is employee_information Then
            CType(editForm, employee_information).ReceivedText = selectedID
        End If
        editForm.Show()
        editForm.WindowState = FormWindowState.Maximized
        Me.Close()
    End Sub

    ' دالة حذف عامة تأخذ رسالة تأكيد ودالة تنفيذ عملية الحذف عبر Lambda
    Private Sub DeleteRowWithConfirmation(dgv As DataGridView, selectedRow As DataGridViewRow, confirmMessage As String, deleteAction As Action)
        Dim confirmation As DialogResult = MessageBox.Show(confirmMessage, "تأكيد الحذف", MessageBoxButtons.YesNo, MessageBoxIcon.Warning)
        If confirmation = DialogResult.Yes Then
            Try
                deleteAction() ' استدعاء دالة الحذف المناسبة
                dgv.Rows.Remove(selectedRow)
                MessageBox.Show("تم حذف الصف بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Catch ex As Exception
                MessageBox.Show("حدث خطأ أثناء حذف الصف: " & ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End If
    End Sub

    '===========================================
    ' دوال الحذف الخاصة بكل جدول:
    '===========================================

    Private Sub DeleteRow_EmployeeInformation(rowID As Integer)
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"

        ' قائمة بجميع الجداول التي تحتوي على بيانات الموظف
        Dim tables As String() = {
        "absence",
        "courses",
        "evaluation",
        "holidays",
        "letter_of_thanks",
        "penalties",
        "promotion_and_bonus",
        "years_of_service"
    }

        ' بدء عملية الحذف باستخدام معاملة (Transaction)
        Try
            Using connection As New OleDbConnection(connectionString)
                connection.Open()

                ' إنشاء معاملة
                Using transaction As OleDbTransaction = connection.BeginTransaction()
                    Try
                        ' حذف جميع البيانات من كل الجداول المرتبطة
                        For Each table In tables
                            Dim deleteQuery As String = $"DELETE FROM [{table}] WHERE ID = @ID"
                            Using command As New OleDbCommand(deleteQuery, connection, transaction)
                                command.Parameters.AddWithValue("@ID", rowID)
                                command.ExecuteNonQuery()
                            End Using
                        Next

                        ' حذف البيانات من جدول الموظفين
                        Dim deleteEmployeeQuery As String = "DELETE FROM employee_information WHERE ID = @ID"
                        Using command As New OleDbCommand(deleteEmployeeQuery, connection, transaction)
                            command.Parameters.AddWithValue("@ID", rowID)
                            command.ExecuteNonQuery()
                        End Using

                        ' تأكيد تنفيذ المعاملة (حذف جميع البيانات بنجاح)
                        transaction.Commit()

                        MessageBox.Show("تم حذف جميع بيانات الموظف بنجاح.", "نجاح", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Catch ex As Exception
                        ' في حالة حدوث خطأ، يتم التراجع عن جميع العمليات
                        transaction.Rollback()
                        MessageBox.Show("حدث خطأ أثناء حذف بيانات الموظف: " & ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
                    End Try
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("خطأ عام أثناء حذف البيانات: " & ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub DeleteRow_Absence(empID As Integer, absID As Integer)
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim query As String = "DELETE FROM absence WHERE ID = @ID AND absenceID = @absID"
        Try
            Using connection As New OleDbConnection(connectionString)
                Using command As New OleDbCommand(query, connection)
                    command.Parameters.AddWithValue("@ID", empID)
                    command.Parameters.AddWithValue("@absID", absID)
                    connection.Open()
                    command.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            Throw New Exception("خطأ أثناء حذف بيانات الغياب: " & ex.Message)
        End Try
    End Sub

    Private Sub DeleteRow_Courses(empID As Integer, courseID As Integer)
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim query As String = "DELETE FROM courses WHERE ID = @ID AND coursesID = @courseID"
        Try
            Using connection As New OleDbConnection(connectionString)
                Using command As New OleDbCommand(query, connection)
                    command.Parameters.AddWithValue("@ID", empID)
                    command.Parameters.AddWithValue("@courseID", courseID)
                    connection.Open()
                    command.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            Throw New Exception("خطأ أثناء حذف بيانات الدورة: " & ex.Message)
        End Try
    End Sub

    Private Sub DeleteRow_Evaluation(empID As Integer, evalID As Integer)
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim query As String = "DELETE FROM evaluation WHERE ID = @ID AND evaluationID = @evalID"
        Try
            Using connection As New OleDbConnection(connectionString)
                Using command As New OleDbCommand(query, connection)
                    command.Parameters.AddWithValue("@ID", empID)
                    command.Parameters.AddWithValue("@evalID", evalID)
                    connection.Open()
                    command.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            Throw New Exception("خطأ أثناء حذف بيانات التقييم: " & ex.Message)
        End Try
    End Sub

    Private Sub DeleteRow_Holidays(empID As Integer, holID As Integer)
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim query As String = "DELETE FROM holidays WHERE ID = @ID AND holidaysID = @holID"
        Try
            Using connection As New OleDbConnection(connectionString)
                Using command As New OleDbCommand(query, connection)
                    command.Parameters.AddWithValue("@ID", empID)
                    command.Parameters.AddWithValue("@holID", holID)
                    connection.Open()
                    command.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            Throw New Exception("خطأ أثناء حذف بيانات الإجازة: " & ex.Message)
        End Try
    End Sub

    Private Sub DeleteRow_LetterOfThanks(empID As Integer, ltID As Integer)
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim query As String = "DELETE FROM letter_of_thanks WHERE ID = @ID AND letterOfThanksID = @ltID"
        Try
            Using connection As New OleDbConnection(connectionString)
                Using command As New OleDbCommand(query, connection)
                    command.Parameters.AddWithValue("@ID", empID)
                    command.Parameters.AddWithValue("@ltID", ltID)
                    connection.Open()
                    command.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            Throw New Exception("خطأ أثناء حذف بيانات خطاب الشكر: " & ex.Message)
        End Try
    End Sub

    Private Sub DeleteRow_Penalties(empID As Integer, penID As Integer)
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim query As String = "DELETE FROM penalties WHERE ID = @ID AND PenaltiesID = @penID"
        Try
            Using connection As New OleDbConnection(connectionString)
                Using command As New OleDbCommand(query, connection)
                    command.Parameters.AddWithValue("@ID", empID)
                    command.Parameters.AddWithValue("@penID", penID)
                    connection.Open()
                    command.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            Throw New Exception("خطأ أثناء حذف بيانات العقوبة: " & ex.Message)
        End Try
    End Sub

    Private Sub DeleteRow_PromotionAndBonus(empID As Integer, promoID As Integer)
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim query As String = "DELETE FROM promotion_and_bonus WHERE ID = @ID AND promotionAndBonusID = @promoID"
        Try
            Using connection As New OleDbConnection(connectionString)
                Using command As New OleDbCommand(query, connection)
                    command.Parameters.AddWithValue("@ID", empID)
                    command.Parameters.AddWithValue("@promoID", promoID)
                    connection.Open()
                    command.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            Throw New Exception("خطأ أثناء حذف بيانات الترقية/المكافأة: " & ex.Message)
        End Try
    End Sub

    Private Sub DeleteRow_YearsOfService(rowID As Integer)
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim query As String = "DELETE FROM years_of_service WHERE ID = @ID"
        Try
            Using connection As New OleDbConnection(connectionString)
                Using command As New OleDbCommand(query, connection)
                    command.Parameters.AddWithValue("@ID", rowID)
                    connection.Open()
                    command.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            Throw New Exception("خطأ أثناء حذف بيانات سجل الخدمة: " & ex.Message)
        End Try
    End Sub

    '===========================================
    ' أحداث DataGridView لكل جدول:
    '===========================================

    ' 1) DataGridView1 مع جدول employee_information
    Private Sub DataGridView1_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellContentClick
        If e.RowIndex < 0 Then Exit Sub

        Dim selectedRow As DataGridViewRow = DataGridView1.Rows(e.RowIndex)
        Dim selectedID As Integer = CInt(selectedRow.Cells("ID").Value)
        Dim colName As String = DataGridView1.Columns(e.ColumnIndex).Name

        Select Case colName
            Case "ActionButton"
                ShowDisplayForm(selectedID)
            Case "EditButton"
                OpenEditForm(selectedID, New employee_information())
            Case "DeleteButton"
                Dim confirmMsg As String = $"هل أنت متأكد أنك تريد حذف الموظف '{selectedRow.Cells("employee_name").Value}'؟"
                DeleteRowWithConfirmation(DataGridView1, selectedRow, confirmMsg, Sub() DeleteRow_EmployeeInformation(selectedID))
        End Select
    End Sub

    ' 2) DataGridView2 مع جدول absence
    Private Sub DataGridView2_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView2.CellContentClick
        If e.RowIndex < 0 Then Exit Sub

        Dim selectedRow As DataGridViewRow = DataGridView2.Rows(e.RowIndex)
        Dim selectedID As Integer = CInt(selectedRow.Cells("ID").Value)
        Dim colName As String = DataGridView2.Columns(e.ColumnIndex).Name

        Select Case colName
            Case "ActionButton"
                ShowDisplayForm(selectedID)
            Case "EditButton"
                Dim selectedAbsenceID As Integer = CInt(selectedRow.Cells("absenceID").Value)
                Dim frmEditAbsence As New absence()
                frmEditAbsence.ReceivedID = selectedID
                frmEditAbsence.ReceivedAbsenceID = selectedAbsenceID
                frmEditAbsence.Show()
                frmEditAbsence.WindowState = FormWindowState.Maximized
                Me.Close()
            Case "DeleteButton"
                Dim selectedAbsenceID As Integer = CInt(selectedRow.Cells("absenceID").Value)
                Dim confirmMsg As String = $"هل أنت متأكد أنك تريد حذف سجل الغياب للموظف '{selectedRow.Cells("employee_name").Value}'؟"
                DeleteRowWithConfirmation(DataGridView2, selectedRow, confirmMsg, Sub() DeleteRow_Absence(selectedID, selectedAbsenceID))
        End Select
    End Sub

    ' 3) DataGridView4 مع جدول courses
    Private Sub DataGridView4_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView4.CellContentClick
        If e.RowIndex < 0 Then Exit Sub

        Dim selectedRow As DataGridViewRow = DataGridView4.Rows(e.RowIndex)
        Dim selectedID As Integer = CInt(selectedRow.Cells("ID").Value)
        Dim colName As String = DataGridView4.Columns(e.ColumnIndex).Name

        Select Case colName
            Case "ActionButton"
                ShowDisplayForm(selectedID)
            Case "EditButton"
                Dim selectedCourseID As Integer = CInt(selectedRow.Cells("coursesID").Value)
                Dim frmEditCourse As New courses()
                frmEditCourse.ReceivedID = selectedID
                frmEditCourse.ReceivedCourseID = selectedCourseID
                frmEditCourse.Show()
                frmEditCourse.WindowState = FormWindowState.Maximized
                Me.Close()
            Case "DeleteButton"
                Dim selectedCourseID As Integer = CInt(selectedRow.Cells("coursesID").Value)
                Dim confirmMsg As String = $"هل تريد حذف دورة الموظف '{selectedRow.Cells("employee_name").Value}'؟"
                DeleteRowWithConfirmation(DataGridView4, selectedRow, confirmMsg, Sub() DeleteRow_Courses(selectedID, selectedCourseID))
        End Select
    End Sub

    ' 4) DataGridView3 مع جدول evaluation
    Private Sub DataGridView3_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView3.CellContentClick
        If e.RowIndex < 0 Then Exit Sub

        Dim selectedRow As DataGridViewRow = DataGridView3.Rows(e.RowIndex)
        Dim selectedID As Integer = CInt(selectedRow.Cells("ID").Value)
        Dim colName As String = DataGridView3.Columns(e.ColumnIndex).Name

        Select Case colName
            Case "ActionButton"
                ShowDisplayForm(selectedID)
            Case "EditButton"
                Dim evaluationID As Integer = CInt(selectedRow.Cells("evaluationID").Value)
                Dim frmEvalEdit As New evaluation()
                frmEvalEdit.ReceivedID = selectedID
                frmEvalEdit.ReceivedEvaluationID = evaluationID
                frmEvalEdit.Show()
                frmEvalEdit.WindowState = FormWindowState.Maximized
                Me.Close()
            Case "DeleteButton"
                Dim evaluationID As Integer = CInt(selectedRow.Cells("evaluationID").Value)
                Dim confirmMsg As String = $"هل تريد حذف تقييم الموظف '{selectedRow.Cells("employee_name").Value}'؟"
                DeleteRowWithConfirmation(DataGridView3, selectedRow, confirmMsg, Sub() DeleteRow_Evaluation(selectedID, evaluationID))
        End Select
    End Sub

    ' 5) DataGridView6 مع جدول holidays
    Private Sub DataGridView6_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView6.CellContentClick
        If e.RowIndex < 0 Then Exit Sub

        Dim selectedRow As DataGridViewRow = DataGridView6.Rows(e.RowIndex)
        Dim selectedID As Integer = CInt(selectedRow.Cells("ID").Value)
        Dim colName As String = DataGridView6.Columns(e.ColumnIndex).Name

        Select Case colName
            Case "ActionButton"
                ShowDisplayForm(selectedID)
            Case "EditButton"
                Dim holidayID As Integer = CInt(selectedRow.Cells("holidaysID").Value)
                Dim frmHolidayEdit As New holidays()
                frmHolidayEdit.ReceivedID = selectedID
                frmHolidayEdit.ReceivedHolidayID = holidayID
                frmHolidayEdit.Show()
                frmHolidayEdit.WindowState = FormWindowState.Maximized
                Me.Close()
            Case "DeleteButton"
                Dim holidayID As Integer = CInt(selectedRow.Cells("holidaysID").Value)
                Dim confirmMsg As String = $"هل تريد حذف إجازة الموظف '{selectedRow.Cells("employee_name").Value}'؟"
                DeleteRowWithConfirmation(DataGridView6, selectedRow, confirmMsg, Sub() DeleteRow_Holidays(selectedID, holidayID))
        End Select
    End Sub

    ' 6) DataGridView5 مع جدول letter_of_thanks
    Private Sub DataGridView5_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView5.CellContentClick
        If e.RowIndex < 0 Then Exit Sub

        Dim selectedRow As DataGridViewRow = DataGridView5.Rows(e.RowIndex)
        Dim selectedID As Integer = CInt(selectedRow.Cells("ID").Value)
        Dim colName As String = DataGridView5.Columns(e.ColumnIndex).Name

        Select Case colName
            Case "ActionButton"
                ShowDisplayForm(selectedID)
            Case "EditButton"
                Dim letterID As Integer = CInt(selectedRow.Cells("letterOfThanksID").Value)
                Dim frmLetterEdit As New letter_of_thanks()
                frmLetterEdit.ReceivedID = selectedID
                frmLetterEdit.ReceivedLetterID = letterID
                frmLetterEdit.Show()
                frmLetterEdit.WindowState = FormWindowState.Maximized
                Me.Close()
            Case "DeleteButton"
                Dim letterID As Integer = CInt(selectedRow.Cells("letterOfThanksID").Value)
                Dim confirmMsg As String = $"هل تريد حذف خطاب الشكر للموظف '{selectedRow.Cells("employee_name").Value}'؟"
                DeleteRowWithConfirmation(DataGridView5, selectedRow, confirmMsg, Sub() DeleteRow_LetterOfThanks(selectedID, letterID))
        End Select
    End Sub

    ' 7) DataGridView7 مع جدول penalties
    Private Sub DataGridView7_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView7.CellContentClick
        If e.RowIndex < 0 Then Exit Sub

        Dim selectedRow As DataGridViewRow = DataGridView7.Rows(e.RowIndex)
        Dim selectedID As Integer = CInt(selectedRow.Cells("ID").Value)
        Dim colName As String = DataGridView7.Columns(e.ColumnIndex).Name

        Select Case colName
            Case "ActionButton"
                ShowDisplayForm(selectedID)
            Case "EditButton"
                Dim penaltyID As Integer = CInt(selectedRow.Cells("PenaltiesID").Value)
                Dim frmPenaltyEdit As New penalties()
                frmPenaltyEdit.ReceivedID = selectedID
                frmPenaltyEdit.ReceivedPenaltyID = penaltyID
                frmPenaltyEdit.Show()
                frmPenaltyEdit.WindowState = FormWindowState.Maximized
                Me.Close()
            Case "DeleteButton"
                Dim penaltyID As Integer = CInt(selectedRow.Cells("PenaltiesID").Value)
                Dim confirmMsg As String = $"هل تريد حذف عقوبة الموظف '{selectedRow.Cells("employee_name").Value}'؟"
                DeleteRowWithConfirmation(DataGridView7, selectedRow, confirmMsg, Sub() DeleteRow_Penalties(selectedID, penaltyID))
        End Select
    End Sub

    ' 8) DataGridView8 مع جدول promotion_and_bonus
    Private Sub DataGridView8_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView8.CellContentClick
        If e.RowIndex < 0 Then Exit Sub

        Dim selectedRow As DataGridViewRow = DataGridView8.Rows(e.RowIndex)
        Dim selectedID As Integer = CInt(selectedRow.Cells("ID").Value)
        Dim colName As String = DataGridView8.Columns(e.ColumnIndex).Name

        Select Case colName
            Case "ActionButton"
                ShowDisplayForm(selectedID)
            Case "EditButton"
                Dim promoID As Integer = CInt(selectedRow.Cells("promotionAndBonusID").Value)
                Dim frmPromoEdit As New promotion_and_bonus()
                frmPromoEdit.ReceivedID = selectedID
                frmPromoEdit.ReceivedPromoID = promoID
                frmPromoEdit.Show()
                frmPromoEdit.WindowState = FormWindowState.Maximized
                Me.Close()
            Case "DeleteButton"
                Dim promoID As Integer = CInt(selectedRow.Cells("promotionAndBonusID").Value)
                Dim confirmMsg As String = $"هل تريد حذف الترقية/المكافأة للموظف '{selectedRow.Cells("employee_name").Value}'؟"
                DeleteRowWithConfirmation(DataGridView8, selectedRow, confirmMsg, Sub() DeleteRow_PromotionAndBonus(selectedID, promoID))
        End Select
    End Sub

    ' 9) DataGridView9 مع جدول years_of_service
    Private Sub DataGridView9_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView9.CellContentClick
        If e.RowIndex < 0 Then Exit Sub

        Dim selectedRow As DataGridViewRow = DataGridView9.Rows(e.RowIndex)
        Dim selectedID As Integer = CInt(selectedRow.Cells("ID").Value)
        Dim colName As String = DataGridView9.Columns(e.ColumnIndex).Name

        Select Case colName
            Case "ActionButton"
                ShowDisplayForm(selectedID)
            Case "EditButton"
                Dim frmYosEdit As New years_of_service()
                frmYosEdit.ReceivedID = selectedID
                frmYosEdit.Show()
                frmYosEdit.WindowState = FormWindowState.Maximized
                Me.Close()
            Case "DeleteButton"
                Dim confirmMsg As String = $"هل أنت متأكد أنك تريد حذف سجل خدمة الموظف '{selectedRow.Cells("employee_name").Value}'؟"
                DeleteRowWithConfirmation(DataGridView9, selectedRow, confirmMsg, Sub() DeleteRow_YearsOfService(selectedID))
        End Select
    End Sub


    Private Sub DataGrids_Enter(sender As Object, e As EventArgs) Handles DataGridView9.Enter, DataGridView8.Enter, DataGridView7.Enter, DataGridView6.Enter, DataGridView5.Enter, DataGridView4.Enter, DataGridView3.Enter, DataGridView2.Enter, DataGridView1.Enter _
        ' الحصول على DataGridView المرسل
        Dim dgv As DataGridView = CType(sender, DataGridView)

        ' إلغاء التركيز عن أي عنصر داخل DataGridView
        Me.ActiveControl = Nothing
    End Sub

    Private Sub Button1_Click_1(sender As Object, e As EventArgs) Handles Button1.Click
        If DataGridView1.Visible Then
            employee_information_form_report.Show()
            employee_information_form_report.WindowState = WindowState.Maximized
        ElseIf DataGridView2.Visible Then
            absence_form_report.Show()
            absence_form_report.WindowState = WindowState.Maximized
        ElseIf DataGridView3.Visible Then
            evaluation_form_report.Show()
            evaluation_form_report.WindowState = WindowState.Maximized
        ElseIf DataGridView4.Visible Then
            courses_form_report.Show()
            courses_form_report.WindowState = WindowState.Maximized
        ElseIf DataGridView5.Visible Then
            letter_of_thanks_form_report.Show()
            letter_of_thanks_form_report.WindowState = WindowState.Maximized
        ElseIf DataGridView6.Visible Then
            holidays_form_report.Show()
            holidays_form_report.WindowState = WindowState.Maximized
        ElseIf DataGridView7.Visible Then
            penalties_form_report.Show()
            holidays_form_report.WindowState = WindowState.Maximized
        ElseIf DataGridView8.Visible Then
            promotion_and_bonus_form_report.Show()
            promotion_and_bonus_form_report.WindowState = WindowState.Maximized
        ElseIf DataGridView9.Visible Then
            years_of_service_form_report.Show()
            years_of_service_form_report.WindowState = WindowState.Maximized
        Else
            MessageBox.Show("لم يتم تحديد أي جدول بيانات لعرض النموذج المناسب.", "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Warning)
        End If
    End Sub

    Private Sub TableLayoutPanel6_Paint(sender As Object, e As PaintEventArgs) Handles TableLayoutPanel6.Paint

    End Sub

    '------------------------------------------------------------------------------------
    ' نهاية الجسم
    '------------------------------------------------------------------------------------

End Class
