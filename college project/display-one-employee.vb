Imports System.Data.OleDb
Imports System.IO


Public Class display_one_employee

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
    ' بداية الراس
    '------------------------------------------------------------------------------------



    Private Sub PictureBox6_Click(sender As Object, e As EventArgs) Handles PictureBox6.Click
        frmEmployeeDetails.Show()
        Timer1.Start()
    End Sub

    Private Sub Timer1_Tick(sender As Object, e As EventArgs) Handles Timer1.Tick
        Timer1.Stop()
        Me.Close()
    End Sub

    Private Sub PictureBox4_Click(sender As Object, e As EventArgs) Handles PictureBox4.Click
        home_page.Show()
        frmEmployeeDetails.Close()
        Timer1.Start()
    End Sub

    ' رسم النص مع الخط السفلي
    Private Sub Label16_Paint(sender As Object, e As PaintEventArgs) Handles Label16.Paint
        Dim text As String = Label16.Text
        Dim font As Font = Label16.Font
        Dim brush As Brush = New SolidBrush(Label16.ForeColor)
        Dim textSize As SizeF = e.Graphics.MeasureString(text, font)
        Dim textX As Single = (Label16.Width - textSize.Width) / 2
        Dim textY As Single = (Label16.Height - textSize.Height) / 2

        e.Graphics.Clear(Label16.BackColor)
        e.Graphics.DrawString(text, font, brush, textX, textY)

        Dim lineY As Single = textY + textSize.Height + 4
        Dim lineXStart As Single = textX + (textSize.Width * 3 / 8)
        Dim lineXEnd As Single = textX + (textSize.Width * 5 / 8)

        Using linePen As New Pen(Color.Blue, 3)
            e.Graphics.DrawLine(linePen, lineXStart, lineY, lineXEnd, lineY)
        End Using
    End Sub


    '------------------------------------------------------------------------------------
    ' بداية الراس
    '------------------------------------------------------------------------------------

    '------------------------------------------------------------------------------------
    ' بداية الجسم
    '------------------------------------------------------------------------------------

    ' خاصية عامة لتخزين النص القادم من Form1
    Public Property ReceivedText As String

    Private Sub Panel_Paint(sender As Object, e As PaintEventArgs) _
        Handles box1.Paint, box2.Paint, box3.Paint, box4.Paint, box5.Paint, box6.Paint, box7.Paint,
                box8.Paint, box9.Paint, box10.Paint, box11.Paint, box12.Paint, box13.Paint, box14.Paint, box15.Paint

        Dim panel As Panel = CType(sender, Panel)
        Using pen As New Pen(Color.FromArgb(226, 236, 240), 1)
            e.Graphics.DrawRectangle(pen, 0, 0, panel.ClientRectangle.Width - 1, panel.ClientRectangle.Height - 1)
        End Using
    End Sub

    ' دالة عامة لتحميل بيانات جدول معين في DataGridView محدد
    Private Sub LoadTableData(tableName As String, targetGrid As DataGridView, employeeID As Integer)
        ' سلسلة الاتصال بقاعدة البيانات
        Dim connectionString As String =
    "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"

        ' استعلام SQL لجلب الصفوف التي يكون فيها عمود ID مساوياً للرقم المحدَّد
        Dim query As String = "SELECT * FROM [" & tableName & "] WHERE ID = @empID"

        Using connection As New OleDbConnection(connectionString)
            Using command As New OleDbCommand(query, connection)
                ' إضافة باراميتر الاستعلام
                command.Parameters.AddWithValue("@empID", employeeID)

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

                    ' (كود تحميل البيانات يبقى كما هو)
                    ' بعد ملء الـ DataGridView، استدعِ دالة التخصيص المناسبة بناءً على DataGridView المحدد
                    If targetGrid Is DataGridView1 Then CustomizeDataGridView1Headers(targetGrid)
                    If targetGrid Is DataGridView2 Then CustomizeDataGridView2Headers(targetGrid)
                    If targetGrid Is DataGridView3 Then CustomizeDataGridView3Headers(targetGrid)
                    If targetGrid Is DataGridView4 Then CustomizeDataGridView4Headers(targetGrid)
                    If targetGrid Is DataGridView5 Then CustomizeDataGridView5Headers(targetGrid)
                    If targetGrid Is DataGridView6 Then CustomizeDataGridView6Headers(targetGrid)
                    If targetGrid Is DataGridView7 Then CustomizeDataGridView7Headers(targetGrid)
                    If targetGrid Is DataGridView8 Then CustomizeDataGridView8Headers(targetGrid)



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

    ' عند تحميل النموذج، نستدعي الدالة لكل جدول
    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' عيّن الرقم المعرف الذي تريد عرضه في كل الجداول
        Dim myID As Integer = ReceivedText  ' أو أي قيمة تريدها

        LoadTableData("absence", DataGridView1, myID)
        LoadTableData("courses", DataGridView3, myID)
        LoadTableData("evaluation", DataGridView4, myID)
        LoadTableData("holidays", DataGridView5, myID)
        LoadTableData("letter_of_thanks", DataGridView6, myID)
        LoadTableData("penalties", DataGridView7, myID)
        LoadTableData("promotion_and_bonus", DataGridView8, myID)
        LoadTableData("years_of_service", DataGridView2, myID)
    End Sub


    Private Sub DataGridView_RowPostPaint(sender As Object, e As DataGridViewRowPostPaintEventArgs) _
    Handles DataGridView1.RowPostPaint, DataGridView2.RowPostPaint, DataGridView3.RowPostPaint,
            DataGridView4.RowPostPaint, DataGridView5.RowPostPaint, DataGridView6.RowPostPaint,
            DataGridView7.RowPostPaint, DataGridView8.RowPostPaint

        ' حوّل sender إلى DataGridView
        Dim currentGrid As DataGridView = DirectCast(sender, DataGridView)

        ' تحقّق إن كان الصف الحالي هو الأخير في الـcurrentGrid
        If e.RowIndex = currentGrid.Rows.Count - 1 Then
            ' أنشئ قلم لتحديد اللون والسمك
            Using pen As New Pen(Color.FromArgb(160, 160, 160), 1)
                ' الإحداثي الرأسي عند أسفل الصف
                Dim bottomY As Integer = e.RowBounds.Bottom - 1

                ' الحدين الأيسر والأيمن ضمن حدود الصف
                Dim leftX As Integer = e.RowBounds.Left
                Dim rightX As Integer = e.RowBounds.Right

                ' ارسم خطًّا أفقيًّا أسفل الصف الأخير
                e.Graphics.DrawLine(pen, leftX, bottomY, rightX, bottomY)
            End Using
        End If
    End Sub

    Private Sub DataGridView_CellPainting(sender As Object, e As DataGridViewCellPaintingEventArgs) _
    Handles DataGridView1.CellPainting, DataGridView2.CellPainting, DataGridView3.CellPainting,
            DataGridView4.CellPainting, DataGridView5.CellPainting, DataGridView6.CellPainting,
            DataGridView7.CellPainting, DataGridView8.CellPainting

        ' تحويل sender إلى DataGridView
        Dim currentGrid As DataGridView = DirectCast(sender, DataGridView)

        ' تحديد شرط التحقق بناءً على اسم الـ DataGridView
        Dim isTargetCell As Boolean = False

        If currentGrid.Name = "DataGridView2" Then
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




    ' رسم النص مع الخط السفلي
    Private Sub Labels_Paint(sender As Object, e As PaintEventArgs) _
     Handles Label15.Paint, Label40.Paint, Label39.Paint, Label38.Paint, Label37.Paint, Label36.Paint, Label35.Paint, Label34.Paint

        ' الحصول على الـ Label الذي أثار الحدث
        Dim currentLabel As Label = DirectCast(sender, Label)

        Using pen As New Pen(Color.FromArgb(37, 99, 235), 3)
            e.Graphics.DrawLine(pen, currentLabel.Width - 3, currentLabel.Height, currentLabel.Width - 3, 0)
        End Using

    End Sub


    ' جلب بيانات موظف (بما في ذلك الصورة) استناداً إلى رقم المعرف
    Private Sub GetEmployeeNameById(employeeId As String)
        ' سلسلة الاتصال بقاعدة البيانات (عدّل المسار إذا لزم)
        Dim connectionString As String =
            "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"

        ' استعلام SQL لجلب بيانات الموظف ذي المعرف المعطى
        ' أضفنا الحقل photo
        Dim query As String = "SELECT ID, employee_name, address, specialty, phone_number, unit, division, " &
                              "       administrative_order, civil_status_id_number, department_id_number, gender, " &
                              "       educational_attainment, marital_status, birth, date_of_appointment, photo " &
                              "FROM employee_information " &
                              "WHERE ID = @empID"

        Using connection As New OleDbConnection(connectionString)
            Using command As New OleDbCommand(query, connection)
                ' إضافة الباراميتر (المعامل) الخاص بـempID
                command.Parameters.AddWithValue("@empID", employeeId)

                Try
                    ' فتح الاتصال
                    connection.Open()

                    ' إنشاء DataTable لقراءة النتائج
                    Dim adapter As New OleDbDataAdapter(command)
                    Dim dt As New DataTable()
                    adapter.Fill(dt)

                    If dt.Rows.Count > 0 Then
                        ' يفترض أننا نريد الصف الأول فقط (سجل واحد)
                        Dim row As DataRow = dt.Rows(0)

                        ' تعبئة الـLabels بالقيم
                        employeeInformationLable1.Text = row("ID").ToString()
                        employeeInformationLable2.Text = row("employee_name").ToString()
                        employeeInformationLable3.Text = row("address").ToString()
                        employeeInformationLable4.Text = row("specialty").ToString()
                        employeeInformationLable5.Text = row("phone_number").ToString()
                        employeeInformationLable6.Text = row("unit").ToString()
                        employeeInformationLable7.Text = row("division").ToString()
                        employeeInformationLable8.Text = row("administrative_order").ToString()
                        employeeInformationLable9.Text = row("civil_status_id_number").ToString()
                        employeeInformationLable10.Text = row("department_id_number").ToString()
                        employeeInformationLable11.Text = row("gender").ToString()
                        employeeInformationLable12.Text = row("educational_attainment").ToString()
                        employeeInformationLable13.Text = row("marital_status").ToString()
                        employeeInformationLable14.Text = row("birth").ToString()
                        employeeInformationLable15.Text = row("date_of_appointment").ToString()

                        ' جلب الصورة من الحقل photo إذا لم يكن NULL
                        If Not IsDBNull(row("photo")) Then
                            ' قراءة البيانات الثنائية (بايتات الصورة)
                            Dim photoBytes As Byte() = DirectCast(row("photo"), Byte())

                            ' إذا كان لدينا بيانات فعلية
                            If photoBytes IsNot Nothing AndAlso photoBytes.Length > 0 Then
                                ' استخدام MemoryStream لتحويلها إلى كائن Image
                                Using ms As New MemoryStream(photoBytes)
                                    PictureBox2.Image = Image.FromStream(ms)
                                End Using
                            Else
                                ' لا توجد بيانات في الحقل
                                PictureBox2.Image = Nothing
                            End If
                        Else
                            ' إذا كانت القيمة فارغة في قاعدة البيانات
                            PictureBox2.Image = Nothing
                        End If

                    Else
                        MessageBox.Show("لا يوجد موظف بالمعرف الذي أدخلته.", "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    End If

                Catch ex As Exception
                    MessageBox.Show("حدث خطأ أثناء جلب البيانات: " & ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
                End Try
            End Using
        End Using
    End Sub



    Private Sub Form_loud(sender As Object, e As EventArgs) Handles Me.Load
        Dim employeeId As String = ReceivedText

        If String.IsNullOrWhiteSpace(employeeId) Then
            MessageBox.Show("يرجى إدخال رقم المعرف.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If

        GetEmployeeNameById(ReceivedText)
    End Sub


    ' دالة لتحديث ارتفاع DataGridView بناءً على عدد الصفوف
    Private Sub AdjustDataGridViewHeight(dataGridView As DataGridView)
        ' ارتفاع كل صف (ثابت)
        Dim rowHeight As Integer = 55

        ' ارتفاع العناوين
        Dim headerHeight As Integer = dataGridView.ColumnHeadersHeight

        ' عدد الصفوف
        Dim rowCount As Integer = dataGridView.Rows.Count

        ' حساب الارتفاع الإجمالي
        Dim totalHeight As Integer = (rowCount * rowHeight) + headerHeight

        ' تعيين الارتفاع الجديد لـ DataGridView
        dataGridView.Height = totalHeight
    End Sub

    ' استدعاء تحديث الارتفاع عند إضافة أو إزالة صفوف
    Private Sub DataGridView_RowsAdded(sender As Object, e As DataGridViewRowsAddedEventArgs) _
        Handles DataGridView1.RowsAdded, DataGridView2.RowsAdded, DataGridView3.RowsAdded, DataGridView4.RowsAdded,
                DataGridView5.RowsAdded, DataGridView6.RowsAdded, DataGridView7.RowsAdded, DataGridView8.RowsAdded
        AdjustDataGridViewHeight(DirectCast(sender, DataGridView))
    End Sub

    Private Sub DataGridView_RowsRemoved(sender As Object, e As DataGridViewRowsRemovedEventArgs) _
        Handles DataGridView1.RowsRemoved, DataGridView2.RowsRemoved, DataGridView3.RowsRemoved, DataGridView4.RowsRemoved,
                DataGridView5.RowsRemoved, DataGridView6.RowsRemoved, DataGridView7.RowsRemoved, DataGridView8.RowsRemoved
        AdjustDataGridViewHeight(DirectCast(sender, DataGridView))
    End Sub

    ' استدعاء تحديث الارتفاع عند تحميل النموذج
    Private Sub Form1_Load2(sender As Object, e As EventArgs) Handles MyBase.Load
        ' تحديث ارتفاع جميع DataGridView عند التحميل الأولي
        AdjustDataGridViewHeight(DataGridView1)
        AdjustDataGridViewHeight(DataGridView2)
        AdjustDataGridViewHeight(DataGridView3)
        AdjustDataGridViewHeight(DataGridView4)
        AdjustDataGridViewHeight(DataGridView5)
        AdjustDataGridViewHeight(DataGridView6)
        AdjustDataGridViewHeight(DataGridView7)
        AdjustDataGridViewHeight(DataGridView8)
    End Sub

    Private Sub Label16_Click(sender As Object, e As EventArgs) Handles Label16.Click

    End Sub


    '------------------------------------------------------------------------------------
    ' نهاية الجسم
    '------------------------------------------------------------------------------------

End Class