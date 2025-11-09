Imports System.Data.OleDb

Public Class promotion_and_bonus

    '------------------------------------------------------------------------------------
    ' بداية شريط العنوان
    '------------------------------------------------------------------------------------
    ' غلق النموذج
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Application.Exit()
    End Sub

    Private Sub Button1_MouseEnter(sender As Object, e As EventArgs) Handles Button1.MouseEnter
        Button1.BackColor = Color.Red
        Button1.ForeColor = Color.White
    End Sub

    Private Sub Button1_Leave(sender As Object, e As EventArgs) Handles Button1.MouseLeave
        Button1.BackColor = Color.Transparent
        Button1.ForeColor = Color.Silver
    End Sub

    Private Sub Button12_MouseEnter(sender As Object, e As EventArgs) Handles Button12.MouseEnter
        Button12.BackColor = Color.Gray
        Button12.ForeColor = Color.White
    End Sub

    Private Sub Button12_Leave(sender As Object, e As EventArgs) Handles Button12.MouseLeave
        Button12.BackColor = Color.Transparent
        Button12.ForeColor = Color.Silver
    End Sub

    Private Sub Button12_Click(sender As Object, e As EventArgs) Handles Button12.Click
        Me.WindowState = FormWindowState.Minimized
    End Sub

    '------------------------------------------------------------------------------------
    ' نهاية شريط العنوان
    '------------------------------------------------------------------------------------

    '------------------------------------------------------------------------------------
    ' بداية الرأس
    '------------------------------------------------------------------------------------

    Private Sub PictureBox6_Click(sender As Object, e As EventArgs) Handles PictureBox6.Click
        employee_information.Show()
        Timer1.Start()
    End Sub

    Private Sub Timer1_Tick(sender As Object, e As EventArgs) Handles Timer1.Tick
        Timer1.Stop()
        Me.Hide()
    End Sub

    Private Sub PictureBox4_Click(sender As Object, e As EventArgs) Handles PictureBox4.Click
        home_page.Show()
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
    ' نهاية الرأس
    '------------------------------------------------------------------------------------

    '------------------------------------------------------------------------------------
    ' بداية الجسم
    '------------------------------------------------------------------------------------

    ' خاصية لاستقبال قيمتي (ID و absenceID) من فورم آخر
    Public Property ReceivedID As Integer
    Public Property ReceivedPromoID As Integer
    Public Property EmployReceivedID As Integer
    Public Property EmployReceivedName As String

    ' قاموس لتخزين النصوص الإرشادية لكل TextBox
    Private placeholderTexts As New Dictionary(Of TextBox, String)

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' إعداد النصوص الإرشادية لكل TextBox
        placeholderTexts(TextBox1) = "ادخل رقم المعرف"
        placeholderTexts(TextBox2) = "ادخل اسم الموظف"
        placeholderTexts(TextBox3) = "ادخل التحصيل الدراسي"
        placeholderTexts(TextBox4) = "ادخل المرحلة"
        placeholderTexts(TextBox5) = "ادخل الدرجة"
        placeholderTexts(TextBox6) = "ادخل عدد كتب الشكر"
        placeholderTexts(TextBox7) = "ادخل عدد كتب العقوبة"

        ' إذا لم يتم استقبال قيمتي ID و AbsenceID، يتم تعيين النصوص الإرشادية
        If ReceivedID = 0 OrElse ReceivedPromoID = 0 Then
            For Each txt As TextBox In placeholderTexts.Keys
                SetPlaceholder(txt)
            Next
            Button1.Select()
        Else
            ' إذا تم استقبال القيمتين، يتم تحميل البيانات
            LoadData(ReceivedID, ReceivedPromoID)
        End If

        If EmployReceivedID <> 0 Then
            TextBox1.Text = EmployReceivedID.ToString()
            TextBox1.ForeColor = Color.Black
            TextBox2.Text = EmployReceivedName
            TextBox2.ForeColor = Color.Black
        End If
    End Sub

    ' دالة لتحميل البيانات من جدول absence بناءً على ID و absenceID
    Private Sub LoadData(ByVal id As Integer, ByVal promotionAndBonusID As Integer)
        ' تعديل سلسلة الاتصال لتناسب بيئة قاعدة بيانات Access الخاصة بك
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim query As String = "SELECT promotionAndBonusID, ID, employee_name, educational_attainment ,bonus_date , bonus_due_date, promotion_due_date, stage, grade, number_of_letters_of_appreciation, number_of_penalty_letters FROM promotion_and_bonus WHERE ID = @IDValue AND promotionAndBonusID = @promotionAndBonusIDValue"

        Using connection As New OleDbConnection(connectionString)
            Using command As New OleDbCommand(query, connection)
                ' تمرير القيمتين كمعاملين للاستعلام
                command.Parameters.AddWithValue("@IDValue", id)
                command.Parameters.AddWithValue("@promotionAndBonusIDValue", promotionAndBonusID)

                Try
                    connection.Open()
                    Button14.Visible = True
                    Dim reader As OleDbDataReader = command.ExecuteReader()
                    If reader.Read() Then
                        ' تعبئة صناديق الإدخال بالقيم المسترجعة
                        TextBox1.Text = reader("ID").ToString()
                        TextBox2.Text = reader("employee_name").ToString()
                        TextBox3.Text = reader("educational_attainment").ToString()
                        TextBox4.Text = reader("stage").ToString()
                        TextBox5.Text = reader("grade").ToString()
                        TextBox6.Text = reader("number_of_letters_of_appreciation").ToString()
                        TextBox7.Text = reader("number_of_penalty_letters").ToString()
                        TextBox8.Text = reader("promotionAndBonusID").ToString()



                        ' التعامل مع التواريخ وتحويلها إلى DateTimePicker
                        Dim bonusDate As String = reader("bonus_date").ToString()
                        Dim bonusDueDate As String = reader("bonus_due_date").ToString()
                        Dim promotionDueDate As String = reader("promotion_due_date").ToString()
                        Dim fromDate As Date
                        Dim toDate As Date
                        Dim promotionDate As Date
                        If Date.TryParse(bonusDate, fromDate) Then
                            DateTimePicker1.Value = fromDate
                        End If
                        If Date.TryParse(bonusDueDate, toDate) Then
                            DateTimePicker2.Value = toDate
                        End If
                        If Date.TryParse(promotionDueDate, promotionDate) Then
                            DateTimePicker3.Value = promotionDate
                        End If
                    Else
                        MessageBox.Show("لم يتم العثور على سجل مطابق للمعرف المدخل.", "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    End If
                    reader.Close()
                Catch ex As Exception
                    MessageBox.Show("حدث خطأ أثناء استرجاع البيانات: " & ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
                End Try
            End Using
        End Using
    End Sub

    ' تطبيق الإجراءات على TextBox1 إلى TextBox3
    Private Sub TextBox_GotFocus(sender As Object, e As EventArgs) _
    Handles TextBox1.GotFocus, TextBox2.GotFocus, TextBox3.GotFocus, TextBox4.GotFocus, TextBox5.GotFocus, TextBox6.GotFocus, TextBox7.GotFocus

        Dim txt As TextBox = CType(sender, TextBox)
        If txt.ForeColor = Color.FromArgb(117, 117, 117) Then
            txt.Text = "" ' إزالة النص الافتراضي فقط
            txt.ForeColor = Color.Black
        End If
    End Sub

    Private Sub TextBox_LostFocus(sender As Object, e As EventArgs) _
    Handles TextBox1.LostFocus, TextBox2.LostFocus, TextBox3.LostFocus, TextBox4.LostFocus, TextBox5.LostFocus, TextBox6.LostFocus, TextBox7.LostFocus

        Dim txt As TextBox = CType(sender, TextBox)
        If String.IsNullOrWhiteSpace(txt.Text.Trim()) Then
            SetPlaceholder(txt)
        End If
    End Sub

    Private Sub TextBox_TextChanged(sender As Object, e As EventArgs) _
    Handles TextBox1.TextChanged, TextBox2.TextChanged, TextBox3.TextChanged, TextBox4.TextChanged, TextBox5.TextChanged, TextBox6.TextChanged, TextBox7.TextChanged

        Dim txt As TextBox = CType(sender, TextBox)
        If txt.ForeColor = Color.FromArgb(117, 117, 117) Then Return ' تجاهل التغيير إذا كان النص الافتراضي
    End Sub

    ' إجراء لإعداد النص الافتراضي لأي TextBox
    Private Sub SetPlaceholder(txt As TextBox)
        If placeholderTexts.ContainsKey(txt) Then
            txt.Text = placeholderTexts(txt) ' تعيين النص الافتراضي مباشرة
            txt.ForeColor = Color.FromArgb(117, 117, 117)
        End If
    End Sub

    ' الرسم على Panel
    Private Sub Panel_Paint(sender As Object, e As PaintEventArgs) _
    Handles Panel1.Paint, Panel2.Paint, Panel3.Paint, Panel4.Paint, Panel5.Paint,
            Panel6.Paint, Panel8.Paint, Panel9.Paint, Panel10.Paint, Panel14.Paint
        ' معالجة حدث Paint لأي Panel
        Dim panel As Panel = CType(sender, Panel)
        Using pen As New Pen(Color.FromArgb(190, 190, 190), 1)
            e.Graphics.DrawRectangle(pen, 0, 0, panel.ClientRectangle.Width - 1, panel.ClientRectangle.Height - 1)
        End Using
    End Sub

    '------------------------------------------------------------------------------------
    ' نهاية الجسم
    '------------------------------------------------------------------------------------

    '---------------------------------------------------------------------------------
    ' بداية القدم
    '---------------------------------------------------------------------------------

    ' زر الاضافة
    Private Sub button2_click(sender As Object, e As EventArgs) Handles Button2.Click
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"

        If String.IsNullOrEmpty(TextBox1.Text) OrElse TextBox1.ForeColor = Color.FromArgb(117, 117, 117) Then
            MessageBox.Show("رقم المعرف فارغ. يرجى إدخال رقم معرف صالح.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        Dim checkquiry As String = "select count(*) from employee_information where ID = @ID"
        Using connection As New OleDbConnection(connectionString)
            Using checkCommand As New OleDbCommand(checkquiry, connection)
                checkCommand.Parameters.AddWithValue("@ID", TextBox1.Text.Trim())

                Try
                    connection.Open()
                    Dim count As Integer = Convert.ToInt32(checkCommand.ExecuteScalar())

                    If count = 0 Then
                        MessageBox.Show("رقم المعرف هذا لا ينتمي لاي موظف في قاعدة البيانات", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
                        Exit Sub
                    End If
                Catch ex As Exception
                    MessageBox.Show("حدث خطأ اثناء ادخال رقم المعرف" & ex.Message)
                End Try

            End Using
        End Using

        Dim quiry As String = "INSERT INTO promotion_and_bonus (ID, employee_name, educational_attainment, bonus_date, bonus_due_date, promotion_due_date, stage, grade, number_of_letters_of_appreciation, number_of_penalty_letters)" &
            "VALUES (@Value1, @Value2, @Value3, @Date1, @Date2, @Date3, @Value4, @Value5, @Value6, @Value7)"

        Using connection As New OleDbConnection(connectionString)
            Using Command As New OleDbCommand(quiry, connection)
                Command.Parameters.AddWithValue("@Value1", GetValidatedText(TextBox1))
                Command.Parameters.AddWithValue("@Value2", GetValidatedText(TextBox2))
                Command.Parameters.AddWithValue("@Value3", GetValidatedText(TextBox3))

                Dim formattedDate As String = DateTimePicker1.Value.ToString("yyyy-MM-dd")
                Dim formattedDate2 As String = DateTimePicker2.Value.ToString("yyyy-MM-dd")
                Dim formattedDate3 As String = DateTimePicker3.Value.ToString("yyyy-MM-dd")
                Command.Parameters.AddWithValue("@Date1", formattedDate)
                Command.Parameters.AddWithValue("@Date2", formattedDate2)
                Command.Parameters.AddWithValue("@Date3", formattedDate3)

                Command.Parameters.AddWithValue("@Value4", GetValidatedText(TextBox4))
                Command.Parameters.AddWithValue("@Value5", GetValidatedText(TextBox5))
                Command.Parameters.AddWithValue("@Value6", GetValidatedText(TextBox6))
                Command.Parameters.AddWithValue("@Value7", GetValidatedText(TextBox7))

                Try
                    connection.Open()
                    Command.ExecuteNonQuery()
                    MessageBox.Show("تمت الإضافة بنجاح!")
                Catch ex As Exception
                    MessageBox.Show("حدث خطأ: " & ex.Message)
                End Try
            End Using
        End Using
    End Sub

    ' زر التعديل
    Private Sub edit_button_click(sender As Object, e As MouseEventArgs) Handles Button14.Click
        ' سلسلة الاتصال بقاعدة البيانات
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"

        ' استعلام SQL لتحديث البيانات
        Dim query As String = "UPDATE promotion_and_bonus SET " &
                              "employee_name = @Value3, educational_attainment = @Value4, bonus_date = @Date1, bonus_due_date = @Date2, " &
                              "promotion_due_date = @Date3, stage = @Value5, grade = @Value6, number_of_letters_of_appreciation = @Value7, number_of_penalty_letters = @Value8 " &
                              "WHERE ID = @Value1 AND promotionAndBonusID = @Value2"

        Using connection As New OleDbConnection(connectionString)
            Using command As New OleDbCommand(query, connection)
                ' إضافة القيم للتحديث
                command.Parameters.AddWithValue("@Value3", GetValidatedText(TextBox2))
                command.Parameters.AddWithValue("@Value4", GetValidatedText(TextBox3))

                ' إضافة القيم من DateTimePicker
                Dim formattedDate As String = DateTimePicker1.Value.ToString("yyyy-MM-dd")
                Dim formattedDate2 As String = DateTimePicker2.Value.ToString("yyyy-MM-dd")
                Dim formattedDate3 As String = DateTimePicker3.Value.ToString("yyyy-MM-dd")
                command.Parameters.AddWithValue("@Date1", formattedDate)
                command.Parameters.AddWithValue("@Date2", formattedDate2)
                command.Parameters.AddWithValue("@Date3", formattedDate3)

                command.Parameters.AddWithValue("@Value5", GetValidatedText(TextBox4))
                command.Parameters.AddWithValue("@Value6", GetValidatedText(TextBox5))
                command.Parameters.AddWithValue("@Value7", GetValidatedText(TextBox6))
                command.Parameters.AddWithValue("@Value8", GetValidatedText(TextBox7))

                ' تحديد السجل بناءً على ID
                command.Parameters.AddWithValue("@Value1", GetValidatedText(TextBox1))
                command.Parameters.AddWithValue("@Value2", GetValidatedText(TextBox8))


                Try
                    ' فتح الاتصال وتنفيذ الاستعلام
                    connection.Open()
                    Dim rowsAffected As Integer = command.ExecuteNonQuery()

                    If rowsAffected > 0 Then
                        Button14.Visible = False
                        MessageBox.Show("تم تعديل البيانات بنجاح!")
                    Else
                        MessageBox.Show("لم يتم العثور على السجل لتعديله!")
                    End If
                Catch ex As Exception
                    MessageBox.Show("حدث خطأ: " & ex.Message)
                End Try
            End Using
        End Using
    End Sub

    ' تفريغ الحقول
    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        TextBox1.Clear()
        TextBox2.Clear()
        TextBox3.Clear()
        TextBox4.Clear()
        TextBox5.Clear()
        TextBox6.Clear()
        TextBox7.Clear()
        TextBox1.Focus()
        TextBox2.Focus()
        TextBox3.Focus()
        TextBox4.Focus()
        TextBox5.Focus()
        TextBox6.Focus()
        TextBox7.Focus()
        Button1.Focus()
    End Sub

    ' دالة للحصول على النص المدخل بعد التحقق من أنه ليس نصًا إرشاديًا
    Private Function GetValidatedText(txt As TextBox) As String
        If txt.ForeColor = Color.FromArgb(117, 117, 117) OrElse String.IsNullOrWhiteSpace(txt.Text) Then
            Return ""
        Else
            Return txt.Text.Trim()
        End If
    End Function

    '---------------------------------------------------------------------------------
    ' نهاية القدم
    '---------------------------------------------------------------------------------
End Class