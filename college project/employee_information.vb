Imports System.Drawing.Drawing2D ' مهم لاستعمال GraphicsPath و DashStyle
Imports System.Data.OleDb
Imports System.IO


Public Class employee_information

    '------------------------------------------------------------------------------------
    ' بداية شريط العنوان
    '------------------------------------------------------------------------------------

    ' غلق النموذج
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Application.Exit()
    End Sub

    ' تأثيرات الزر (Button1)
    Private Sub Button1_MouseEnter(sender As Object, e As EventArgs) Handles Button1.MouseEnter
        Button1.BackColor = Color.Red
        Button1.ForeColor = Color.White
    End Sub

    Private Sub Button1_Leave(sender As Object, e As EventArgs) Handles Button1.MouseLeave
        Button1.BackColor = Color.Transparent
        Button1.ForeColor = Color.Silver
    End Sub

    ' تصغير النافذة
    Private Sub Button12_Click(sender As Object, e As EventArgs) Handles Button12.Click
        Me.WindowState = FormWindowState.Minimized
    End Sub

    Private Sub Button12_MouseEnter(sender As Object, e As EventArgs) Handles Button12.MouseEnter
        Button12.BackColor = Color.Gray
        Button12.ForeColor = Color.White
    End Sub

    Private Sub Button12_Leave(sender As Object, e As EventArgs) Handles Button12.MouseLeave
        Button12.BackColor = Color.Transparent
        Button12.ForeColor = Color.Silver
    End Sub

    '------------------------------------------------------------------------------------
    ' نهاية شريط العنوان
    '------------------------------------------------------------------------------------

    '------------------------------------------------------------------------------------
    ' بداية الرأس
    '------------------------------------------------------------------------------------

    Private Sub PictureBox6_Click(sender As Object, e As EventArgs) Handles PictureBox6.Click
        home_page.Show()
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
        Dim fontSize As SizeF = e.Graphics.MeasureString(Label16.Text, Label16.Font)
        Dim underFont As Single = (Label16.Height / 2) + 25
        Dim startFont As Single = (Label16.Width / 2) - ((fontSize.Width / 2) / 4)
        Dim endtFont As Single = (Label16.Width / 2) + ((fontSize.Width / 2) / 4)
        Using pen As New Pen(Color.FromArgb(37, 99, 235), 3)
            e.Graphics.DrawLine(pen, startFont, underFont, endtFont, underFont)
        End Using
    End Sub

    '------------------------------------------------------------------------------------
    ' نهاية الرأس
    '------------------------------------------------------------------------------------

    '------------------------------------------------------------------------------------
    ' بداية الجسم
    '------------------------------------------------------------------------------------

    ' خاصية لاستقبال قيمة (مثلاً رقم معرف) من فورم آخر
    Public Property ReceivedText As String

    ' قاموس لتخزين النصوص الإرشادية لكل TextBox
    Private placeholderTexts As New Dictionary(Of TextBox, String)

    ' حدث تحميل الفورم
    Private Sub DataEntryForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' إعداد النصوص الإرشادية لكل TextBox
        placeholderTexts(TextBox1) = "ادخل رقم المعرف"
        placeholderTexts(TextBox2) = "ادخل اسم الموظف"
        placeholderTexts(TextBox3) = "ادخل العنوان"
        placeholderTexts(TextBox4) = "ادخل التخصص"
        placeholderTexts(TextBox5) = "ادخل رقم الهاتف"
        placeholderTexts(TextBox6) = "ادخل الوحدة"
        placeholderTexts(TextBox7) = "ادخل الشعبة"
        placeholderTexts(TextBox8) = "ادخل الامر الاداري"
        placeholderTexts(TextBox9) = "ادخل رقم هوية الاحوال"
        placeholderTexts(TextBox10) = "ادخل رقم هوية الدائرة"

        ' في حالة عدم استقبال قيمة من ReceivedText نعين النصوص الإرشادية
        If String.IsNullOrEmpty(ReceivedText) Then
            For Each txt As TextBox In placeholderTexts.Keys
                SetPlaceholder(txt)
            Next
            Button1.Select()
        Else
            ' إذا كانت الخاصية ReceivedText تحتوي على قيمة نقوم بتحميل البيانات
            Dim id As Integer
            If Integer.TryParse(ReceivedText, id) Then
                LoadData(id)
            Else
                MessageBox.Show("القيمة المستلمة ليست رقم معرف صالح.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End If
        End If
    End Sub

    ' دالة لتحميل البيانات من جدول employee_information بناءً على المعرف
    Private Sub LoadData(ByVal id As Integer)
        ' تعديل سلسلة الاتصال لتناسب بيئة قاعدة بيانات Access الخاصة بك
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim query As String = "SELECT ID, employee_name, address, specialty, phone_number, unit, division, administrative_order, civil_status_id_number, department_id_number, gender, educational_attainment, marital_status, birth, date_of_appointment, photo FROM employee_information WHERE ID = ?"

        Using connection As New OleDbConnection(connectionString)
            Using command As New OleDbCommand(query, connection)
                ' استخدام معامل الاستعلام بشكل ترتيبي (باستخدام علامة الاستفهام)
                command.Parameters.AddWithValue("?", id)
                Try
                    connection.Open()
                    Button14.Visible = True
                    Dim reader As OleDbDataReader = command.ExecuteReader()
                    If reader.Read() Then
                        ' تعبئة صناديق الإدخال بالقيم المسترجعة
                        TextBox1.Text = reader("ID").ToString()
                        TextBox2.Text = reader("employee_name").ToString()
                        TextBox3.Text = reader("address").ToString()
                        TextBox4.Text = reader("specialty").ToString()
                        TextBox5.Text = reader("phone_number").ToString()
                        TextBox6.Text = reader("unit").ToString()
                        TextBox7.Text = reader("division").ToString()
                        TextBox8.Text = reader("administrative_order").ToString()
                        TextBox9.Text = reader("civil_status_id_number").ToString()
                        TextBox10.Text = reader("department_id_number").ToString()
                        ComboBox1.Text = reader("gender").ToString()
                        ComboBox2.Text = reader("educational_attainment").ToString()
                        ComboBox3.Text = reader("marital_status").ToString()

                        ' التعامل مع التواريخ (المخزنة كنص في قاعدة البيانات) وتحويلها إلى قيمة Date لــ DateTimePicker
                        Dim birthText As String = reader("birth").ToString()
                        Dim appointmentText As String = reader("date_of_appointment").ToString()
                        Dim birthDate As Date
                        Dim appointmentDate As Date
                        If Date.TryParse(birthText, birthDate) Then
                            DateTimePicker1.Value = birthDate
                        End If
                        If Date.TryParse(appointmentText, appointmentDate) Then
                            DateTimePicker2.Value = appointmentDate
                        End If

                        ' جلب الصورة من الحقل photo إذا لم يكن NULL
                        If Not IsDBNull(reader("photo")) Then
                            ' قراءة البيانات الثنائية (بايتات الصورة)
                            Dim photoBytes As Byte() = DirectCast(reader("photo"), Byte())

                            ' إذا كان لدينا بيانات فعلية
                            If photoBytes IsNot Nothing AndAlso photoBytes.Length > 0 Then
                                ' استخدام MemoryStream لتحويلها إلى كائن Image
                                Using ms As New MemoryStream(photoBytes)
                                    PictureBox1.Image = Image.FromStream(ms)
                                End Using
                            Else
                                ' لا توجد بيانات في الحقل
                                PictureBox1.Image = Nothing
                            End If

                            PictureBox3.Visible = False
                            Label15.Visible = False

                        Else
                            ' إذا كانت القيمة فارغة في قاعدة البيانات
                            PictureBox1.Image = Nothing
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

    ' زر التعديل
    Private Sub edit_button_click(sender As Object, e As MouseEventArgs) Handles Button14.Click
        ' سلسلة الاتصال بقاعدة البيانات
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"

        ' استعلام SQL لتحديث البيانات بما في ذلك الصورة
        Dim query As String = "UPDATE employee_information SET " &
                          "employee_name = @Value2, address = @Value3, specialty = @Value4, phone_number = @Value5, " &
                          "unit = @Value6, division = @Value7, administrative_order = @Value8, civil_status_id_number = @Value9, " &
                          "department_id_number = @Value10, gender = @Combo1, educational_attainment = @Combo2, " &
                          "marital_status = @Combo3, birth = @Date1, date_of_appointment = @Date2, photo = @Photo " &
                          "WHERE ID = @Value1"

        Using connection As New OleDbConnection(connectionString)
            Using command As New OleDbCommand(query, connection)
                ' إضافة القيم للتحديث
                command.Parameters.AddWithValue("@Value2", GetValidatedText(TextBox2))
                command.Parameters.AddWithValue("@Value3", GetValidatedText(TextBox3))
                command.Parameters.AddWithValue("@Value4", GetValidatedText(TextBox4))
                command.Parameters.AddWithValue("@Value5", GetValidatedText(TextBox5))
                command.Parameters.AddWithValue("@Value6", GetValidatedText(TextBox6))
                command.Parameters.AddWithValue("@Value7", GetValidatedText(TextBox7))
                command.Parameters.AddWithValue("@Value8", GetValidatedText(TextBox8))
                command.Parameters.AddWithValue("@Value9", GetValidatedText(TextBox9))
                command.Parameters.AddWithValue("@Value10", GetValidatedText(TextBox10))

                ' إضافة القيم من ComboBox
                command.Parameters.AddWithValue("@Combo1", If(ComboBox1.SelectedItem IsNot Nothing, ComboBox1.SelectedItem.ToString(), ""))
                command.Parameters.AddWithValue("@Combo2", If(ComboBox2.SelectedItem IsNot Nothing, ComboBox2.SelectedItem.ToString(), ""))
                command.Parameters.AddWithValue("@Combo3", If(ComboBox3.SelectedItem IsNot Nothing, ComboBox3.SelectedItem.ToString(), ""))

                ' إضافة القيم من DateTimePicker
                Dim formattedDate As String = DateTimePicker1.Value.ToString("yyyy-MM-dd")
                Dim formattedDate2 As String = DateTimePicker2.Value.ToString("yyyy-MM-dd")
                command.Parameters.AddWithValue("@Date1", formattedDate)
                command.Parameters.AddWithValue("@Date2", formattedDate2)

                ' تحويل الصورة إلى مصفوفة بايت
                Dim imageData As Byte()
                Using ms As New IO.MemoryStream()
                    If PictureBox1.Image IsNot Nothing Then
                        Using bmp As New Bitmap(PictureBox1.Image)
                            bmp.Save(ms, Imaging.ImageFormat.Png)
                        End Using
                    Else
                        Dim defaultImage As New Bitmap(100, 100)
                        defaultImage.Save(ms, Imaging.ImageFormat.Png)
                    End If
                    imageData = ms.ToArray()
                End Using


                ' إضافة الصورة إلى قاعدة البيانات
                command.Parameters.AddWithValue("@Photo", imageData)

                ' تحديد السجل بناءً على ID
                command.Parameters.AddWithValue("@Value1", GetValidatedText(TextBox1))

                Try
                    ' فتح الاتصال وتنفيذ الاستعلام
                    connection.Open()
                    Dim rowsAffected As Integer = command.ExecuteNonQuery()

                    If rowsAffected > 0 Then
                        Button14.Visible = False
                        MessageBox.Show("تم تعديل البيانات والصورة بنجاح!")
                    Else
                        MessageBox.Show("لم يتم العثور على السجل لتعديله!")
                    End If
                Catch ex As Exception
                    MessageBox.Show("حدث خطأ: " & ex.Message)
                End Try
            End Using
        End Using
    End Sub




    ' عندما يحصل TextBox على التركيز (لإزالة النص الإرشادي)
    Private Sub TextBox_GotFocus(sender As Object, e As EventArgs) _
        Handles TextBox1.GotFocus, TextBox2.GotFocus, TextBox3.GotFocus, TextBox4.GotFocus, TextBox5.GotFocus,
                TextBox6.GotFocus, TextBox7.GotFocus, TextBox8.GotFocus, TextBox9.GotFocus, TextBox10.GotFocus

        Dim txt As TextBox = CType(sender, TextBox)
        If txt.ForeColor = Color.FromArgb(117, 117, 117) Then
            txt.Text = "" ' إزالة النص الافتراضي
            txt.ForeColor = Color.Black
        End If
    End Sub

    ' عندما يفقد TextBox التركيز (وإذا كان فارغاً يتم إعادة تعيين النص الإرشادي)
    Private Sub TextBox_LostFocus(sender As Object, e As EventArgs) _
        Handles TextBox1.LostFocus, TextBox2.LostFocus, TextBox3.LostFocus, TextBox4.LostFocus, TextBox5.LostFocus,
                TextBox6.LostFocus, TextBox7.LostFocus, TextBox8.LostFocus, TextBox9.LostFocus, TextBox10.LostFocus

        Dim txt As TextBox = CType(sender, TextBox)
        If String.IsNullOrWhiteSpace(txt.Text.Trim()) Then
            SetPlaceholder(txt)
        End If
    End Sub

    ' إجراء لتعيين النص الإرشادي لأي TextBox
    Private Sub SetPlaceholder(txt As TextBox)
        If placeholderTexts.ContainsKey(txt) Then
            txt.Text = placeholderTexts(txt)
            txt.ForeColor = Color.FromArgb(117, 117, 117)
        End If
    End Sub

    ' الرسم على Panel
    Private Sub Panel_Paint(sender As Object, e As PaintEventArgs) _
        Handles Panel1.Paint, Panel2.Paint, Panel3.Paint, Panel4.Paint, Panel5.Paint,
                Panel6.Paint, Panel7.Paint, Panel8.Paint, Panel9.Paint, Panel10.Paint,
                Panel11.Paint, Panel12.Paint, Panel13.Paint, Panel14.Paint, Panel15.Paint

        Dim panel As Panel = CType(sender, Panel)
        Using pen As New Pen(Color.FromArgb(190, 190, 190), 1)
            e.Graphics.DrawRectangle(pen, 0, 0, panel.ClientRectangle.Width - 1, panel.ClientRectangle.Height - 1)
        End Using
    End Sub

    ' فتح القائمة المنسدلة عند النقر
    Private Sub ComboBox_MouseClick(sender As Object, e As MouseEventArgs) _
        Handles ComboBox1.MouseClick, ComboBox2.MouseClick, ComboBox3.MouseClick

        Dim comboBox As ComboBox = CType(sender, ComboBox)
        comboBox.DroppedDown = True
    End Sub

    ' تحميل صورة
    Private Sub PictureBox1_Click(sender As Object, e As EventArgs) Handles PictureBox1.Click, Label15.Click, PictureBox3.Click
        Dim openFileDialog As New OpenFileDialog() With {
            .Filter = "Image Files|*.jpg;*.jpeg;*.png;*.bmp;*.gif"
        }
        If openFileDialog.ShowDialog() = DialogResult.OK Then
            PictureBox1.Image = Image.FromFile(openFileDialog.FileName)
            Label15.Visible = False
            PictureBox3.Visible = False
        End If
    End Sub

    '------------------------------------------------------------------------------------
    ' نهاية الجسم
    '------------------------------------------------------------------------------------
    '------------------------------------------------------------------------------------
    ' بداية قدم
    '------------------------------------------------------------------------------------

    ' زر الإضافة
    Private Sub Button2_MouseClick(sender As Object, e As MouseEventArgs) Handles Button2.MouseClick
        ' سلسلة الاتصال بقاعدة البيانات
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"

        ' التحقق من أن رقم المعرف غير فارغ
        If String.IsNullOrWhiteSpace(TextBox1.Text) OrElse TextBox1.ForeColor = Color.FromArgb(117, 117, 117) Then
            MessageBox.Show("رقم المعرف فارغ. يرجى إدخال رقم معرف صالح.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        ' التحقق من أن رقم المعرف غير مكرر
        Dim checkQuery As String = "SELECT COUNT(*) FROM employee_information WHERE ID = @ID"
        Using connection As New OleDbConnection(connectionString)
            Using checkCommand As New OleDbCommand(checkQuery, connection)
                checkCommand.Parameters.AddWithValue("@ID", TextBox1.Text.Trim())

                Try
                    connection.Open()
                    Dim count As Integer = Convert.ToInt32(checkCommand.ExecuteScalar())

                    If count > 0 Then
                        MessageBox.Show("رقم المعرف موجود بالفعل. لا يمكن إدخال نفس الرقم مرة أخرى.", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
                        Exit Sub
                    End If
                Catch ex As Exception
                    MessageBox.Show("حدث خطأ أثناء التحقق من رقم المعرف: " & ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
                    Exit Sub
                End Try
            End Using
        End Using



        ' تحويل الصورة إلى مصفوفة بايت
        Dim imageData As Byte()
        Using ms As New IO.MemoryStream()
            ' التحقق مما إذا كان هناك صورة في PictureBox1
            If PictureBox1.Image Is Nothing Then
                Dim defaultImage As New Bitmap(100, 100)
                ' حفظ الصورة الافتراضية داخل MemoryStream وتحويلها إلى مصفوفة بايت
                defaultImage.Save(ms, Imaging.ImageFormat.Png)
            Else
                ' حفظ الصورة الفعلية داخل MemoryStream
                PictureBox1.Image.Save(ms, PictureBox1.Image.RawFormat)
            End If

            ' تحويل الصورة (ججججسواء كانت من PictureBox1 أو صورة بيضاء) إلى مصفوفة بايت
            imageData = ms.ToArray()
        End Using


        ' استعلام SQL لإضافة البيانات
        Dim query As String = "INSERT INTO employee_information (ID, employee_name, address, specialty, phone_number, unit, division, administrative_order, civil_status_id_number, department_id_number, gender, educational_attainment, marital_status, birth, date_of_appointment, photo) " &
                          "VALUES (@Value1, @Value2, @Value3, @Value4, @Value5, @Value6, @Value7, @Value8, @Value9, @Value10, @Combo1, @Combo2, @Combo3, @Date1, @Date2, @Photo)"

        Using connection As New OleDbConnection(connectionString)
            Using command As New OleDbCommand(query, connection)
                ' التحقق من النصوص عند إضافة القيم
                command.Parameters.AddWithValue("@Value1", GetValidatedText(TextBox1))
                command.Parameters.AddWithValue("@Value2", GetValidatedText(TextBox2))
                command.Parameters.AddWithValue("@Value3", GetValidatedText(TextBox3))
                command.Parameters.AddWithValue("@Value4", GetValidatedText(TextBox4))
                command.Parameters.AddWithValue("@Value5", GetValidatedText(TextBox5))
                command.Parameters.AddWithValue("@Value6", GetValidatedText(TextBox6))
                command.Parameters.AddWithValue("@Value7", GetValidatedText(TextBox7))
                command.Parameters.AddWithValue("@Value8", GetValidatedText(TextBox8))
                command.Parameters.AddWithValue("@Value9", GetValidatedText(TextBox9))
                command.Parameters.AddWithValue("@Value10", GetValidatedText(TextBox10))

                ' إضافة القيم للمعاملات من ComboBox
                command.Parameters.AddWithValue("@Combo1", If(ComboBox1.SelectedItem IsNot Nothing, ComboBox1.SelectedItem.ToString(), ""))
                command.Parameters.AddWithValue("@Combo2", If(ComboBox2.SelectedItem IsNot Nothing, ComboBox2.SelectedItem.ToString(), ""))
                command.Parameters.AddWithValue("@Combo3", If(ComboBox3.SelectedItem IsNot Nothing, ComboBox3.SelectedItem.ToString(), ""))

                ' إضافة القيم للمعاملات من DateTimePicker
                Dim formattedDate As String = DateTimePicker1.Value.ToString("yyyy-MM-dd")
                Dim formattedDate2 As String = DateTimePicker2.Value.ToString("yyyy-MM-dd")
                command.Parameters.AddWithValue("@Date1", formattedDate)
                command.Parameters.AddWithValue("@Date2", formattedDate2)

                ' إضافة الصورة
                command.Parameters.AddWithValue("@Photo", imageData)

                Try
                    ' فتح الاتصال وتنفيذ الاستعلام
                    connection.Open()
                    command.ExecuteNonQuery()
                    MessageBox.Show("تمت الإضافة بنجاح!")
                Catch ex As Exception
                    MessageBox.Show("حدث خطأ: " & ex.Message)
                End Try
            End Using
        End Using
    End Sub

    'تفريغ الحقول
    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles Button3.Click
        TextBox1.Clear()
        TextBox2.Clear()
        TextBox3.Clear()
        TextBox4.Clear()
        TextBox5.Clear()
        TextBox6.Clear()
        TextBox7.Clear()
        TextBox8.Clear()
        TextBox9.Clear()
        TextBox10.Clear()
        TextBox1.Focus()
        TextBox2.Focus()
        TextBox3.Focus()
        TextBox4.Focus()
        TextBox5.Focus()
        TextBox6.Focus()
        TextBox7.Focus()
        TextBox8.Focus()
        TextBox9.Focus()
        TextBox10.Focus()
        Button1.Focus()
    End Sub

    ' دالة للحصول على النص المدخل بعد التحقق من أنه ليس نصًا إرشاديًا
    Private Function GetValidatedText(txt As TextBox) As String
        If txt.ForeColor = Color.FromArgb(117, 117, 117) OrElse String.IsNullOrWhiteSpace(txt.Text) Then
            Return "" ' إرجاع نص فارغ إذا كان النص الافتراضي أو الحقل فارغًا
        Else
            Return txt.Text.Trim()
        End If
    End Function

    ' دالة للتحقق من وجود الموظف في قاعدة البيانات وإرجاع الاسم أيضًا
    Private Function GetEmployeeDetails(employeeID As String, ByRef employeeName As String) As Boolean
        Dim connectionString As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=test2.accdb;"
        Dim query As String = "SELECT employee_name FROM employee_information WHERE ID = @ID"

        Using connection As New OleDbConnection(connectionString)
            Using command As New OleDbCommand(query, connection)
                command.Parameters.AddWithValue("@ID", employeeID)

                Try
                    connection.Open()
                    Dim reader As OleDbDataReader = command.ExecuteReader()

                    If reader.Read() Then
                        employeeName = reader("employee_name").ToString()
                        reader.Close()
                        Return True ' إرجاع True إذا كان الموظف موجودًا وتم جلب اسمه
                    Else
                        reader.Close()
                        Return False
                    End If

                Catch ex As Exception
                    MessageBox.Show("حدث خطأ أثناء التحقق من بيانات الموظف: " & ex.Message, "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
                    Return False
                End Try
            End Using
        End Using
    End Function

    ' دالة موحدة لفتح النماذج بعد التحقق وتمرير رقم واسم الموظف
    Private Sub OpenFormIfEmployeeExists(form As Form)
        Dim employeeID As String = TextBox1.Text.Trim()
        Dim employeeName As String = ""

        ' التحقق من أن المستخدم أدخل رقم معرف
        If String.IsNullOrEmpty(employeeID) OrElse employeeID = "ادخل رقم المعرف" Then
            MessageBox.Show("يرجى إدخال رقم المعرف أولًا!", "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' التحقق مما إذا كان الرقم موجودًا في قاعدة البيانات والحصول على الاسم
        If GetEmployeeDetails(employeeID, employeeName) Then
            ' تعيين رقم المعرف والاسم إلى الخصائص في الفورم إذا كان يدعم ذلك
            If TypeOf form Is holidays Then
                DirectCast(form, holidays).EmployReceivedID = Convert.ToInt32(employeeID)
                DirectCast(form, holidays).EmployReceivedName = employeeName
            ElseIf TypeOf form Is letter_of_thanks Then
                DirectCast(form, letter_of_thanks).EmployReceivedID = Convert.ToInt32(employeeID)
                DirectCast(form, letter_of_thanks).EmployReceivedName = employeeName
            ElseIf TypeOf form Is courses Then
                DirectCast(form, courses).EmployReceivedID = Convert.ToInt32(employeeID)
                DirectCast(form, courses).EmployReceivedName = employeeName
            ElseIf TypeOf form Is penalties Then
                DirectCast(form, penalties).EmployReceivedID = Convert.ToInt32(employeeID)
                DirectCast(form, penalties).EmployReceivedName = employeeName
            ElseIf TypeOf form Is absence Then
                DirectCast(form, absence).EmployReceivedID = Convert.ToInt32(employeeID)
                DirectCast(form, absence).EmployReceivedName = employeeName
            ElseIf TypeOf form Is years_of_service Then
                DirectCast(form, years_of_service).EmployReceivedID = Convert.ToInt32(employeeID)
                DirectCast(form, years_of_service).EmployReceivedName = employeeName
            ElseIf TypeOf form Is evaluation Then
                DirectCast(form, evaluation).EmployReceivedID = Convert.ToInt32(employeeID)
                DirectCast(form, evaluation).EmployReceivedName = employeeName
            ElseIf TypeOf form Is promotion_and_bonus Then
                DirectCast(form, promotion_and_bonus).EmployReceivedID = Convert.ToInt32(employeeID)
                DirectCast(form, promotion_and_bonus).EmployReceivedName = employeeName
            End If

            ' فتح النموذج بعد تعيين المعرف والاسم
            form.Show()
            form.WindowState = FormWindowState.Maximized
            Timer1.Start()
        Else
            MessageBox.Show("رقم المعرف غير موجود في قاعدة البيانات!", "خطأ", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End If
    End Sub

    ' تعديل أزرار فتح النماذج لاستخدام التحقق وتمرير المعرف والاسم أولًا
    Private Sub Button5_Click(sender As Object, e As EventArgs) Handles Button5.Click
        OpenFormIfEmployeeExists(New holidays())
    End Sub

    Private Sub Button9_Click(sender As Object, e As EventArgs) Handles Button9.Click
        OpenFormIfEmployeeExists(New letter_of_thanks())
    End Sub

    Private Sub Button11_Click(sender As Object, e As EventArgs) Handles Button11.Click
        OpenFormIfEmployeeExists(New courses())
    End Sub

    Private Sub Button10_Click(sender As Object, e As EventArgs) Handles Button10.Click
        OpenFormIfEmployeeExists(New penalties())
    End Sub

    Private Sub Button8_Click(sender As Object, e As EventArgs) Handles Button8.Click
        OpenFormIfEmployeeExists(New absence())
    End Sub

    Private Sub Button7_Click(sender As Object, e As EventArgs) Handles Button7.Click
        OpenFormIfEmployeeExists(New years_of_service())
    End Sub

    Private Sub Button6_Click(sender As Object, e As EventArgs) Handles Button6.Click
        OpenFormIfEmployeeExists(New evaluation())
    End Sub

    Private Sub Button4_Click(sender As Object, e As EventArgs) Handles Button4.Click
        OpenFormIfEmployeeExists(New promotion_and_bonus())
    End Sub


    '------------------------------------------------------------------------------------
    ' نهاية قدم
    '------------------------------------------------------------------------------------

End Class
