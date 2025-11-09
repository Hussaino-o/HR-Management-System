Public Class login
    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles Button2.Click
        Application.Exit()
    End Sub

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Dim user As String = TextBox1.Text.Trim()
        Dim pass As String = TextBox2.Text.Trim()

        If user = "admin" AndAlso pass = "admin" Then
            ' بيانات صحيحة: افتح الفورم الرئيسي
            Dim f As New home_page()
            f.Show()
            f.WindowState = WindowState.Maximized
            Me.Hide()   ' أو Me.Close() إذا لم تحتَج لإعادة إظهاره لاحقًا
        Else
            MessageBox.Show("اسم المستخدم أو كلمة المرور غير صحيحة", "تنبيه", MessageBoxButtons.OK, MessageBoxIcon.Error)
            TextBox2.Clear()
            TextBox2.Focus()
        End If
    End Sub
End Class