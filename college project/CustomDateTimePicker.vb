Public Class MyCustomDateTimePicker
    Inherits DateTimePicker

    Private Const WM_PAINT As Integer = &HF

    ' تعيين اللون الافتراضي (190, 190, 190) وسمك الإطار = 1
    Private _borderColor As Color = Color.White
    Private _borderWidth As Integer = 1

    ' خاصية BorderColor لتغيير اللون
    Public Property BorderColor() As Color
        Get
            Return _borderColor
        End Get
        Set(value As Color)
            _borderColor = value
            Me.Invalidate() ' إعادة الرسم
        End Set
    End Property

    ' خاصية BorderWidth لتغيير السمك
    Public Property BorderWidth() As Integer
        Get
            Return _borderWidth
        End Get
        Set(value As Integer)
            _borderWidth = value
            Me.Invalidate()
        End Set
    End Property

    Protected Overrides Sub WndProc(ByRef m As Message)
        MyBase.WndProc(m)

        ' إذا كانت الرسالة هي طلب الرسم
        If m.Msg = WM_PAINT Then
            Using g As Graphics = Graphics.FromHwnd(Me.Handle)
                Dim rect As New Rectangle(0, 0, Me.Width - 1, Me.Height - 1)

                ' ارسم الإطار بقيم الخصائص المختارة (اللون والسمك)
                Using pen As New Pen(_borderColor, _borderWidth)
                    g.DrawRectangle(pen, rect)
                End Using
            End Using
        End If
    End Sub

End Class
