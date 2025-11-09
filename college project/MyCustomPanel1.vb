Public Class MyCustomPanel
    Inherits Panel

    Private Const WM_PAINT As Integer = &HF

    ' تعيين اللون الافتراضي للإطار (190, 190, 190) وسمك الإطار = 2
    Private _borderColor As Color = Color.FromArgb(190, 190, 190)
    Private _borderWidth As Integer = 2
    Private _borderOffset As Integer = 5 ' مقدار الإزاحة (داخلية)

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

    ' خاصية BorderOffset لتغيير تموضع الإطار
    Public Property BorderOffset() As Integer
        Get
            Return _borderOffset
        End Get
        Set(value As Integer)
            _borderOffset = value
            Me.Invalidate()
        End Set
    End Property

    Protected Overrides Sub WndProc(ByRef m As Message)
        MyBase.WndProc(m)

        ' إذا كانت الرسالة هي طلب الرسم
        If m.Msg = WM_PAINT Then
            Using g As Graphics = Graphics.FromHwnd(Me.Handle)
                ' ضبط أبعاد المستطيل لتضمين الإزاحة
                Dim rect As New Rectangle(_borderOffset, _borderOffset, Me.Width - 1 - (2 * _borderOffset), Me.Height - 1 - (2 * _borderOffset))

                ' ارسم الإطار بخطوط متقطعة بقيم الخصائص المختارة (اللون والسمك والإزاحة)
                Using pen As New Pen(_borderColor, _borderWidth)
                    pen.DashStyle = Drawing2D.DashStyle.Dash ' جعل الإطار متقطعاً
                    g.DrawRectangle(pen, rect)
                End Using
            End Using
        End If
    End Sub
End Class
