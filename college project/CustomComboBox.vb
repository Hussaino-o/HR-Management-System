Imports System.Drawing.Drawing2D
Imports System.Windows.Forms

Public Class CustomComboBox
    Inherits UserControl

#Region " الحقول والخصائص "

    Private _borderColor As Color = Color.Black
    Private _borderRadius As Integer = 10
    Private _borderThickness As Integer = 2
    Private _placeholderText As String = "اختر قيمة..."
    Private _placeholderColor As Color = Color.Gray
    Private _isPlaceholderVisible As Boolean = True

    ' عنصر ComboBox الداخلي
    Private ReadOnly _comboBox As New ComboBox()

    ' خاصية لون الإطار
    Public Property BorderColor As Color
        Get
            Return _borderColor
        End Get
        Set(value As Color)
            _borderColor = value
            Me.Invalidate()
        End Set
    End Property

    ' خاصية نصف قطر الإطار
    Public Property BorderRadius As Integer
        Get
            Return _borderRadius
        End Get
        Set(value As Integer)
            If value >= 0 Then
                _borderRadius = value
                Me.Invalidate()
            End If
        End Set
    End Property

    ' خاصية سمك الإطار
    Public Property BorderThickness As Integer
        Get
            Return _borderThickness
        End Get
        Set(value As Integer)
            If value > 0 Then
                _borderThickness = value
                Me.Invalidate()
            End If
        End Set
    End Property

    ' خاصية النص الافتراضي
    Public Property PlaceholderText As String
        Get
            Return _placeholderText
        End Get
        Set(value As String)
            _placeholderText = value
            ShowPlaceholderIfNeeded()
        End Set
    End Property

    ' خاصية لون النص الافتراضي
    Public Property PlaceholderColor As Color
        Get
            Return _placeholderColor
        End Get
        Set(value As Color)
            _placeholderColor = value
            If _isPlaceholderVisible Then
                _comboBox.ForeColor = _placeholderColor
            End If
        End Set
    End Property

    ' خاصية النص الحالي في الـComboBox
    Public Property ComboBoxText As String
        Get
            If _isPlaceholderVisible Then
                Return String.Empty
            End If
            Return _comboBox.Text
        End Get
        Set(value As String)
            _comboBox.Text = value
            If String.IsNullOrEmpty(value) Then
                ' عند تعيين نص فارغ، نعرض الـPlaceholder
                ShowPlaceholder()
            Else
                HidePlaceholder()
            End If
        End Set
    End Property

    ' إتاحة الوصول المباشر لخصائص الـComboBox إن رغبت
    Public ReadOnly Property InnerComboBox As ComboBox
        Get
            Return _comboBox
        End Get
    End Property

#End Region

#Region " المُنشئ والأحداث "

    Public Sub New()
        ' ضبط بعض الخصائص الافتراضية للـComboBox
        _comboBox.DropDownStyle = ComboBoxStyle.DropDown ' يمكن تغييره إلى DropDownList أو Simple
        _comboBox.FlatStyle = FlatStyle.Flat
        _comboBox.ForeColor = _placeholderColor
        _comboBox.BackColor = Color.White
        _comboBox.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        _comboBox.Location = New Point(5, 3)
        _comboBox.Width = Me.Width - 10

        ' ربط الأحداث
        AddHandler _comboBox.GotFocus, AddressOf ComboBoxGotFocus
        AddHandler _comboBox.LostFocus, AddressOf ComboBoxLostFocus
        AddHandler _comboBox.SelectedIndexChanged, AddressOf ComboBoxSelectedIndexChanged
        AddHandler _comboBox.TextChanged, AddressOf ComboBoxTextChanged

        ' إضافة العنصر للـUserControl
        Me.Controls.Add(_comboBox)

        ' تعيين هوامش الأداة
        Me.Padding = New Padding(5)

        ' عرض النص الافتراضي في البداية
        ShowPlaceholder()
    End Sub

    ' تعيين حجم الـComboBox تلقائيًا عند تغيير حجم الـUserControl
    Protected Overrides Sub OnResize(e As EventArgs)
        MyBase.OnResize(e)
        _comboBox.Width = Me.Width - (Padding.Left + Padding.Right)
        _comboBox.Height = Me.Height - (Padding.Top + Padding.Bottom)
    End Sub

#End Region

#Region " المنطق الخاص بـPlaceholder "

    Private Sub ShowPlaceholderIfNeeded()
        If String.IsNullOrEmpty(_comboBox.Text) OrElse _comboBox.SelectedIndex = -1 Then
            ShowPlaceholder()
        Else
            HidePlaceholder()
        End If
    End Sub

    Private Sub ShowPlaceholder()
        _isPlaceholderVisible = True
        _comboBox.ForeColor = _placeholderColor
        _comboBox.Text = _placeholderText
    End Sub

    Private Sub HidePlaceholder()
        If _isPlaceholderVisible Then
            _isPlaceholderVisible = False
            _comboBox.ForeColor = Color.Black
            _comboBox.Text = String.Empty
        End If
    End Sub

    Private Sub ComboBoxGotFocus(sender As Object, e As EventArgs)
        If _isPlaceholderVisible Then
            HidePlaceholder()
        End If
    End Sub

    Private Sub ComboBoxLostFocus(sender As Object, e As EventArgs)
        If String.IsNullOrEmpty(_comboBox.Text) AndAlso _comboBox.SelectedIndex = -1 Then
            ShowPlaceholder()
        End If
    End Sub

    Private Sub ComboBoxSelectedIndexChanged(sender As Object, e As EventArgs)
        ' في حال تم اختيار عنصر من القائمة، نزيل النص الافتراضي
        If _comboBox.SelectedIndex >= 0 Then
            _isPlaceholderVisible = False
            _comboBox.ForeColor = Color.Black
        End If
    End Sub

    Private Sub ComboBoxTextChanged(sender As Object, e As EventArgs)
        ' إذا كان المستخدم يكتب نصًا بشكل يدوي في حال DropDown
        If Not _isPlaceholderVisible AndAlso String.IsNullOrEmpty(_comboBox.Text) Then
            ShowPlaceholderIfNeeded()
        End If
    End Sub

#End Region

#Region " رسم الإطار والحواف الدائرية "

    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        MyBase.OnPaint(e)

        Dim g = e.Graphics
        g.SmoothingMode = SmoothingMode.AntiAlias

        ' مستطيل الإطار
        Dim rectBorder As New Rectangle(0, 0, Me.Width - 1, Me.Height - 1)

        ' إنشاء مسار مستطيل بزوايا دائرية
        Using path As GraphicsPath = GetRoundedRectanglePath(rectBorder, _borderRadius)
            ' رسم الخلفية
            Using brush As New SolidBrush(Me.BackColor)
                g.FillPath(brush, path)
            End Using

            ' رسم الإطار
            Using pen As New Pen(_borderColor, _borderThickness)
                g.DrawPath(pen, path)
            End Using
        End Using
    End Sub

    Private Function GetRoundedRectanglePath(rect As Rectangle, radius As Integer) As GraphicsPath
        Dim path = New GraphicsPath()

        If radius <= 0 Then
            path.AddRectangle(rect)
        Else
            Dim diameter = radius * 2
            path.StartFigure()
            path.AddArc(rect.X, rect.Y, diameter, diameter, 180, 90)
            path.AddArc(rect.Right - diameter, rect.Y, diameter, diameter, 270, 90)
            path.AddArc(rect.Right - diameter, rect.Bottom - diameter, diameter, diameter, 0, 90)
            path.AddArc(rect.X, rect.Bottom - diameter, diameter, diameter, 90, 90)
            path.CloseFigure()
        End If

        Return path
    End Function

#End Region

End Class
