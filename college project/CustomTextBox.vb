Imports System.Drawing.Drawing2D
Imports System.Windows.Forms

' تعريف أداة CustomTextBox التي ترث من UserControl
Public Class CustomTextBox
    Inherits UserControl

    ' خصائص الإطار (اللون ونصف القطر)
    Private _borderColor As Color = Color.Black
    Private _borderRadius As Integer = 10
    Private _borderThickness As Integer = 2 ' سمك الإطار الافتراضي

    ' خصائص النص الافتراضي (Placeholder) ولونه
    Private _placeholderText As String = ""
    Private _placeholderColor As Color = Color.Gray

    ' عنصر مربع النص الداخلي
    Private _textBox As New TextBox()

    ' حالة عرض النص الافتراضي
    Private _isPlaceholderVisible As Boolean = True

    ' نص فراغ ثابت دائمًا في بداية النص
    Private Const _fixedSpace As String = " "

    ' ======================
    ' خاصية عامة تعيد الـTextBox الداخلي
    Public ReadOnly Property InnerTextBox As TextBox
        Get
            Return _textBox
        End Get
    End Property
    ' ======================

    ' خاصية لون الإطار
    Public Property BorderColor As Color
        Get
            Return _borderColor
        End Get
        Set(value As Color)
            _borderColor = value
            Me.Invalidate() ' إعادة رسم الأداة عند تغيير القيمة
        End Set
    End Property

    ' خاصية نصف قطر الإطار
    Public Property BorderRadius As Integer
        Get
            Return _borderRadius
        End Get
        Set(value As Integer)
            If value >= 0 Then ' السماح بقيمة صفر أو أكبر
                _borderRadius = value
                Me.Invalidate() ' إعادة رسم الأداة عند تغيير القيمة
            End If
        End Set
    End Property

    ' خاصية سمك الإطار
    Public Property BorderThickness As Integer
        Get
            Return _borderThickness
        End Get
        Set(value As Integer)
            If value > 0 Then ' التحقق من أن السمك أكبر من صفر
                _borderThickness = value
                Me.Invalidate() ' إعادة رسم الأداة عند تغيير القيمة
            End If
        End Set
    End Property

    ' خاصية النص الافتراضي (Placeholder)
    Public Property PlaceholderText As String
        Get
            Return _placeholderText
        End Get
        Set(value As String)
            _placeholderText = value
            ShowPlaceholder() ' عرض النص الافتراضي عند التغيير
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
                _textBox.ForeColor = _placeholderColor ' تغيير لون النص إذا كان النص الافتراضي ظاهرًا
            End If
        End Set
    End Property

    ' خاصية النص الحالي في مربع النص
    Public Property TextBoxText As String
        Get
            If _isPlaceholderVisible Then
                Return String.Empty ' إرجاع نص فارغ إذا كان النص الافتراضي ظاهرًا
            End If
            Return _textBox.Text.Substring(_fixedSpace.Length) ' إرجاع النص مع إزالة الفراغ الثابت
        End Get
        Set(value As String)
            If String.IsNullOrEmpty(value) Then
                ShowPlaceholder() ' عرض النص الافتراضي إذا كان النص فارغًا
            Else
                _isPlaceholderVisible = False ' تأكيد إخفاء النص الافتراضي
                _textBox.Text = _fixedSpace & value ' إضافة الفراغ الثابت إلى النص الجديد
                _textBox.ForeColor = Color.Black ' تعيين لون النص إلى اللون الطبيعي
            End If
        End Set
    End Property

    ' مسح النص الحالي وإعادة عرض النص الافتراضي
    Public Sub Clear()
        TextBoxText = String.Empty ' إعادة تعيين النص إلى فارغ
    End Sub

    ' المُنشئ الخاص بالأداة
    Public Sub New()
        ' إعدادات مربع النص الداخلي
        _textBox.BorderStyle = BorderStyle.None ' إزالة الإطار الافتراضي لمربع النص
        _textBox.ForeColor = _placeholderColor ' تعيين لون النص الافتراضي
        _textBox.BackColor = Color.White ' تعيين لون الخلفية
        _textBox.Location = New Point(10, 7) ' تعيين موقع مربع النص داخل الأداة
        _textBox.Width = Me.Width - 20 ' تحديد عرض مربع النص
        _textBox.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right ' جعل مربع النص يستجيب لتغيير حجم الأداة

        ' ربط الأحداث
        AddHandler _textBox.GotFocus, AddressOf HidePlaceholder    ' إخفاء النص الافتراضي عند التركيز
        AddHandler _textBox.LostFocus, AddressOf ShowPlaceholder   ' عرض النص الافتراضي عند فقدان التركيز
        AddHandler _textBox.TextChanged, AddressOf EnforceFixedSpace ' التأكد من وجود الفراغ الثابت عند كل تعديل

        ' إضافة مربع النص إلى عناصر التحكم
        Me.Controls.Add(_textBox)

        ' إعداد الحواف
        Me.Padding = New Padding(10, 7, 10, 7)

        ' عرض النص الافتراضي
        ShowPlaceholder()
    End Sub

    ' رسم الأداة
    Protected Overrides Sub OnPaint(e As PaintEventArgs)
        MyBase.OnPaint(e)

        ' إعداد الرسومات مع التنعيم
        Dim graphics = e.Graphics
        graphics.SmoothingMode = SmoothingMode.AntiAlias

        ' تحديد المستطيل للإطار
        Dim rectBorder = New Rectangle(0, 0, Me.Width - 1, Me.Height - 1)

        ' إنشاء مسار الزوايا الدائرية
        Using path = GetRoundedRectanglePath(rectBorder, _borderRadius)
            graphics.SetClip(path) ' قص الرسم داخل الزوايا الدائرية

            ' رسم الخلفية
            Using brush As New SolidBrush(Me.BackColor)
                graphics.FillRectangle(brush, rectBorder)
            End Using

            graphics.ResetClip() ' إعادة تعيين القص

            ' رسم الإطار
            Using pen As New Pen(_borderColor, _borderThickness) ' استخدام سمك الإطار المخصص
                graphics.DrawPath(pen, path)
            End Using
        End Using
    End Sub

    ' إنشاء مسار مستطيل بزوايا دائرية أو مستقيمة
    Private Function GetRoundedRectanglePath(rect As Rectangle, radius As Integer) As GraphicsPath
        Dim path As New GraphicsPath()
        If radius <= 0 Then
            ' إذا كان نصف القطر 0، ارسم مستطيلًا بحواف مستقيمة
            path.AddRectangle(rect)
        Else
            ' رسم مستطيل بزوايا دائرية
            Dim diameter = radius * 2
            path.StartFigure()
            path.AddArc(rect.X, rect.Y, diameter, diameter, 180, 90) ' الزاوية العلوية اليسرى
            path.AddArc(rect.Right - diameter, rect.Y, diameter, diameter, 270, 90) ' الزاوية العلوية اليمنى
            path.AddArc(rect.Right - diameter, rect.Bottom - diameter, diameter, diameter, 0, 90) ' الزاوية السفلية اليمنى
            path.AddArc(rect.X, rect.Bottom - diameter, diameter, diameter, 90, 90) ' الزاوية السفلية اليسرى
            path.CloseFigure()
        End If
        Return path
    End Function

    ' عرض النص الافتراضي
    Private Sub ShowPlaceholder()
        If String.IsNullOrEmpty(_textBox.Text.Trim()) OrElse _textBox.Text = _fixedSpace Then
            _isPlaceholderVisible = True
            _textBox.Text = _fixedSpace & _placeholderText ' إضافة النص الافتراضي
            _textBox.ForeColor = _placeholderColor ' تغيير لون النص
        End If
    End Sub

    ' إخفاء النص الافتراضي
    Private Sub HidePlaceholder()
        If _isPlaceholderVisible Then
            _isPlaceholderVisible = False
            _textBox.Text = _fixedSpace ' الإبقاء على الفراغ الثابت فقط
            _textBox.ForeColor = Color.Black ' إعادة لون النص الطبيعي
        End If
    End Sub

    ' التأكد من وجود الفراغ الثابت عند تعديل النص
    Private Sub EnforceFixedSpace(sender As Object, e As EventArgs)
        If Not _textBox.Text.StartsWith(_fixedSpace) Then
            _textBox.Text = _fixedSpace & _textBox.Text.TrimStart() ' إضافة الفراغ الثابت في البداية
            _textBox.SelectionStart = _textBox.Text.Length ' إعادة موضع المؤشر إلى نهاية النص
        End If
    End Sub

End Class
