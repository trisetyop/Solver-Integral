Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualBasic
Imports System.Collections.Generic
Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Drawing.Text
Imports System.Windows.Forms

<Assembly: System.Reflection.AssemblyTitle("Solver Integral")>
<Assembly: System.Reflection.AssemblyCopyright("Copyright (c) 2026 Tri Setyo Pamungkas, S.Farm")>

' =====================================================================
'  Tampilan WinForms: rumus dirender sendiri (GDI+) seperti typeset LaTeX
' =====================================================================

' ---------------------------------------------------------------------
'  Pengukur teks berbasis GDI+ (dipakai tata letak & penggambar)
' ---------------------------------------------------------------------
Public NotInheritable Class GdiMeasure
    Implements IMeasure

    Private ReadOnly bmp As Bitmap
    Private ReadOnly g As Graphics
    Private ReadOnly fonts As New Dictionary(Of String, Font)
    Public ReadOnly Fmt As StringFormat
    Public ReadOnly MathFamily As String
    Public ReadOnly ProseFamily As String

    Public Sub New()
        bmp = New Bitmap(2, 2)
        g = Graphics.FromImage(bmp)
        g.PageUnit = GraphicsUnit.Pixel
        g.TextRenderingHint = TextRenderingHint.AntiAlias
        Fmt = New StringFormat(StringFormat.GenericTypographic)
        Fmt.FormatFlags = Fmt.FormatFlags Or StringFormatFlags.MeasureTrailingSpaces Or StringFormatFlags.NoWrap
        MathFamily = Pick(New String() {"Cambria", "Cambria Math", "Times New Roman", "Georgia"})
        ProseFamily = Pick(New String() {"Segoe UI", "Calibri", "Tahoma", "Arial"})
    End Sub

    Private Shared Function Pick(ByVal names() As String) As String
        For Each nm As String In names
            For Each ff As FontFamily In FontFamily.Families
                If String.Equals(ff.Name, nm, StringComparison.OrdinalIgnoreCase) Then Return ff.Name
            Next
        Next
        Return FontFamily.GenericSerif.Name
    End Function

    Private Shared Function ToFontStyle(ByVal style As Integer) As FontStyle
        Dim fs As FontStyle = FontStyle.Regular
        If (style And 1) <> 0 Then fs = fs Or FontStyle.Italic
        If (style And 2) <> 0 Then fs = fs Or FontStyle.Bold
        Return fs
    End Function

    Public Function GetFont(ByVal style As Integer, ByVal size As Single) As Font
        Dim key As String = style.ToString() & ":" & Math.Round(size * 10.0F).ToString()
        Dim f As Font = Nothing
        If fonts.TryGetValue(key, f) Then Return f
        Dim fam As String = MathFamily
        If (style And 4) <> 0 Then fam = ProseFamily
        f = New Font(fam, Math.Max(size, 1.0F), ToFontStyle(style), GraphicsUnit.Pixel)
        fonts(key) = f
        Return f
    End Function

    ' jarak dari sisi atas kotak teks ke garis dasar
    Public Function Ascent(ByVal style As Integer, ByVal size As Single) As Single
        Dim f As Font = GetFont(style, size)
        Dim fs As FontStyle = ToFontStyle(style)
        Dim fam As FontFamily = f.FontFamily
        If Not fam.IsStyleAvailable(fs) Then fs = FontStyle.Regular
        Return CSng(size * fam.GetCellAscent(fs) / fam.GetEmHeight(fs))
    End Function

    Public Function Width(ByVal text As String, ByVal size As Single, ByVal style As Integer) As Single Implements IMeasure.Width
        If text Is Nothing OrElse text.Length = 0 Then Return 0
        Dim sz As SizeF = g.MeasureString(text, GetFont(style, size), 100000, Fmt)
        Return sz.Width
    End Function
End Class

' ---------------------------------------------------------------------
'  Kontrol penampil laporan (digulir, dapat di-zoom)
' ---------------------------------------------------------------------
Public NotInheritable Class MathView
    Inherits Panel

    Private ReadOnly meas As New GdiMeasure()
    Private rp As Report
    Private prims As List(Of Prim)
    Private docW As Single
    Private docH As Single
    Private zoomV As Single = 1.0F
    Private lastW As Integer = -1

    Public Sub New()
        Me.SetStyle(ControlStyles.AllPaintingInWmPaint Or ControlStyles.UserPaint Or ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw, True)
        Me.AutoScroll = True
        Me.BackColor = Color.White
        Me.TabStop = True
    End Sub

    Public Property Zoom As Single
        Get
            Return zoomV
        End Get
        Set(ByVal value As Single)
            zoomV = Math.Max(0.6F, Math.Min(3.5F, value))
            Relayout()
        End Set
    End Property

    Public ReadOnly Property DocWidth As Single
        Get
            Return docW
        End Get
    End Property

    Public ReadOnly Property DocHeight As Single
        Get
            Return docH
        End Get
    End Property

    Public Sub ShowReport(ByVal r As Report)
        rp = r
        Relayout()
        Me.AutoScrollPosition = New Point(0, 0)
    End Sub

    Private Sub Relayout()
        If rp Is Nothing Then Return
        Dim vw As Single = Me.ClientSize.Width
        If Not Me.VerticalScroll.Visible Then vw -= SystemInformation.VerticalScrollBarWidth
        lastW = Me.ClientSize.Width
        prims = DocLayout.Build(rp, meas, zoomV, Math.Max(300.0F, vw), docW, docH)
        Me.AutoScrollMinSize = New Size(CInt(docW) + 1, CInt(docH) + 1)
        Me.Invalidate()
    End Sub

    Protected Overrides Sub OnResize(ByVal eventargs As EventArgs)
        MyBase.OnResize(eventargs)
        If rp IsNot Nothing AndAlso Me.ClientSize.Width <> lastW Then Relayout()
    End Sub

    Protected Overrides Sub OnMouseDown(ByVal e As MouseEventArgs)
        MyBase.OnMouseDown(e)
        Me.Focus()
    End Sub

    Protected Overrides Sub OnMouseWheel(ByVal e As MouseEventArgs)
        If (Control.ModifierKeys And Keys.Control) = Keys.Control Then
            If e.Delta > 0 Then Zoom = zoomV * 1.1F Else Zoom = zoomV / 1.1F
            Return
        End If
        MyBase.OnMouseWheel(e)
    End Sub

    Public Sub ScrollBy(ByVal delta As Integer)
        Me.AutoScrollPosition = New Point(-Me.AutoScrollPosition.X, -Me.AutoScrollPosition.Y - delta)
    End Sub

    Protected Overrides Sub OnPaint(ByVal e As PaintEventArgs)
        MyBase.OnPaint(e)
        Dim g As Graphics = e.Graphics
        g.Clear(Me.BackColor)
        If prims Is Nothing Then Return
        g.TranslateTransform(Me.AutoScrollPosition.X, Me.AutoScrollPosition.Y)
        DrawPrims(g, prims, meas)
    End Sub

    Public Shared Function RoleColor(ByVal role As Integer) As Color
        Select Case role
            Case 1 : Return Color.FromArgb(67, 56, 202)
            Case 2 : Return Color.FromArgb(200, 36, 60)
            Case 3 : Return Color.FromArgb(79, 70, 229)
            Case 4 : Return Color.FromArgb(148, 156, 176)
            Case 5 : Return Color.FromArgb(238, 242, 255)
        End Select
        Return Color.FromArgb(30, 34, 51)
    End Function

    Public Shared Sub DrawPrims(ByVal g As Graphics, ByVal list As List(Of Prim), ByVal meas As GdiMeasure)
        g.SmoothingMode = SmoothingMode.AntiAlias
        g.TextRenderingHint = TextRenderingHint.AntiAlias
        g.PixelOffsetMode = PixelOffsetMode.HighQuality
        For Each p As Prim In list
            Dim col As Color = RoleColor(p.Role)
            Select Case p.Kind
                Case 0
                    If p.Text IsNot Nothing AndAlso p.Text.Length > 0 Then
                        Dim f As Font = meas.GetFont(p.Style, p.Size)
                        Using br As New SolidBrush(col)
                            g.DrawString(p.Text, f, br, p.X, p.Y - meas.Ascent(p.Style, p.Size), meas.Fmt)
                        End Using
                    End If
                Case 1
                    Using pen As New Pen(col, Math.Max(1.0F, p.Thick))
                        pen.StartCap = LineCap.Round
                        pen.EndCap = LineCap.Round
                        g.DrawLine(pen, p.X, p.Y, p.X2, p.Y2)
                    End Using
                Case 2
                    Using pen As New Pen(col, Math.Max(1.0F, p.Thick))
                        pen.StartCap = LineCap.Round
                        pen.EndCap = LineCap.Round
                        g.DrawArc(pen, p.X, p.Y, p.X2, p.Y2, p.A0, p.Sweep)
                    End Using
                Case 3
                    Using br As New SolidBrush(col)
                        g.FillRectangle(br, p.X, p.Y, p.X2, p.Y2)
                    End Using
            End Select
        Next
    End Sub

    ' simpan seluruh dokumen sebagai gambar
    Public Sub SaveImage(ByVal path As String)
        If prims Is Nothing Then Return
        Using bm As New Bitmap(CInt(docW) + 2, CInt(docH) + 2)
            Using g As Graphics = Graphics.FromImage(bm)
                g.Clear(Color.White)
                DrawPrims(g, prims, meas)
            End Using
            bm.Save(path, System.Drawing.Imaging.ImageFormat.Png)
        End Using
    End Sub
End Class

' ---------------------------------------------------------------------
'  Jendela utama
' ---------------------------------------------------------------------
Public NotInheritable Class MainForm
    Inherits Form

    Private ReadOnly txtF As New TextBox()
    Private ReadOnly txtLo As New TextBox()
    Private ReadOnly txtHi As New TextBox()
    Private ReadOnly cmbEx As New ComboBox()
    Private ReadOnly btnSolve As New Button()
    Private ReadOnly btnClear As New Button()
    Private ReadOnly btnLatex As New Button()
    Private ReadOnly btnText As New Button()
    Private ReadOnly btnPng As New Button()
    Private ReadOnly btnZoomIn As New Button()
    Private ReadOnly btnZoomOut As New Button()
    Private ReadOnly view As New MathView()
    Private lastReport As Report
    Private baseZoom As Single = 1.0F

    Private Const Author As String = "Tri Setyo Pamungkas, S.Farm"
    Private Shared ReadOnly Accent As Color = Color.FromArgb(79, 70, 229)
    Private Shared ReadOnly Ink As Color = Color.FromArgb(30, 34, 51)
    Private Shared ReadOnly Muted As Color = Color.FromArgb(105, 112, 134)
    Private Shared ReadOnly Page As Color = Color.FromArgb(242, 244, 250)

    Private Function Lbl(ByVal p As Control, ByVal t As String, ByVal x As Integer, ByVal y As Integer) As Label
        Dim l As New Label()
        l.Text = t
        l.AutoSize = True
        l.ForeColor = Muted
        l.BackColor = Color.Transparent
        l.Location = New Point(x, y)
        p.Controls.Add(l)
        Return l
    End Function

    Private Sub Put(ByVal p As Control, ByVal c As Control, ByVal x As Integer, ByVal y As Integer, ByVal w As Integer, ByVal h As Integer)
        c.SetBounds(x, y, w, h)
        p.Controls.Add(c)
    End Sub

    Public Sub New()
        Me.SuspendLayout()
        Me.AutoScaleDimensions = New SizeF(96.0F, 96.0F)
        Me.AutoScaleMode = AutoScaleMode.Dpi
        Me.Text = "Solver Integral " & ChrW(&H2014) & " " & Author
        Me.ClientSize = New Size(1060, 780)
        Me.MinimumSize = New Size(880, 600)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.Font = New Font("Segoe UI", 10.0F)
        Me.BackColor = Page
        Try
            Dim appIcon As Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath)
            If appIcon IsNot Nothing Then Me.Icon = appIcon
        Catch ex As Exception
        End Try

        Dim header As New Panel()
        header.Dock = DockStyle.Top
        header.Height = 76
        header.BackColor = Accent
        Dim title As Label = Lbl(header, "" & ChrW(&H222B) & "  Solver Integral", 20, 8)
        title.Font = New Font("Segoe UI", 17.0F, FontStyle.Bold)
        title.ForeColor = Color.White
        Lbl(header, "Penyelesaian langkah demi langkah", 24, 46).ForeColor = Color.FromArgb(214, 216, 255)
        Dim credit As New Label()
        credit.Text = "Dikembangkan oleh" & vbLf & Author
        credit.TextAlign = ContentAlignment.MiddleRight
        credit.ForeColor = Color.White
        credit.Dock = DockStyle.Right
        credit.Width = 300
        credit.Padding = New Padding(0, 0, 20, 0)
        header.Controls.Add(credit)

        Dim host As New Panel()
        host.Dock = DockStyle.Top
        host.Size = New Size(1060, 196)
        host.Padding = New Padding(16, 14, 16, 10)
        Dim card As New Panel()
        card.Dock = DockStyle.Fill
        card.Size = New Size(1028, 172)
        card.BackColor = Color.White
        host.Controls.Add(card)

        Lbl(card, "Fungsi f(x)", 16, 10)
        txtF.Font = New Font("Consolas", 14.0F)
        txtF.BorderStyle = BorderStyle.FixedSingle
        txtF.Text = "x^2*e^x"
        Put(card, txtF, 18, 34, 750, 30)
        txtF.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right
        Style(btnSolve, "Selesaikan", True)
        Put(card, btnSolve, 780, 32, 130, 34)
        btnSolve.Anchor = AnchorStyles.Top Or AnchorStyles.Right
        Style(btnClear, "Bersihkan", False)
        Put(card, btnClear, 918, 32, 94, 34)
        btnClear.Anchor = AnchorStyles.Top Or AnchorStyles.Right

        Lbl(card, "Batas bawah", 16, 84)
        Put(card, txtLo, 112, 81, 90, 28)
        Lbl(card, "Batas atas", 220, 84)
        Put(card, txtHi, 302, 81, 90, 28)
        txtLo.BorderStyle = BorderStyle.FixedSingle
        txtHi.BorderStyle = BorderStyle.FixedSingle
        Lbl(card, "Contoh soal", 420, 84)
        cmbEx.DropDownStyle = ComboBoxStyle.DropDownList
        cmbEx.FlatStyle = FlatStyle.Flat
        cmbEx.BackColor = Page
        cmbEx.Items.AddRange(New Object() {"3*x^2 + 2*x", "(2*x+1)^5", "x*sqrt(x+1)", "x*e^x", "x^2*sin(x)", "x*cos(2*x)", "ln(x)", "atan(x)", "e^x*sin(x)", "x*e^(x^2)", "x/(x^2+1)", "sin(x)^3", "sin(x)^2*cos(x)^2", "tan(x)^2", "1/(x^2-1)", "1/(x^2+x+1)", "(x^3+1)/(x^2-1)", "(x+3)/(x^2-x-2)", "1/(x*(x+1)*(x+2))", "1/sqrt(4-x^2)", "ln(x)/x", "sqrt(1-x^2)", "sqrt(x^2+1)", "1/(x^2*sqrt(x^2-1))", "1/(x^2+1)^2", "1/((x-1)*(x^2+1)^2)", "e^(-x^2)", "sin(x^2)", "sin(x)/x", "e^x/x", "1/ln(x)"})
        Put(card, cmbEx, 516, 81, 250, 28)

        Style(btnLatex, "Salin LaTeX", False)
        Put(card, btnLatex, 16, 124, 112, 32)
        Style(btnText, "Salin teks", False)
        Put(card, btnText, 136, 124, 100, 32)
        Style(btnPng, "Simpan PNG", False)
        Put(card, btnPng, 244, 124, 112, 32)
        Style(btnZoomOut, "A" & ChrW(&H2212) & "", False)
        Put(card, btnZoomOut, 372, 124, 46, 32)
        Style(btnZoomIn, "A+", False)
        Put(card, btnZoomIn, 424, 124, 46, 32)
        Lbl(card, "Kosongkan kedua batas untuk integral tak tentu", 486, 130)

        Dim body As New Panel()
        body.Dock = DockStyle.Fill
        body.Padding = New Padding(16, 0, 16, 0)
        view.Dock = DockStyle.Fill
        body.Controls.Add(view)

        Dim footer As New Panel()
        footer.Dock = DockStyle.Bottom
        footer.Height = 32
        Lbl(footer, "" & ChrW(&HA9) & " 2026 " & Author, 16, 6)
        Dim lic As New LinkLabel()
        lic.Text = "Lisensi MIT"
        lic.LinkColor = Accent
        lic.TextAlign = ContentAlignment.MiddleRight
        lic.Dock = DockStyle.Right
        lic.Width = 130
        lic.Padding = New Padding(0, 0, 16, 0)
        AddHandler lic.LinkClicked, Sub(sender, e) MessageBox.Show(Me, LicenseText(), "Lisensi MIT", MessageBoxButtons.OK, MessageBoxIcon.Information)
        footer.Controls.Add(lic)

        ' urutan penambahan menentukan urutan docking (yang terakhir diproses lebih dulu)
        Me.Controls.Add(body)
        Me.Controls.Add(host)
        Me.Controls.Add(header)
        Me.Controls.Add(footer)

        Me.AcceptButton = btnSolve
        AddHandler btnSolve.Click, AddressOf DoSolve
        AddHandler btnClear.Click, AddressOf DoClear
        AddHandler cmbEx.SelectedIndexChanged, AddressOf DoExample
        AddHandler btnLatex.Click, AddressOf DoCopyLatex
        AddHandler btnText.Click, AddressOf DoCopyText
        AddHandler btnPng.Click, AddressOf DoSavePng
        AddHandler btnZoomIn.Click, AddressOf DoZoomIn
        AddHandler btnZoomOut.Click, AddressOf DoZoomOut
        AddHandler Me.MouseWheel, AddressOf DoWheel

        Me.ResumeLayout(False)
        Me.PerformLayout()

        Using g As Graphics = Me.CreateGraphics()
            baseZoom = g.DpiX / 96.0F
        End Using
        view.Zoom = baseZoom
        ShowHelp()
    End Sub

    Private Sub Style(ByVal b As Button, ByVal t As String, ByVal primary As Boolean)
        b.Text = t
        b.Cursor = Cursors.Hand
        b.FlatStyle = FlatStyle.Flat
        b.FlatAppearance.BorderSize = 0
        b.BackColor = If(primary, Accent, Color.FromArgb(238, 242, 255))
        b.ForeColor = If(primary, Color.White, Ink)
        b.FlatAppearance.MouseOverBackColor = If(primary, Color.FromArgb(67, 56, 202), Color.FromArgb(224, 231, 255))
        AddHandler b.Resize, AddressOf RoundCorners
    End Sub

    Private Sub RoundCorners(ByVal sender As Object, ByVal e As EventArgs)
        Dim b As Control = DirectCast(sender, Control)
        Dim d As Integer = Math.Max(2, b.Height \ 3)
        Using p As New GraphicsPath()
            p.AddArc(0, 0, d, d, 180, 90)
            p.AddArc(b.Width - d, 0, d, d, 270, 90)
            p.AddArc(b.Width - d, b.Height - d, d, d, 0, 90)
            p.AddArc(0, b.Height - d, d, d, 90, 90)
            p.CloseFigure()
            b.Region = New Region(p)
        End Using
    End Sub

    Private Shared Function LicenseText() As String
        Return "MIT License" & vbCrLf & _
            "" & vbCrLf & _
            "Copyright (c) 2026 Tri Setyo Pamungkas, S.Farm" & vbCrLf & _
            "" & vbCrLf & _
            "Permission is hereby granted, free of charge, to any person obtaining a copy" & vbCrLf & _
            "of this software and associated documentation files (the ""Software""), to deal" & vbCrLf & _
            "in the Software without restriction, including without limitation the rights" & vbCrLf & _
            "to use, copy, modify, merge, publish, distribute, sublicense, and/or sell" & vbCrLf & _
            "copies of the Software, and to permit persons to whom the Software is" & vbCrLf & _
            "furnished to do so, subject to the following conditions:" & vbCrLf & _
            "" & vbCrLf & _
            "The above copyright notice and this permission notice shall be included in all" & vbCrLf & _
            "copies or substantial portions of the Software." & vbCrLf & _
            "" & vbCrLf & _
            "THE SOFTWARE IS PROVIDED ""AS IS"", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR" & vbCrLf & _
            "IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY," & vbCrLf & _
            "FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE" & vbCrLf & _
            "AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER" & vbCrLf & _
            "LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM," & vbCrLf & _
            "OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE" & vbCrLf & _
            "SOFTWARE."
    End Function

    Private Sub ShowHelp()
        Dim bag As New TokenBag()
        Dim r As New Report()
        r.Lines.Add(New RLine(LK.Heading, 0, bag.Split("Cara pakai")))
        r.Lines.Add(New RLine(LK.Plain, 0, bag.Split("Ketik fungsi f(x) di atas, lalu tekan [Selesaikan] atau Enter.")))
        r.Lines.Add(New RLine(LK.Plain, 0, bag.Split("Contoh penulisan:   x^2*e^x     sin(x)^2     1/(x^2-1)     ln(x)/x     sqrt(x+1)")))
        r.Lines.Add(New RLine(LK.Plain, 0, bag.Split("Perkalian implisit diperbolehkan: 2x sin x dibaca 2*x*sin(x).")))
        r.Lines.Add(New RLine(LK.Plain, 0, bag.Split("Fungsi: sin cos tan cot sec csc ln log exp sqrt abs asin acos atan sinh cosh tanh;  konstanta: e dan pi.")))
        r.Lines.Add(New RLine(LK.Plain, 0, bag.Split("Ctrl + roda mouse = perbesar/perkecil tampilan.")))
        lastReport = Nothing
        view.ShowReport(r)
    End Sub

    Private Sub DoSolve(ByVal sender As Object, ByVal e As EventArgs)
        Me.Cursor = Cursors.WaitCursor
        Try
            lastReport = IntegralEngine.SolveToReport(txtF.Text, txtLo.Text, txtHi.Text)
            view.ShowReport(lastReport)
        Catch ex As Exception
            Dim bag As New TokenBag()
            Dim r As New Report()
            r.Lines.Add(New RLine(LK.Warn, 0, bag.Split("GAGAL: terjadi kesalahan tak terduga: " & ex.Message)))
            lastReport = Nothing
            view.ShowReport(r)
        Finally
            Me.Cursor = Cursors.Default
        End Try
    End Sub

    Private Sub DoClear(ByVal sender As Object, ByVal e As EventArgs)
        txtF.Text = ""
        txtLo.Text = ""
        txtHi.Text = ""
        ShowHelp()
        txtF.Focus()
    End Sub

    Private Sub DoExample(ByVal sender As Object, ByVal e As EventArgs)
        If cmbEx.SelectedItem IsNot Nothing Then
            txtF.Text = cmbEx.SelectedItem.ToString()
            DoSolve(sender, e)
        End If
    End Sub

    Private Sub DoCopyLatex(ByVal sender As Object, ByVal e As EventArgs)
        If lastReport Is Nothing OrElse Not lastReport.Solved Then
            MessageBox.Show(Me, "Selesaikan sebuah integral terlebih dahulu.", "Salin LaTeX", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If
        Clipboard.SetText(lastReport.ResultLatex)
        MessageBox.Show(Me, "Rumus LaTeX telah disalin ke clipboard:" & vbCrLf & vbCrLf & lastReport.ResultLatex, "Salin LaTeX", MessageBoxButtons.OK, MessageBoxIcon.Information)
    End Sub

    Private Sub DoCopyText(ByVal sender As Object, ByVal e As EventArgs)
        If lastReport Is Nothing Then Return
        Clipboard.SetText(lastReport.ToPlain())
    End Sub

    Private Sub DoSavePng(ByVal sender As Object, ByVal e As EventArgs)
        If lastReport Is Nothing Then
            MessageBox.Show(Me, "Selesaikan sebuah integral terlebih dahulu.", "Simpan PNG", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If
        Using dlg As New SaveFileDialog()
            dlg.Filter = "Gambar PNG (*.png)|*.png"
            dlg.FileName = "solusi-integral.png"
            If dlg.ShowDialog(Me) = DialogResult.OK Then
                view.SaveImage(dlg.FileName)
            End If
        End Using
    End Sub

    Private Sub DoZoomIn(ByVal sender As Object, ByVal e As EventArgs)
        view.Zoom = view.Zoom * 1.12F
    End Sub

    Private Sub DoZoomOut(ByVal sender As Object, ByVal e As EventArgs)
        view.Zoom = view.Zoom / 1.12F
    End Sub

    ' roda mouse saat fokus ada di kotak teks: tetap menggulir hasil
    Private Sub DoWheel(ByVal sender As Object, ByVal e As MouseEventArgs)
        If view.Focused Then Return
        If (Control.ModifierKeys And Keys.Control) = Keys.Control Then
            If e.Delta > 0 Then view.Zoom = view.Zoom * 1.1F Else view.Zoom = view.Zoom / 1.1F
        Else
            view.ScrollBy(e.Delta)
        End If
    End Sub
End Class

Public Module Program
    Private Declare Function SetProcessDPIAware Lib "user32.dll" () As Boolean

    <STAThread()> Public Sub Main()
        Try
            SetProcessDPIAware()
        Catch ex As Exception
        End Try
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)
        Application.Run(New MainForm())
    End Sub
End Module
