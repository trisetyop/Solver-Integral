Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualBasic
Imports System.Collections.Generic
Imports System.Globalization

' =====================================================================
'  Mesin tata letak rumus (mirip LaTeX) - tidak bergantung pada GDI+.
'  Menghasilkan daftar primitif (teks, garis, busur, persegi) yang
'  digambar oleh tampilan WinForms atau oleh alat uji.
' =====================================================================

Public Interface IMeasure
    ' style: 1 = miring, 2 = tebal, 4 = font teks biasa (bukan font matematika)
    Function Width(ByVal text As String, ByVal size As Single, ByVal style As Integer) As Single
End Interface

Public NotInheritable Class Prim
    Public Kind As Integer      ' 0 teks, 1 garis, 2 busur, 3 persegi isi
    Public X As Single          ' teks: posisi x, garis dasar di Y
    Public Y As Single
    Public X2 As Single         ' garis: titik akhir; busur/persegi: lebar
    Public Y2 As Single         ' garis: titik akhir; busur/persegi: tinggi
    Public A0 As Single
    Public Sweep As Single
    Public Size As Single
    Public Style As Integer
    Public Text As String
    Public Thick As Single
    Public Role As Integer      ' 0 normal, 1 biru, 2 merah, 3 hijau, 4 abu-abu, 5 latar hijau muda

    Public Function Moved(ByVal dx As Single, ByVal dy As Single) As Prim
        Dim p As Prim = DirectCast(Me.MemberwiseClone(), Prim)
        p.X += dx
        p.Y += dy
        If p.Kind = 1 Then
            p.X2 += dx
            p.Y2 += dy
        End If
        Return p
    End Function
End Class

Public NotInheritable Class MBox
    Public W As Single
    Public Asc As Single        ' tinggi di atas garis dasar
    Public Desc As Single       ' kedalaman di bawah garis dasar
    Public ReadOnly Prims As New List(Of Prim)

    Public Sub Put(ByVal src As MBox, ByVal dx As Single, ByVal dy As Single)
        For Each p As Prim In src.Prims
            Prims.Add(p.Moved(dx, dy))
        Next
    End Sub
End Class

Public NotInheritable Class MathLayout
    Private ReadOnly meas As IMeasure
    Private Const MinusCh As Integer = &H2212

    Public Sub New(ByVal m As IMeasure)
        meas = m
    End Sub

    ' ------------------------------------------------------------ dasar
    Public Function Txt(ByVal s As String, ByVal sz As Single, ByVal style As Integer) As MBox
        Dim b As New MBox()
        b.W = meas.Width(s, sz, style)
        b.Asc = 0.78F * sz
        b.Desc = 0.22F * sz
        Dim p As New Prim()
        p.Kind = 0
        p.Text = s
        p.Size = sz
        p.Style = style
        b.Prims.Add(p)
        Return b
    End Function

    Public Function Gap(ByVal w As Single) As MBox
        Dim b As New MBox()
        b.W = w
        Return b
    End Function

    Public Function Row(ByVal items As List(Of MBox)) As MBox
        Dim r As New MBox()
        Dim x As Single = 0
        For Each it As MBox In items
            r.Put(it, x, 0)
            x += it.W
            If it.Asc > r.Asc Then r.Asc = it.Asc
            If it.Desc > r.Desc Then r.Desc = it.Desc
        Next
        r.W = x
        Return r
    End Function

    Private Function Line1(ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single, ByVal th As Single) As Prim
        Dim p As New Prim()
        p.Kind = 1
        p.X = x1
        p.Y = y1
        p.X2 = x2
        p.Y2 = y2
        p.Thick = th
        Return p
    End Function

    Private Function Arc1(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, ByVal a0 As Single, ByVal sw As Single, ByVal th As Single) As Prim
        Dim p As New Prim()
        p.Kind = 2
        p.X = x
        p.Y = y
        p.X2 = w
        p.Y2 = h
        p.A0 = a0
        p.Sweep = sw
        p.Thick = th
        Return p
    End Function

    Private Function Stroke(ByVal sz As Single) As Single
        Return Math.Max(1.0F, 0.06F * sz)
    End Function

    ' ------------------------------------------------------------ struktur
    Public Function Frac(ByVal num As MBox, ByVal den As MBox, ByVal sz As Single) As MBox
        Dim pad As Single = 0.12F * sz
        Dim w As Single = Math.Max(num.W, den.W) + 2.0F * pad
        Dim axis As Single = 0.3F * sz
        Dim gp As Single = 0.13F * sz
        Dim ny As Single = -(axis + gp + num.Desc)
        Dim dy As Single = -axis + gp + den.Asc
        Dim r As New MBox()
        r.W = w
        r.Put(num, (w - num.W) / 2.0F, ny)
        r.Put(den, (w - den.W) / 2.0F, dy)
        r.Prims.Add(Line1(pad * 0.4F, -axis, w - pad * 0.4F, -axis, Stroke(sz)))
        r.Asc = -(ny - num.Asc)
        r.Desc = dy + den.Desc
        Return r
    End Function

    Public Function Sup(ByVal baseBox As MBox, ByVal supBox As MBox, ByVal sz As Single) As MBox
        Dim shift As Single = Math.Max(0.42F * sz, baseBox.Asc * 0.6F)
        Dim r As New MBox()
        r.Put(baseBox, 0, 0)
        Dim sx As Single = baseBox.W + 0.03F * sz
        r.Put(supBox, sx, -shift)
        r.W = sx + supBox.W + 0.02F * sz
        r.Asc = Math.Max(baseBox.Asc, shift + supBox.Asc)
        r.Desc = Math.Max(baseBox.Desc, supBox.Desc - shift)
        Return r
    End Function

    Public Function Paren(ByVal box As MBox, ByVal sz As Single) As MBox
        Dim h As Single = box.Asc + box.Desc
        If h <= 1.3F * sz Then
            Dim l As New List(Of MBox)
            l.Add(Txt("(", sz, 0))
            l.Add(box)
            l.Add(Txt(")", sz, 0))
            Return Row(l)
        End If
        Dim yTop As Single = -(box.Asc + 0.06F * sz)
        Dim yBot As Single = box.Desc + 0.06F * sz
        Dim hh As Single = yBot - yTop
        Dim bulge As Single = 0.07F * sz + 0.035F * hh
        Dim rad As Single = bulge / 0.426F
        Dim pad As Single = 0.05F * sz
        Dim th As Single = Stroke(sz)
        Dim r As New MBox()
        r.Prims.Add(Arc1(0, yTop, 2.0F * rad, hh, 125.0F, 110.0F, th))
        r.Put(box, bulge + pad, 0)
        Dim x0 As Single = bulge + pad + box.W + pad
        r.Prims.Add(Arc1(x0 + bulge - 2.0F * rad, yTop, 2.0F * rad, hh, 305.0F, 110.0F, th))
        r.W = x0 + bulge
        r.Asc = Math.Max(box.Asc, -yTop)
        r.Desc = Math.Max(box.Desc, yBot)
        Return r
    End Function

    Public Function Bars(ByVal box As MBox, ByVal sz As Single) As MBox
        Dim pad As Single = 0.14F * sz
        Dim yTop As Single = -(box.Asc + 0.06F * sz)
        Dim yBot As Single = box.Desc + 0.06F * sz
        Dim th As Single = Stroke(sz)
        Dim r As New MBox()
        r.Prims.Add(Line1(pad * 0.5F, yTop, pad * 0.5F, yBot, th))
        r.Put(box, pad, 0)
        r.Prims.Add(Line1(pad + box.W + pad * 0.5F, yTop, pad + box.W + pad * 0.5F, yBot, th))
        r.W = box.W + 2.0F * pad
        r.Asc = Math.Max(box.Asc, -yTop)
        r.Desc = Math.Max(box.Desc, yBot)
        Return r
    End Function

    Public Function Radical(ByVal box As MBox, ByVal sz As Single) As MBox
        Dim rw As Single = 0.62F * sz
        Dim yTop As Single = -(box.Asc + 0.16F * sz)
        Dim yBot As Single = box.Desc + 0.05F * sz
        Dim h As Single = yBot - yTop
        Dim over As Single = 0.1F * sz
        Dim th As Single = Stroke(sz)
        Dim r As New MBox()
        r.Prims.Add(Line1(0.0F, yTop + 0.6F * h, 0.2F * rw, yTop + 0.55F * h, th))
        r.Prims.Add(Line1(0.2F * rw, yTop + 0.55F * h, 0.5F * rw, yBot, th * 1.5F))
        r.Prims.Add(Line1(0.5F * rw, yBot, rw, yTop, th))
        r.Prims.Add(Line1(rw, yTop, rw + box.W + over, yTop, th))
        r.Put(box, rw + 0.02F * sz, 0)
        r.W = rw + box.W + over + 0.02F * sz
        r.Asc = -yTop + 0.04F * sz
        r.Desc = Math.Max(box.Desc, yBot)
        Return r
    End Function

    ' ------------------------------------------------------------ integral
    Private Function LayInt(ByVal n As Node, ByVal sz As Single) As MBox
        Dim f As Node = n.Args(0)
        Dim vn As String = n.Args(1).Name
        Dim body As MBox = Lay(f, sz)
        If f.Kind = NK.Add Then body = Paren(body, sz)
        Dim items As New List(Of MBox)
        items.Add(body)
        items.Add(Gap(0.22F * sz))
        items.Add(Txt("d", sz, 0))
        items.Add(Txt(vn, sz, 1))
        Dim content As MBox = Row(items)
        Dim h As Single = content.Asc + content.Desc
        Dim gz As Single = Math.Max(1.45F * sz, 1.1F * h)
        Dim glyph As MBox = Txt(ChrW(&H222B), gz, 0)
        Dim yc As Single = (content.Desc - content.Asc) / 2.0F
        Dim gy As Single = yc + 0.3F * gz
        Dim gTop As Single = gy - 0.86F * gz
        Dim gBot As Single = gy + 0.26F * gz
        Dim r As New MBox()
        Dim gp As Prim = glyph.Prims(0)
        gp.Y = gy
        r.Prims.Add(gp)
        Dim startX As Single = glyph.W
        Dim asc As Single = Math.Max(content.Asc, -gTop)
        Dim desc As Single = Math.Max(content.Desc, gBot)
        If n.Args.Count = 4 Then
            Dim lsz As Single = 0.62F * sz
            Dim lo As MBox = Lay(n.Args(2), lsz)
            Dim hi As MBox = Lay(n.Args(3), lsz)
            Dim limX As Single = glyph.W * 0.62F
            Dim hiY As Single = gTop + hi.Asc * 0.8F
            Dim loY As Single = gBot - lo.Desc * 0.3F + 0.06F * sz
            r.Put(hi, limX + 0.1F * sz, hiY)
            r.Put(lo, limX - 0.1F * sz, loY)
            startX = Math.Max(glyph.W, Math.Max(limX + 0.1F * sz + hi.W, limX - 0.1F * sz + lo.W))
            asc = Math.Max(asc, -(hiY - hi.Asc))
            desc = Math.Max(desc, loY + lo.Desc)
        End If
        startX += 0.14F * sz
        r.Put(content, startX, 0)
        r.W = startX + content.W
        r.Asc = asc
        r.Desc = desc
        Return r
    End Function

    ' ------------------------------------------------------------ fungsi
    Private Function IsStdFn(ByVal name As String) As Boolean
        Select Case name
            Case "sin", "cos", "tan", "cot", "sec", "csc", "sinh", "cosh", "tanh", "ln", "asin", "acos", "atan"
                Return True
        End Select
        Return False
    End Function

    Private Function LowerSmall(ByVal text As String, ByVal sz As Single) As MBox
        Dim small As MBox = Txt(text, 0.62F * sz, 0)
        Dim b As New MBox()
        b.Put(small, 0, 0.2F * sz)
        b.W = small.W + 0.02F * sz
        b.Asc = 0
        b.Desc = 0.2F * sz + small.Desc
        Return b
    End Function

    Private Function LayHyp(ByVal n As Node, ByVal sz As Single) As MBox
        Dim hp As Integer = AscW(n.Name(4)) - 48
        Dim hq As Integer = AscW(n.Name(6)) - 48
        Dim items As New List(Of MBox)
        items.Add(Gap(0.12F * sz))
        items.Add(LowerSmall(hp.ToString(), sz))
        items.Add(Txt("F", sz, 0))
        items.Add(LowerSmall(hq.ToString(), sz))
        items.Add(Gap(0.04F * sz))
        Dim inner As New List(Of MBox)
        For i As Integer = 0 To hp - 1
            If i > 0 Then inner.Add(Txt(", ", sz, 0))
            inner.Add(Lay(n.Args(i), sz))
        Next
        inner.Add(Txt(";", sz, 0))
        inner.Add(Gap(0.3F * sz))
        For j As Integer = 0 To hq - 1
            If j > 0 Then inner.Add(Txt(", ", sz, 0))
            inner.Add(Lay(n.Args(hp + j), sz))
        Next
        inner.Add(Txt(";", sz, 0))
        inner.Add(Gap(0.3F * sz))
        inner.Add(Lay(n.Args(hp + hq), sz))
        items.Add(Paren(Row(inner), sz))
        Return Row(items)
    End Function

    Private Function LayFn(ByVal n As Node, ByVal sz As Single, ByVal expo As MBox) As MBox
        If n.Name.StartsWith("$hyp", StringComparison.Ordinal) Then Return LayHyp(n, sz)
        Dim a As Node = n.Args(0)
        Select Case n.Name
            Case "$int"
                Return LayInt(n, sz)
            Case "$par"
                Return Paren(Lay(a, sz), sz)
            Case "abs"
                Return Bars(Lay(a, sz), sz)
        End Select
        Dim nm As String = FnDisp(n.Name)
        Dim style As Integer = 0
        If (nm.Length = 1 AndAlso Not n.Name.StartsWith("fresnel", StringComparison.Ordinal)) OrElse n.Name = "Q'" Then style = 1
        Dim nameBox As MBox = Txt(nm, sz, style)
        If expo IsNot Nothing Then nameBox = Sup(nameBox, expo, sz)
        Dim items As New List(Of MBox)
        items.Add(nameBox)
        items.Add(Gap(0.05F * sz))
        If n.Name = "ln" AndAlso a.Kind = NK.Fn AndAlso a.Name = "abs" Then
            items.Add(Bars(Lay(a.Args(0), sz), sz))
        Else
            items.Add(Paren(Lay(a, sz), sz))
        End If
        Return Row(items)
    End Function

    ' ------------------------------------------------------------ simpul
    Private Function LayNum(ByVal r As Rat, ByVal sz As Single) As MBox
        Dim items As New List(Of MBox)
        If r.Sign < 0 Then
            items.Add(Txt(ChrW(MinusCh), sz, 0))
            items.Add(Gap(0.06F * sz))
        End If
        If r.IsInt Then
            items.Add(Txt(Math.Abs(r.N).ToString(CultureInfo.InvariantCulture), sz, 0))
        Else
            items.Add(Frac(Txt(Math.Abs(r.N).ToString(CultureInfo.InvariantCulture), sz, 0), Txt(r.D.ToString(CultureInfo.InvariantCulture), sz, 0), sz))
        End If
        Return Row(items)
    End Function

    Public Function LayP(ByVal n As Node, ByVal minPrec As Integer, ByVal sz As Single) As MBox
        Dim b As MBox = Lay(n, sz)
        If PrecOf(n) < minPrec Then Return Paren(b, sz)
        Return b
    End Function

    Public Function Lay(ByVal n As Node, ByVal sz As Single) As MBox
        Select Case n.Kind
            Case NK.Num
                Return LayNum(n.Val, sz)
            Case NK.Sym
                Return Txt(n.Name, sz, 1)
            Case NK.Cst
                If n.Name = "pi" Then Return Txt(ChrW(&H3C0), sz, 0)
                Return Txt("e", sz, 0)
            Case NK.Fn
                Return LayFn(n, sz, Nothing)
            Case NK.Pow
                Return LayPow(n, sz)
            Case NK.Add
                Return LayAdd(n, sz)
            Case Else
                Return LayMul(n, sz)
        End Select
    End Function

    Private Function ExpSize(ByVal sz As Single) As Single
        Return Math.Max(0.7F * sz, 7.0F)
    End Function

    Private Function LayPow(ByVal n As Node, ByVal sz As Single) As MBox
        Dim b As Node = n.Args(0)
        Dim e As Node = n.Args(1)
        If e.Kind = NK.Num Then
            If e.Val.N = 1 AndAlso e.Val.D = 2 Then Return Radical(Lay(b, sz), sz)
            If e.Val.Sign < 0 Then
                Dim pe As Rat = -e.Val
                Dim den As Node
                If pe.IsOne Then den = b Else den = Pw(b, NmR(pe))
                Return Frac(Txt("1", sz, 0), Lay(den, sz), sz)
            End If
            If b.Kind = NK.Fn AndAlso IsStdFn(b.Name) AndAlso e.Val.IsInt Then
                Return LayFn(b, sz, Lay(e, ExpSize(sz)))
            End If
        End If
        Dim eb As MBox
        If e.Kind = NK.Num AndAlso Not e.Val.IsInt Then
            Dim sg As String = ""
            If e.Val.Sign < 0 Then sg = ChrW(MinusCh)
            eb = Txt(sg & Math.Abs(e.Val.N).ToString(CultureInfo.InvariantCulture) & "/" & e.Val.D.ToString(CultureInfo.InvariantCulture), ExpSize(sz), 0)
        Else
            eb = Lay(e, ExpSize(sz))
        End If
        Return Sup(LayP(b, 4, sz), eb, sz)
    End Function

    Private Function LayAdd(ByVal n As Node, ByVal sz As Single) As MBox
        Dim terms As List(Of Node) = OrderedTerms(n)
        Dim items As New List(Of MBox)
        For i As Integer = 0 To terms.Count - 1
            Dim t As Node = terms(i)
            If i = 0 Then
                items.Add(Lay(t, sz))
            Else
                items.Add(Gap(0.27F * sz))
                If LeadNeg(t) Then
                    items.Add(Txt(ChrW(MinusCh), sz, 0))
                    items.Add(Gap(0.27F * sz))
                    items.Add(LayP(Ng(t), 2, sz))
                Else
                    items.Add(Txt("+", sz, 0))
                    items.Add(Gap(0.27F * sz))
                    items.Add(Lay(t, sz))
                End If
            End If
        Next
        Return Row(items)
    End Function

    Private Function StartsDigit(ByVal f As Node) As Boolean
        Return f.Kind = NK.Num OrElse (f.Kind = NK.Pow AndAlso f.Args(0).Kind = NK.Num)
    End Function

    Private Function LayMul(ByVal n As Node, ByVal sz As Single) As MBox
        Dim c As Rat = Rat.One
        Dim idx As Integer = 0
        If n.Args(0).Kind = NK.Num Then
            c = n.Args(0).Val
            idx = 1
        End If
        Dim numN As New List(Of Node)
        Dim denN As New List(Of Node)
        For i As Integer = idx To n.Args.Count - 1
            Dim f As Node = n.Args(i)
            If f.Kind = NK.Pow AndAlso f.Args(1).Kind = NK.Num AndAlso f.Args(1).Val.Sign < 0 Then
                Dim pe As Rat = -f.Args(1).Val
                If pe.IsOne Then denN.Add(f.Args(0)) Else denN.Add(Pw(f.Args(0), NmR(pe)))
            Else
                numN.Add(f)
            End If
        Next
        Dim ordered As New List(Of Node)
        For r As Integer = 0 To 4
            For Each f As Node In numN
                If FactorRank(f) = r Then ordered.Add(f)
            Next
        Next
        Dim cn As Long = Math.Abs(c.N)
        Dim hasFrac As Boolean = denN.Count > 0 OrElse c.D <> 1

        Dim numItems As New List(Of MBox)
        If ordered.Count = 0 Then
            numItems.Add(Txt(cn.ToString(CultureInfo.InvariantCulture), sz, 0))
        Else
            Dim bare As Boolean = hasFrac AndAlso ordered.Count = 1 AndAlso cn = 1
            If cn <> 1 Then numItems.Add(Txt(cn.ToString(CultureInfo.InvariantCulture), sz, 0))
            For Each f As Node In ordered
                If numItems.Count > 0 Then
                    If StartsDigit(f) Then
                        numItems.Add(Gap(0.1F * sz))
                        numItems.Add(Txt(ChrW(&HB7), sz, 0))
                        numItems.Add(Gap(0.1F * sz))
                    Else
                        numItems.Add(Gap(0.07F * sz))
                    End If
                End If
                If bare Then numItems.Add(Lay(f, sz)) Else numItems.Add(LayP(f, 3, sz))
            Next
        End If
        Dim core As MBox
        If hasFrac Then
            Dim denItems As New List(Of MBox)
            Dim cnt As Integer = denN.Count
            If c.D <> 1 Then cnt += 1
            If c.D <> 1 Then denItems.Add(Txt(c.D.ToString(CultureInfo.InvariantCulture), sz, 0))
            For Each d As Node In denN
                If denItems.Count > 0 Then
                    If StartsDigit(d) Then
                        denItems.Add(Gap(0.1F * sz))
                        denItems.Add(Txt(ChrW(&HB7), sz, 0))
                        denItems.Add(Gap(0.1F * sz))
                    Else
                        denItems.Add(Gap(0.07F * sz))
                    End If
                End If
                If cnt = 1 Then denItems.Add(Lay(d, sz)) Else denItems.Add(LayP(d, 3, sz))
            Next
            core = Frac(Row(numItems), Row(denItems), sz)
        Else
            core = Row(numItems)
        End If
        If c.Sign < 0 Then
            Dim l As New List(Of MBox)
            l.Add(Txt(ChrW(MinusCh), sz, 0))
            l.Add(Gap(0.06F * sz))
            l.Add(core)
            Return Row(l)
        End If
        Return core
    End Function

    ' ------------------------------------------------------------ baris campuran teks + rumus
    Public Function LayRows(ByVal segs As List(Of Seg), ByVal mathSz As Single, ByVal proseSz As Single, ByVal proseStyle As Integer, ByVal maxW As Single) As List(Of MBox)
        Dim atoms As New List(Of MBox)
        For Each sg As Seg In segs
            If sg.IsMath Then
                atoms.Add(Lay(sg.Math, mathSz))
            Else
                Dim t As String = sg.Text
                Dim i As Integer = 0
                While i < t.Length
                    Dim j As Integer = i
                    While j < t.Length AndAlso t(j) <> " "c
                        j += 1
                    End While
                    While j < t.Length AndAlso t(j) = " "c
                        j += 1
                    End While
                    Dim wd As String = t.Substring(i, j - i)
                    Dim core As String = wd.Trim()
                    If core = "=" OrElse core = "+" OrElse core = "-" OrElse core = ChrW(&H2248) OrElse core = ChrW(&H2265) OrElse core = ChrW(&H2260) Then
                        If core = "-" Then core = ChrW(&H2212)
                        Dim lead As String = ""
                        If wd.StartsWith(" ", StringComparison.Ordinal) Then lead = " "
                        If lead.Length > 0 AndAlso atoms.Count = 0 Then lead = ""
                        Dim opBox As MBox = Txt(core, mathSz, 0)
                        Dim pieces As New List(Of MBox)
                        pieces.Add(Gap(0.06F * mathSz))
                        pieces.Add(opBox)
                        pieces.Add(Gap(0.3F * mathSz))
                        atoms.Add(Row(pieces))
                    Else
                        atoms.Add(Txt(wd, proseSz, 4 Or proseStyle))
                    End If
                    i = j
                End While
            End If
        Next
        Dim rows As New List(Of MBox)
        Dim cur As New List(Of MBox)
        Dim curW As Single = 0
        For Each a As MBox In atoms
            If cur.Count > 0 AndAlso curW + a.W > maxW Then
                rows.Add(Row(cur))
                cur = New List(Of MBox)
                curW = 0
            End If
            cur.Add(a)
            curW += a.W
        Next
        If cur.Count > 0 Then rows.Add(Row(cur))
        If rows.Count = 0 Then rows.Add(Txt("", proseSz, 4))
        Return rows
    End Function
End Class

' =====================================================================
'  Tata letak dokumen (seluruh laporan) menjadi daftar primitif
' =====================================================================
Public Module DocLayout

    Public Function Build(ByVal rp As Report, ByVal meas As IMeasure, ByVal zoom As Single, ByVal viewW As Single, ByRef totW As Single, ByRef totH As Single) As List(Of Prim)
        Dim lay As New MathLayout(meas)
        Dim prose As Single = 15.0F * zoom
        Dim mathSz As Single = 17.0F * zoom
        Dim margin As Single = 18.0F * zoom
        Dim y As Single = 12.0F * zoom
        Dim maxX As Single = 0
        Dim res As New List(Of Prim)

        For Each ln As RLine In rp.Lines
            Dim lineRole As Integer = 0
            Select Case ln.Kind
                Case LK.Blank
                    y += 0.5F * prose

                Case LK.Title, LK.Heading
                    y += 0.35F * prose
                    Dim hb As MBox = lay.Txt(ln.PlainText(), prose * 1.02F, 4 Or 2)
                    Dim p0 As New List(Of Prim)
                    For Each p As Prim In hb.Prims
                        Dim q As Prim = p.Moved(margin, y + hb.Asc)
                        q.Role = 3
                        res.Add(q)
                    Next
                    y += hb.Asc + hb.Desc + 0.18F * prose
                    Dim rule As New Prim()
                    rule.Kind = 1
                    rule.X = margin
                    rule.X2 = Math.Max(margin + hb.W + 40.0F * zoom, viewW - margin)
                    rule.Y = y
                    rule.Y2 = y
                    rule.Thick = 1.0F
                    rule.Role = 4
                    res.Add(rule)
                    y += 0.4F * prose
                    If margin + hb.W > maxX Then maxX = margin + hb.W

                Case Else
                    If ln.Kind = LK.Warn Then lineRole = 2
                    Dim x0 As Single = margin + 8.0F * zoom
                    Dim labelBox As MBox = Nothing
                    Dim contentX As Single = x0
                    Dim msz As Single = mathSz
                    Dim psz As Single = prose
                    If ln.Kind = LK.Stp Then
                        If ln.Level = 0 Then
                            x0 = margin
                            labelBox = lay.Txt("Langkah " & ln.Number.ToString(CultureInfo.InvariantCulture), prose * 0.95F, 4 Or 2)
                            contentX = x0 + labelBox.W + 0.7F * prose
                        Else
                            x0 = margin + ln.Level * 26.0F * zoom
                            labelBox = lay.Txt(ChrW(&H2022), prose, 4)
                            contentX = x0 + 0.95F * prose
                        End If
                    ElseIf ln.Kind = LK.Plain AndAlso ln.Level > 0 Then
                        ' rincian hitungan: menjorok di bawah langkahnya
                        x0 = margin + (28.0F + (ln.Level - 1) * 26.0F) * zoom
                        contentX = x0
                    ElseIf ln.Kind = LK.Result Then
                        msz = mathSz * 1.25F
                        psz = prose * 1.1F
                        x0 = margin + 14.0F * zoom
                        contentX = x0
                    End If
                    Dim avail As Single = Math.Max(240.0F * zoom, viewW - contentX - margin)
                    Dim rows As List(Of MBox) = lay.LayRows(ln.Segs, msz, psz, 0, avail)
                    Dim padV As Single = 0
                    If ln.Kind = LK.Result Then padV = 0.45F * prose
                    Dim top As Single = y
                    Dim bgIndex As Integer = res.Count
                    y += padV
                    Dim firstBase As Single = 0
                    Dim lineW As Single = 0
                    For ri As Integer = 0 To rows.Count - 1
                        Dim rw As MBox = rows(ri)
                        Dim baseY As Single = y + rw.Asc
                        If ri = 0 Then firstBase = baseY
                        For Each p As Prim In rw.Prims
                            Dim q As Prim = p.Moved(contentX, baseY)
                            If lineRole <> 0 Then q.Role = lineRole
                            res.Add(q)
                        Next
                        If rw.W > lineW Then lineW = rw.W
                        y += rw.Asc + rw.Desc + 0.3F * prose
                    Next
                    y -= 0.3F * prose
                    If labelBox IsNot Nothing Then
                        For Each p As Prim In labelBox.Prims
                            Dim q As Prim = p.Moved(x0, firstBase)
                            q.Role = 1
                            If ln.Kind = LK.Stp AndAlso ln.Level > 0 Then q.Role = 4
                            res.Add(q)
                        Next
                    End If
                    If ln.Kind = LK.Result Then
                        y += padV
                        Dim bg As New Prim()
                        bg.Kind = 3
                        bg.X = margin - 6.0F * zoom
                        bg.Y = top
                        bg.X2 = Math.Max(contentX + lineW + 12.0F * zoom, viewW - 2.0F * margin + 6.0F * zoom) - bg.X
                        bg.Y2 = y - top
                        bg.Role = 5
                        res.Insert(bgIndex, bg)
                        y += 0.3F * prose
                        If bg.X + bg.X2 > maxX Then maxX = bg.X + bg.X2
                    End If
                    If contentX + lineW > maxX Then maxX = contentX + lineW
                    y += 0.42F * prose
            End Select
        Next
        totW = maxX + margin
        totH = y + margin
        Return res
    End Function
End Module
