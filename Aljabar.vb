Option Strict On
Option Infer On
Imports System
Imports System.Collections.Generic
Imports Microsoft.VisualBasic

Public Module Aljabar
    Private Sub Add(rp As Report, k As LK, bag As TokenBag, s As String)
        rp.Lines.Add(New RLine(k, 0, bag.Split(s)))
        If k = LK.Stp Then
            Dim n As Integer = 0
            For Each l As RLine In rp.Lines
                If l.Kind = LK.Stp Then n += 1
            Next
            rp.Lines(rp.Lines.Count - 1).Number = n
        End If
    End Sub

    Private Function P(text As String) As Node
        Dim ps As New ExprParser()
        Return MathCore.Simp(ps.Parse(text))
    End Function

    ' Satu baris: ekspresi atau persamaan. Beberapa baris/";" : sistem linear.
    Public Function Solve(input As String) As Report
        Dim rp As New Report()
        Dim bag As New TokenBag()
        Try
            Dim trik = Kreatif.Ubah(input)
            If trik.Count > 0 Then
                Add(rp, LK.Heading, bag, "Trik akar tak hingga")
                For Each baris In trik
                    Add(rp, LK.Plain, bag, baris)
                Next
            End If
            Dim eqs = input.Split(New Char() {";"c, ChrW(10), ChrW(13)}, StringSplitOptions.RemoveEmptyEntries)
            If eqs.Length = 0 Then Throw New FormatException("Masukan kosong")
            If eqs.Length > 1 Then
                Sistem(rp, bag, eqs)
            ElseIf eqs(0).Contains("=") Then
                Persamaan(rp, bag, eqs(0))
            Else
                Dim f = P(eqs(0))
                Add(rp, LK.Heading, bag, "Penyederhanaan")
                Add(rp, LK.Stp, bag, "Bentuk awal: " & bag.Add(f))
                Add(rp, LK.Result, bag, "Hasil uraian: " & bag.Add(MathCore.Simp(MathCore.Expand(f))))
                rp.Solved = True
            End If
        Catch ex As Exception
            Add(rp, LK.Warn, bag, "GAGAL: " & ex.Message)
        End Try
        Return rp
    End Function

    Private Function Selisih(eq As String) As Node
        Dim s = eq.Split("="c)
        If s.Length <> 2 Then Throw New FormatException("Tiap persamaan harus punya tepat satu '='")
        Return MathCore.Simp(MathCore.Expand(MathCore.Subt(P(s(0)), P(s(1)))))
    End Function

    Private Sub Persamaan(rp As Report, bag As TokenBag, eq As String)
        Dim f = Selisih(eq)
        Dim q = Poly.FromNode(f, "x")
        If q Is Nothing Then Throw New FormatException("Hanya polinom dalam x (pangkat maks. 12)")
        Add(rp, LK.Heading, bag, "Persamaan polinom")
        Add(rp, LK.Stp, bag, "Pindahkan semua ke ruas kiri: " & bag.Add(q.ToNode("x")) & " = 0")
        If q.Deg < 1 Then
            Add(rp, LK.Result, bag, If(q.Deg < 0, "Benar untuk semua x", "Tidak ada penyelesaian"))
            rp.Solved = True
            Return
        End If
        ' akar rasional (teorema akar rasional)
        Dim guard As Integer = 0
        While q.Deg > 2 AndAlso guard < 12
            guard += 1
            Dim r As Rat = AkarRasional(q)
            If r Is Nothing Then Exit While
            Dim quo As Poly = Nothing, remn As Poly = Nothing
            Poly.DivMod(q, Poly.LinPoly(r), quo, remn)
            UraiAkar(rp, bag, q, r)
            q = quo
            Add(rp, LK.Result, bag, "x = " & bag.Add(MathCore.NmR(r)))
            Add(rp, LK.Plain, bag, "Jadi faktornya (x - " & Kur(r) & "), dan sisanya: " & bag.Add(q.ToNode("x")) & " = 0")
        End While
        If q.Deg = 1 Then
            Dim kanan = -q.Coef(0)
            Add(rp, LK.Stp, bag, "Pindahkan konstanta ke ruas kanan: " & q.Coef(1).ToString() & "x = " & kanan.ToString())
            Add(rp, LK.Stp, bag, "Bagi kedua ruas dengan " & Kur(q.Coef(1)) & ": x = " & kanan.ToString() & " / " & Kur(q.Coef(1)))
            Add(rp, LK.Result, bag, "x = " & bag.Add(MathCore.NmR(-q.Coef(0) / q.Coef(1))))
        ElseIf q.Deg = 2 Then
            Kuadrat(rp, bag, q)
        Else
            Add(rp, LK.Warn, bag, "Sisa polinom tidak punya akar rasional; belum bisa diselesaikan.")
            Return
        End If
        rp.Solved = True
    End Sub

    Private Function Kur(r As Rat) As String
        If r.Sign < 0 OrElse Not r.IsInt Then Return "(" & r.ToString() & ")"
        Return r.ToString()
    End Function

    Private Function Pembagi(n As Long) As String
        Dim hasil As New List(Of String)
        For i As Long = 1 To Math.Abs(n)
            If n Mod i = 0 Then hasil.Add("±" & i.ToString())
        Next
        Return String.Join(", ", hasil.ToArray())
    End Function

    ' uji akar lalu pembagian Horner, ditulis baris demi baris
    Private Sub UraiAkar(rp As Report, bag As TokenBag, q As Poly, r As Rat)
        Add(rp, LK.Stp, bag, "Cari satu akar dari " & bag.Add(q.ToNode("x")) & " = 0")
        Dim a0 = q.Coef(0), an = q.Coef(q.Deg)
        If a0.IsZero Then
            Add(rp, LK.Plain, bag, "Konstantanya 0, jadi x = 0 adalah akar.")
        ElseIf a0.IsInt AndAlso an.IsInt AndAlso Math.Abs(a0.N) <= 1000 AndAlso Math.Abs(an.N) <= 1000 Then
            Add(rp, LK.Plain, bag, "Calon akar rasional = pembagi konstanta / pembagi koefisien utama")
            Add(rp, LK.Plain, bag, "Pembagi " & a0.ToString() & ": " & Pembagi(a0.N))
            Add(rp, LK.Plain, bag, "Pembagi " & an.ToString() & ": " & Pembagi(an.N))
        End If
        Dim suku As New List(Of String)
        Dim nilai As New List(Of String)
        For i As Integer = q.Deg To 0 Step -1
            Dim c = q.Coef(i)
            If c.IsZero Then Continue For
            suku.Add(Kur(c) & If(i > 0, "·" & Kur(r) & If(i > 1, "^" & i.ToString(), ""), ""))
            nilai.Add(Kur(c * r.IPow(i)))
        Next
        Add(rp, LK.Stp, bag, "Uji x = " & r.ToString() & " dengan substitusi")
        Add(rp, LK.Plain, bag, "P(" & r.ToString() & ") = " & String.Join(" + ", suku.ToArray()))
        Add(rp, LK.Plain, bag, "= " & String.Join(" + ", nilai.ToArray()) & " = 0, jadi terbukti akar")
        Add(rp, LK.Stp, bag, "Bagi dengan (x - " & Kur(r) & ") memakai cara Horner")
        Dim bawah = an
        Add(rp, LK.Plain, bag, "Turunkan koefisien pertama: " & bawah.ToString())
        For i As Integer = q.Deg - 1 To 0 Step -1
            Dim kali = bawah * r
            Dim jumlah = q.Coef(i) + kali
            Add(rp, LK.Plain, bag, Kur(bawah) & " × " & Kur(r) & " = " & kali.ToString() & ",  lalu  " & q.Coef(i).ToString() & " + " & Kur(kali) & " = " & jumlah.ToString() & If(i = 0, "  (sisa)", ""))
            bawah = jumlah
        Next
    End Sub

    Private Function AkarRasional(q As Poly) As Rat
        If q.Coef(0).IsZero Then Return Rat.Zero
        Dim den As Long = 1
        For Each c In q.Cf
            Dim k As Long = den
            While k Mod c.D <> 0
                k += den
                If k > 100000 Then Return Nothing
            End While
            den = k
        Next
        Dim a0 = Math.Abs(q.Coef(0).N * (den \ q.Coef(0).D))
        Dim an = Math.Abs(q.Coef(q.Deg).N * (den \ q.Coef(q.Deg).D))
        If a0 > 10000 OrElse an > 1000 Then Return Nothing
        For m As Long = 1 To a0
            If a0 Mod m <> 0 Then Continue For
            For n As Long = 1 To an
                If an Mod n <> 0 Then Continue For
                For Each r In New Rat() {New Rat(m, n), New Rat(-m, n)}
                    If q.EvalAt(r).IsZero Then Return r
                Next
            Next
        Next
        Return Nothing
    End Function

    Private Sub Kuadrat(rp As Report, bag As TokenBag, q As Poly)
        Dim a = q.Coef(2), b = q.Coef(1), c = q.Coef(0)
        Dim d = b * b - New Rat(4, 1) * a * c
        Add(rp, LK.Stp, bag, "Diskriminan D = b² - 4ac = " & d.ToString() & "  (a = " & a.ToString() & ", b = " & b.ToString() & ", c = " & c.ToString() & ")")
        Add(rp, LK.Plain, bag, "D = " & Kur(b) & "² - 4·" & Kur(a) & "·" & Kur(c) & " = " & (b * b).ToString() & " - " & Kur(New Rat(4, 1) * a * c) & " = " & d.ToString())
        Add(rp, LK.Stp, bag, "Masukkan ke rumus abc: x = (-b ± √D) / 2a")
        Add(rp, LK.Plain, bag, "x = (" & (-b).ToString() & " ± √" & Kur(d) & ") / " & Kur(a + a))
        Dim t = -b / (a + a)
        If d.IsZero Then
            Add(rp, LK.Result, bag, "x = " & bag.Add(MathCore.NmR(t)) & " (akar kembar)")
            Return
        End If
        ' sederhanakan akar: sqrt(|D|) = k * sqrt(m) / penyebut
        Dim absD = If(d.Sign < 0, -d, d)
        Dim m As Long = absD.N * absD.D
        Dim k As Long = 1
        Dim i As Long = 2
        While i * i <= m
            While m Mod (i * i) = 0
                m = m \ (i * i)
                k = k * i
            End While
            i += 1
        End While
        Dim h = New Rat(k, absD.D) / (a + a)
        If h.Sign < 0 Then h = -h
        Add(rp, LK.Stp, bag, "Sederhanakan")
        Add(rp, LK.Plain, bag, "x = " & t.ToString() & " ± " & h.ToString() & If(m = 1, "", "·√" & m.ToString()) & If(d.Sign < 0, " i", ""))
        If m = 1 AndAlso d.Sign > 0 Then
            Add(rp, LK.Plain, bag, "x₁ = " & t.ToString() & " + " & h.ToString() & "  dan  x₂ = " & t.ToString() & " - " & h.ToString())
            Add(rp, LK.Result, bag, "x₁ = " & bag.Add(MathCore.NmR(t + h)))
            Add(rp, LK.Result, bag, "x₂ = " & bag.Add(MathCore.NmR(t - h)))
            Return
        End If
        Dim akar As Node = MathCore.NmR(h)
        If m <> 1 Then akar = MathCore.Simp(MathCore.Ml(akar, MathCore.Pw(MathCore.Nm(m), MathCore.Qn(1, 2))))
        Dim suku = bag.Add(akar) & If(d.Sign < 0, " i", "")
        Dim awal = If(t.IsZero, "", bag.Add(MathCore.NmR(t)) & " ")
        Add(rp, LK.Result, bag, "x₁ = " & awal & If(t.IsZero, "", "+ ") & suku)
        Add(rp, LK.Result, bag, "x₂ = " & awal & "- " & suku)
    End Sub

    ' koefisien linear eksak; kunci "" = konstanta
    Private Function Linear(n As Node) As Dictionary(Of String, Rat)
        Dim r As New Dictionary(Of String, Rat)
        Select Case n.Kind
            Case NK.Num
                r("") = n.Val
            Case NK.Sym
                r(n.Name) = Rat.One
            Case NK.Add
                For Each t In n.Args
                    For Each kv In Linear(t)
                        r(kv.Key) = If(r.ContainsKey(kv.Key), r(kv.Key) + kv.Value, kv.Value)
                    Next
                Next
            Case NK.Mul
                r("") = Rat.One
                For Each t In n.Args
                    Dim m = Linear(t)
                    If Not Konstan(m) Then
                        If Not Konstan(r) Then Throw New FormatException("Sistem harus linear")
                        Dim tmp = r
                        r = m
                        m = tmp
                    End If
                    Dim k = If(m.ContainsKey(""), m(""), Rat.Zero)
                    For Each key In New List(Of String)(r.Keys)
                        r(key) = r(key) * k
                    Next
                Next
            Case Else
                Throw New FormatException("Sistem harus linear dengan koefisien rasional")
        End Select
        Return r
    End Function

    Private Function Konstan(m As Dictionary(Of String, Rat)) As Boolean
        For Each k In m.Keys
            If k <> "" Then Return False
        Next
        Return True
    End Function

    Private Sub Sistem(rp As Report, bag As TokenBag, eqs As String())
        Dim rows As New List(Of Dictionary(Of String, Rat))
        Dim vars As New List(Of String)
        For Each e In eqs
            Dim m = Linear(Selisih(e))
            rows.Add(m)
            For Each k In m.Keys
                If k <> "" AndAlso Not vars.Contains(k) Then vars.Add(k)
            Next
        Next
        vars.Sort()
        Dim nr = rows.Count, nv = vars.Count
        Dim a(nr - 1, nv) As Rat
        For i = 0 To nr - 1
            For j = 0 To nv - 1
                a(i, j) = If(rows(i).ContainsKey(vars(j)), rows(i)(vars(j)), Rat.Zero)
            Next
            a(i, nv) = If(rows(i).ContainsKey(""), -rows(i)(""), Rat.Zero)
        Next
        Add(rp, LK.Heading, bag, "Sistem persamaan linear (eliminasi Gauss-Jordan)")
        Dim rank = 0
        For col = 0 To nv - 1
            Dim piv = -1
            For i = rank To nr - 1
                If Not a(i, col).IsZero Then
                    piv = i
                    Exit For
                End If
            Next
            If piv < 0 Then Continue For
            For j = 0 To nv
                Dim t = a(piv, j)
                a(piv, j) = a(rank, j)
                a(rank, j) = t
            Next
            Dim lead = a(rank, col)
            Add(rp, LK.Stp, bag, "Eliminasi variabel " & vars(col))
            If piv <> rank Then Add(rp, LK.Plain, bag, "Tukar baris " & (piv + 1).ToString() & " dengan baris " & (rank + 1).ToString())
            If Not lead.IsOne Then Add(rp, LK.Plain, bag, "Baris " & (rank + 1).ToString() & " dibagi " & Kur(lead))
            For j = 0 To nv
                a(rank, j) = a(rank, j) / lead
            Next
            For i = 0 To nr - 1
                Dim f = a(i, col)
                If i = rank OrElse f.IsZero Then Continue For
                Add(rp, LK.Plain, bag, "Baris " & (i + 1).ToString() & " - " & Kur(f) & " × baris " & (rank + 1).ToString())
                For j = 0 To nv
                    a(i, j) = a(i, j) - f * a(rank, j)
                Next
            Next
            Add(rp, LK.Plain, bag, "Hasilnya:")
            For i = 0 To nr - 1
                Dim terms As New List(Of Node) From {MathCore.Nm(0)}
                For j = 0 To nv - 1
                    terms.Add(MathCore.Ml(MathCore.NmR(a(i, j)), MathCore.Sy(vars(j))))
                Next
                Add(rp, LK.Plain, bag, bag.Add(MathCore.Simp(MathCore.AdL(terms))) & " = " & a(i, nv).ToString())
            Next
            rank += 1
        Next
        For i = rank To nr - 1
            If Not a(i, nv).IsZero Then
                Add(rp, LK.Result, bag, "Sistem tidak punya penyelesaian")
                rp.Solved = True
                Return
            End If
        Next
        If rank < nv Then
            Add(rp, LK.Result, bag, "Penyelesaian tak hingga banyaknya (lihat baris terakhir di atas)")
        Else
            For i = 0 To nv - 1
                Add(rp, LK.Result, bag, vars(i) & " = " & bag.Add(MathCore.NmR(a(i, nv))))
            Next
        End If
        rp.Solved = True
    End Sub
End Module
