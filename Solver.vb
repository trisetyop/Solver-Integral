Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualBasic
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Text

' =====================================================================
'  Pemecah integral: aturan-aturan integrasi + pencatat langkah
' =====================================================================

Public Class SolverLimitException
    Inherits Exception
    Public Sub New()
        MyBase.New("Batas komputasi tercapai")
    End Sub
End Class

Public NotInheritable Class StepItem
    Public ReadOnly Level As Integer
    Public ReadOnly Text As String
    Public ReadOnly IsDetail As Boolean
    Public Sub New(ByVal lv As Integer, ByVal tx As String, Optional ByVal detail As Boolean = False)
        IsDetail = detail
        Level = lv
        Text = tx
    End Sub
End Class

Friend NotInheritable Class CycFrame
    Public ReadOnly Integrand As Node
    Public ReadOnly Variable As String
    Public ReadOnly Placeholder As Node
    Public Used As Boolean
    Public Sub New(ByVal f As Node, ByVal v As String, ByVal ph As Node)
        Integrand = f
        Variable = v
        Placeholder = ph
        Used = False
    End Sub
End Class

Public NotInheritable Class Solver
    Public ReadOnly Steps As New List(Of StepItem)
    Private lvl As Integer = 0
    Private depth As Integer = 0
    Private calls As Integer = 0
    Private subCount As Integer = 0
    Private ReadOnly frames As New List(Of CycFrame)
    Private ReadOnly subNames As New List(Of String)
    Public ReadOnly Bag As TokenBag
    Public AssumePositive As Boolean = False

    Public Sub New(ByVal usedSyms As HashSet(Of String), ByVal v As String, ByVal tokenBag As TokenBag)
        Bag = tokenBag
        For Each c As String In New String() {"u", "w", "t", "s", "r", "p", "q"}
            If Not usedSyms.Contains(c) AndAlso c <> v Then subNames.Add(c)
        Next
    End Sub

    ' ------------------------------------------------------------ util
    Private Sub Say(ByVal text As String)
        Steps.Add(New StepItem(lvl, text))
    End Sub

    ' baris rincian hitungan di bawah sebuah langkah
    Private Sub Note(ByVal text As String)
        Steps.Add(New StepItem(lvl, text, True))
    End Sub

    Private Sub Rollback(ByVal mark As Integer)
        If Steps.Count > mark Then Steps.RemoveRange(mark, Steps.Count - mark)
    End Sub

    ' --- penanda rumus (dirender sebagai matematika oleh tampilan)
    Private Function Mt(ByVal n As Node) As String
        Return Bag.Add(n)
    End Function

    Private Function Mv(ByVal name As String) As String
        Return Bag.Add(Sy(name))
    End Function

    Private Function Mf(ByVal text As String) As String
        Return Bag.Add(New ExprParser().Parse(text))
    End Function

    Private Function IntS(ByVal f As Node, ByVal v As String) As String
        Return Bag.Add(IntN(f, v))
    End Function

    Private Function Par(ByVal n As Node) As String
        If n.Kind = NK.Add OrElse LeadNeg(n) OrElse (n.Kind = NK.Num AndAlso n.Val.D <> 1) Then Return Bag.Add(ParN(n))
        Return Bag.Add(n)
    End Function

    ' ------------------------------------------------------------ inti
    Public Function Integrate(ByVal f As Node, ByVal v As String) As Node
        calls += 1
        If calls > 4000 Then Throw New SolverLimitException()
        If depth > 22 Then Return Nothing
        depth += 1
        Try
            Return Core(Simp(f), v)
        Finally
            depth -= 1
        End Try
    End Function

    Private Function Core(ByVal f As Node, ByVal v As String) As Node
        Dim r As Node
        Dim mark As Integer

        r = CheckCycle(f, v)
        If r IsNot Nothing Then Return r

        If f.Kind = NK.Num AndAlso f.Val.IsZero Then Return Nm(0)

        If Not HasVar(f, v) Then
            Dim res As Node = Ml(f, Sy(v))
            Say("Integran tidak memuat " & Mv(v) & " (konstanta), sehingga " & IntS(f, v) & " = " & Mt(res))
            Note("Rumus: " & IntS(Sy("k"), v) & " = k" & ChrW(&HB7) & v)
            Return res
        End If

        If f.Kind = NK.Add Then Return RuleSum(f, v)

        If f.Kind = NK.Mul Then
            Dim cons As New List(Of Node)
            Dim vars As New List(Of Node)
            For Each a As Node In f.Args
                If HasVar(a, v) Then vars.Add(a) Else cons.Add(a)
            Next
            If cons.Count > 0 Then Return RuleConst(f, MlL(cons), MlL(vars), v)
        End If

        r = RuleTable(f, v)
        If r IsNot Nothing Then Return r

        mark = Steps.Count
        r = RuleSpecial(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        mark = Steps.Count
        r = RuleSeries(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        mark = Steps.Count
        r = RuleSqrtQuad(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        mark = Steps.Count
        r = RuleTan(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        mark = Steps.Count
        r = RuleTrig(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        mark = Steps.Count
        r = RuleTrigNeg(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        mark = Steps.Count
        r = RuleSubst(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        mark = Steps.Count
        r = RuleRational(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        mark = Steps.Count
        r = RuleTrigSub(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        mark = Steps.Count
        r = RuleParts(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        mark = Steps.Count
        r = RuleTrigRewrite(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        Dim ex As Node = Expand(f)
        If ex.Key <> f.Key Then
            mark = Steps.Count
            Say("Jabarkan (ekspansi) integran: " & IntS(f, v) & " = " & IntS(ex, v))
            r = Integrate(ex, v)
            If r IsNot Nothing Then Return r
            Rollback(mark)
        End If

        Return Nothing
    End Function

    ' ------------------------------------------------------------ siklus (parsial berulang)
    Private Function CheckCycle(ByVal f As Node, ByVal v As String) As Node
        For i As Integer = frames.Count - 1 To 0 Step -1
            Dim fr As CycFrame = frames(i)
            If fr.Variable <> v Then Continue For
            Dim ratio As Node = Ml(f, Pw(fr.Integrand, Nm(-1)))
            If Not HasVar(ratio, v) Then
                fr.Used = True
                Say("Integral ini sama dengan integral awal (dikali " & Mt(ratio) & "); simpan sebagai " & Mt(fr.Placeholder))
                Return Ml(ratio, fr.Placeholder)
            End If
        Next
        Return Nothing
    End Function

    ' ------------------------------------------------------------ linearitas
    Private Function RuleSum(ByVal f As Node, ByVal v As String) As Node
        Say("Integran berupa jumlah suku-suku, gunakan linearitas: integral dari jumlah = jumlah integral tiap suku")
        Dim pecah As New List(Of String)
        For Each t As Node In f.Args
            pecah.Add(IntS(t, v))
        Next
        Note(IntS(f, v) & " = " & String.Join(" + ", pecah.ToArray()))
        Dim parts As New List(Of Node)
        Dim i As Integer = 0
        For Each t As Node In f.Args
            i += 1
            Say("Suku ke-" & i & ": " & IntS(t, v))
            lvl += 1
            Dim r As Node = Integrate(t, v)
            If r IsNot Nothing Then Say("Hasil suku ke-" & i & " = " & Mt(r))
            lvl -= 1
            If r Is Nothing Then Return Nothing
            parts.Add(r)
        Next
        Dim total As Node = AdL(parts)
        Say("Jumlahkan semua hasil: " & Mt(total))
        Return total
    End Function

    Private Function RuleConst(ByVal f As Node, ByVal k As Node, ByVal g As Node, ByVal v As String) As Node
        Say("Keluarkan faktor konstanta " & Par(k) & ": " & IntS(f, v) & " = " & Par(k) & " " & IntS(g, v))
        Dim r As Node = Integrate(g, v)
        If r Is Nothing Then Return Nothing
        Say("Kalikan kembali dengan konstanta: " & Par(k) & " " & ChrW(&HB7) & " " & Par(r) & " = " & Mt(Ml(k, r)))
        Return Ml(k, r)
    End Function

    ' ------------------------------------------------------------ tabel rumus dasar
    Private Function PowRuleText(ByVal v As String) As String
        Dim x As Node = Sy(v)
        Dim nn As Node = Sy("n")
        Dim n1 As Node = Ad(nn, Nm(1))
        Return "Aturan pangkat (" & IntS(Pw(x, nn), v) & " = " & Mt(Dv(Pw(x, n1), n1)) & ", " & Mv("n") & " " & ChrW(&H2260) & " " & Mt(Nm(-1)) & "): "
    End Function

    Private Function RuleTable(ByVal f As Node, ByVal v As String) As Node
        Dim x As Node = Sy(v)
        Dim res As Node = Nothing
        Dim rule As String = "Rumus dasar: "
        If f.Kind = NK.Sym AndAlso f.Name = v Then
            res = Ml(Qn(1, 2), Pw(x, Nm(2)))
            rule = PowRuleText(v)
        ElseIf f.Kind = NK.Pow AndAlso f.Args(0).Kind = NK.Sym AndAlso f.Args(0).Name = v AndAlso f.Args(1).Kind = NK.Num Then
            Dim e As Node = f.Args(1)
            If e.Val.N = -1 AndAlso e.Val.D = 1 Then
                res = Fx("ln", Fx("abs", x))
            Else
                res = Dv(Pw(x, Ad(e, Nm(1))), Ad(e, Nm(1)))
                rule = PowRuleText(v)
            End If
        ElseIf f.Kind = NK.Pow AndAlso Not HasVar(f.Args(0), v) AndAlso f.Args(1).Kind = NK.Sym AndAlso f.Args(1).Name = v Then
            If f.Args(0).Kind = NK.Cst AndAlso f.Args(0).Name = "e" Then
                res = f
            Else
                res = Dv(f, Fx("ln", f.Args(0)))
                Dim an As Node = Sy("a")
                rule = "Rumus eksponen (" & IntS(Pw(an, x), v) & " = " & Mt(Dv(Pw(an, x), Fx("ln", an))) & "): "
            End If
        Else
            res = TableLookup(f, x)
        End If
        If res Is Nothing Then Return Nothing
        Say(rule & IntS(f, v) & " = " & Mt(res))
        If f.Kind = NK.Sym AndAlso f.Name = v Then
            Note("Di sini n = 1, sehingga n + 1 = 2")
        ElseIf f.Kind = NK.Pow AndAlso f.Args(1).Kind = NK.Num AndAlso f.Args(0).Key = x.Key Then
            If f.Args(1).Val.N = -1 AndAlso f.Args(1).Val.D = 1 Then
                Note("Pangkat -1 adalah pengecualian aturan pangkat (penyebutnya akan 0), jadi hasilnya logaritma")
            Else
                Dim np As Node = Ad(f.Args(1), Nm(1))
                Note("Di sini n = " & Mt(f.Args(1)) & ", sehingga n + 1 = " & Mt(np) & ": naikkan pangkat menjadi " & Mt(np) & " lalu bagi dengan " & Mt(np))
            End If
        End If
        Dim cek As Node = Tidy(Deriv(res, v))
        If cek.Key = f.Key Then Note("Cek: turunan dari " & Mt(res) & " adalah " & Mt(cek))
        Return res
    End Function

    Private Function TableLookup(ByVal f As Node, ByVal x As Node) As Node
        If f.Kind <> NK.Fn AndAlso f.Kind <> NK.Pow AndAlso f.Kind <> NK.Mul Then Return Nothing
        Dim k As String = f.Key
        Dim sinx As Node = Fx("sin", x)
        Dim cosx As Node = Fx("cos", x)
        Dim secx As Node = Fx("sec", x)
        Dim cscx As Node = Fx("csc", x)
        Dim tanx As Node = Fx("tan", x)
        Dim cotx As Node = Fx("cot", x)
        If k = sinx.Key Then Return Ng(cosx)
        If k = cosx.Key Then Return sinx
        If k = tanx.Key Then Return Ng(Fx("ln", Fx("abs", cosx)))
        If k = cotx.Key Then Return Fx("ln", Fx("abs", sinx))
        If k = secx.Key Then Return Fx("ln", Fx("abs", Ad(secx, tanx)))
        If k = cscx.Key Then Return Ng(Fx("ln", Fx("abs", Ad(cscx, cotx))))
        If k = Pw(secx, Nm(2)).Key Then Return tanx
        If k = Pw(cscx, Nm(2)).Key Then Return Ng(cotx)
        If k = Pw(cosx, Nm(-2)).Key Then Return tanx
        If k = Pw(sinx, Nm(-2)).Key Then Return Ng(cotx)
        If k = Ml(secx, tanx).Key Then Return secx
        If k = Ml(cscx, cotx).Key Then Return Ng(cscx)
        Dim icos As Node = Pw(cosx, Nm(-1))
        Dim isin As Node = Pw(sinx, Nm(-1))
        If k = icos.Key Then Return Fx("ln", Fx("abs", Ad(icos, Ml(sinx, icos))))
        If k = isin.Key Then Return Ng(Fx("ln", Fx("abs", Ad(isin, Ml(cosx, isin)))))
        If k = Ml(sinx, icos).Key Then Return Ng(Fx("ln", Fx("abs", cosx)))
        If k = Ml(cosx, isin).Key Then Return Fx("ln", Fx("abs", sinx))
        If k = Fx("sinh", x).Key Then Return Fx("cosh", x)
        If k = Fx("cosh", x).Key Then Return Fx("sinh", x)
        If k = Fx("tanh", x).Key Then Return Fx("ln", Fx("cosh", x))
        If k = Pw(Ad(Nm(1), Pw(x, Nm(2))), Nm(-1)).Key Then Return Fx("atan", x)
        If k = Pw(Ad(Nm(1), Ng(Pw(x, Nm(2)))), Qn(-1, 2)).Key Then Return Fx("asin", x)
        Return Nothing
    End Function

    ' 1/sqrt(c - a x^2)  ->  arcsin
    Private Function RuleSqrtQuad(ByVal f As Node, ByVal v As String) As Node
        If f.Kind <> NK.Pow OrElse f.Args(1).Kind <> NK.Num Then Return Nothing
        If Not (f.Args(1).Val.N = -1 AndAlso f.Args(1).Val.D = 2) Then Return Nothing
        Dim p As Poly = Poly.FromNode(f.Args(0), v)
        If p Is Nothing OrElse p.Deg <> 2 Then Return Nothing
        If Not p.Coef(1).IsZero Then Return Nothing
        Dim alpha As Rat = -p.Coef(2)
        Dim c As Rat = p.Coef(0)
        If alpha.Sign <= 0 OrElse c.Sign <= 0 Then Return Nothing
        Dim x As Node = Sy(v)
        Dim res As Node = Ml(Pw(NmR(alpha), Qn(-1, 2)), Fx("asin", Ml(Pw(NmR(alpha / c), Qn(1, 2)), x)))
        Dim sa As Node = Sy("a")
        Dim sc As Node = Sy("c")
        Dim gen As Node = Pw(Ad(sc, Ng(Ml(sa, Pw(x, Nm(2))))), Qn(-1, 2))
        Dim genRes As Node = Ml(Pw(sa, Qn(-1, 2)), Fx("asin", Ml(Pw(Dv(sa, sc), Qn(1, 2)), x)))
        Say("Bentuk umum " & IntS(gen, v) & " = " & Mt(genRes))
        Say("Dengan demikian " & IntS(f, v) & " = " & Mt(res))
        Return res
    End Function

    ' tan^n  ->  tan^(n-2) (sec^2 - 1)
    Private Function RuleTan(ByVal f As Node, ByVal v As String) As Node
        If f.Kind <> NK.Pow OrElse Not IsIntNum(f.Args(1)) Then Return Nothing
        Dim n As Long = f.Args(1).Val.N
        Dim b As Node = f.Args(0)
        If n < 2 OrElse n > 12 OrElse b.Kind <> NK.Fn OrElse b.Name <> "tan" Then Return Nothing
        Dim la As Node = Nothing
        Dim lb As Node = Nothing
        If Not IsLinear(b.Args(0), v, la, lb) Then Return Nothing
        Dim secw As Node = Fx("sec", b.Args(0))
        Dim lower As Node = Pw(b, Nm(n - 2))
        Dim f2 As Node = Ad(Ml(lower, Pw(secw, Nm(2))), Ng(lower))
        Say("Gunakan identitas " & Mf("tan(t)^2") & " = " & Mf("sec(t)^2 - 1") & ": " & Mt(f) & " = " & Mt(Ml(lower, Ad(Pw(secw, Nm(2)), Nm(-1)))))
        Say("Integran menjadi: " & IntS(f2, v))
        Return Integrate(f2, v)
    End Function

    ' ------------------------------------------------------------ pangkat sin/cos
    Private Function RuleTrig(ByVal f As Node, ByVal v As String) As Node
        Dim fac As New List(Of Node)
        If f.Kind = NK.Mul Then fac.AddRange(f.Args) Else fac.Add(f)
        Dim w As Node = Nothing
        Dim m As Integer = 0
        Dim n As Integer = 0
        For Each t As Node In fac
            Dim nm0 As String
            Dim p As Integer = 1
            Dim arg As Node
            If t.Kind = NK.Fn Then
                nm0 = t.Name
                arg = t.Args(0)
            ElseIf t.Kind = NK.Pow AndAlso t.Args(0).Kind = NK.Fn AndAlso IsIntNum(t.Args(1)) AndAlso t.Args(1).Val.N > 0 AndAlso t.Args(1).Val.N <= 12 Then
                nm0 = t.Args(0).Name
                arg = t.Args(0).Args(0)
                p = CInt(t.Args(1).Val.N)
            Else
                Return Nothing
            End If
            If nm0 <> "sin" AndAlso nm0 <> "cos" Then Return Nothing
            If w Is Nothing Then
                w = arg
            ElseIf w.Key <> arg.Key Then
                Return Nothing
            End If
            If nm0 = "sin" Then m += p Else n += p
        Next
        If w Is Nothing OrElse m + n < 2 Then Return Nothing
        Dim la As Node = Nothing
        Dim lb As Node = Nothing
        If Not IsLinear(w, v, la, lb) Then Return Nothing

        Dim sinw As Node = Fx("sin", w)
        Dim cosw As Node = Fx("cos", w)
        Dim f2 As Node
        If (n Mod 2) = 1 Then
            Dim k As Integer = (n - 1) \ 2
            Say("Pangkat cos ganjil: sisihkan satu cos, ubah sisanya memakai " & Mf("cos(t)^2") & " = " & Mf("1 - sin(t)^2"))
            f2 = Ml(Pw(sinw, Nm(m)), Pw(Ad(Nm(1), Ng(Pw(sinw, Nm(2)))), Nm(k)), cosw)
            Note("Satu " & Mt(cosw) & " disisakan sebagai bagian dari diferensial " & Mt(sinw) & "; sisanya " & Mt(Pw(cosw, Nm(2 * k))) & " = " & Mt(Pw(Ad(Nm(1), Ng(Pw(sinw, Nm(2)))), Nm(k))))
            Say("Integran menjadi: " & IntS(f2, v))
            Return Integrate(f2, v)
        ElseIf (m Mod 2) = 1 Then
            Dim k2 As Integer = (m - 1) \ 2
            Say("Pangkat sin ganjil: sisihkan satu sin, ubah sisanya memakai " & Mf("sin(t)^2") & " = " & Mf("1 - cos(t)^2"))
            f2 = Ml(Pw(Ad(Nm(1), Ng(Pw(cosw, Nm(2)))), Nm(k2)), sinw, Pw(cosw, Nm(n)))
            Note("Satu " & Mt(sinw) & " disisakan sebagai bagian dari diferensial " & Mt(cosw) & "; sisanya " & Mt(Pw(sinw, Nm(2 * k2))) & " = " & Mt(Pw(Ad(Nm(1), Ng(Pw(cosw, Nm(2)))), Nm(k2))))
            Say("Integran menjadi: " & IntS(f2, v))
            Return Integrate(f2, v)
        Else
            Say("Kedua pangkat genap: gunakan " & Mf("sin(t)^2") & " = " & Mf("(1 - cos(2*t))/2") & " dan " & Mf("cos(t)^2") & " = " & Mf("(1 + cos(2*t))/2") & ", dengan " & Mv("t") & " = " & Mt(w))
            Dim c2 As Node = Fx("cos", Ml(Nm(2), w))
            Dim sin2 As Node = Ml(Qn(1, 2), Ad(Nm(1), Ng(c2)))
            Dim cos2 As Node = Ml(Qn(1, 2), Ad(Nm(1), c2))
            f2 = Expand(Ml(Pw(sin2, Nm(m \ 2)), Pw(cos2, Nm(n \ 2))))
            If m > 0 Then Note(Mt(Pw(sinw, Nm(2))) & " = " & Mt(sin2))
            If n > 0 Then Note(Mt(Pw(cosw, Nm(2))) & " = " & Mt(cos2))
            Say("Setelah dijabarkan: " & IntS(f2, v))
            Return Integrate(f2, v)
        End If
    End Function

    ' ------------------------------------------------------------ sin/cos berpangkat negatif
    Private Function RuleTrigNeg(ByVal f As Node, ByVal v As String) As Node
        If subCount >= subNames.Count Then Return Nothing
        Dim fac As New List(Of Node)
        If f.Kind = NK.Mul Then fac.AddRange(f.Args) Else fac.Add(f)
        Dim w As Node = Nothing
        Dim m As Integer = 0
        Dim n As Integer = 0
        For Each t As Node In fac
            Dim nm0 As String
            Dim p As Integer = 1
            Dim arg As Node
            If t.Kind = NK.Fn Then
                nm0 = t.Name
                arg = t.Args(0)
            ElseIf t.Kind = NK.Pow AndAlso t.Args(0).Kind = NK.Fn AndAlso IsIntNum(t.Args(1)) AndAlso Math.Abs(t.Args(1).Val.N) <= 12 Then
                nm0 = t.Args(0).Name
                arg = t.Args(0).Args(0)
                p = CInt(t.Args(1).Val.N)
            Else
                Return Nothing
            End If
            If nm0 <> "sin" AndAlso nm0 <> "cos" Then Return Nothing
            If w Is Nothing Then
                w = arg
            ElseIf w.Key <> arg.Key Then
                Return Nothing
            End If
            If nm0 = "sin" Then m += p Else n += p
        Next
        If w Is Nothing OrElse (m >= 0 AndAlso n >= 0) Then Return Nothing
        Dim la As Node = Nothing
        Dim lb As Node = Nothing
        If Not IsLinear(w, v, la, lb) Then Return Nothing

        ' rumus reduksi untuk sec^k dan csc^k (k >= 3)
        If (m = 0 AndAlso n <= -3) OrElse (n = 0 AndAlso m <= -3) Then
            Dim isSec As Boolean = (m = 0)
            Dim k As Integer
            If isSec Then k = -n Else k = -m
            Dim sinw0 As Node = Fx("sin", w)
            Dim cosw0 As Node = Fx("cos", w)
            Dim tt As Node = Sy("t")
            Dim kk As Node = Sy("k")
            Dim fnName As String
            If isSec Then fnName = "sec" Else fnName = "csc"
            Dim pk As Node = Pw(Fx(fnName, tt), kk)
            Dim pk2 As Node = Pw(Fx(fnName, tt), Ad(kk, Nm(-2)))
            Dim redTerm As Node
            If isSec Then redTerm = Ml(pk2, Fx("tan", tt), Dv(Nm(1), Ad(kk, Nm(-1)))) Else redTerm = Ml(Nm(-1), pk2, Fx("cot", tt), Dv(Nm(1), Ad(kk, Nm(-1))))
            Dim redCoef As Node = Dv(Ad(kk, Nm(-2)), Ad(kk, Nm(-1)))
            Say("Gunakan rumus reduksi: " & IntS(pk, "t") & " = " & Mt(redTerm) & " + " & Mt(redCoef) & " " & IntS(pk2, "t"))
            Dim f2 As Node
            Dim term1 As Node
            Dim invK As Node = Dv(Nm(1), Ml(la, Nm(k - 1)))
            If isSec Then
                f2 = Pw(cosw0, Nm(2 - k))
                term1 = Ml(sinw0, Pw(cosw0, Nm(1 - k)), invK)
            Else
                f2 = Pw(sinw0, Nm(2 - k))
                term1 = Ml(Nm(-1), cosw0, Pw(sinw0, Nm(1 - k)), invK)
            End If
            Say("Untuk " & Mv("k") & " = " & k.ToString() & ": suku pertama " & Mt(term1) & ", sisanya " & Mt(NmR(New Rat(k - 2, k - 1))) & " " & IntS(f2, v))
            lvl += 1
            Dim rest As Node = Integrate(f2, v)
            lvl -= 1
            If rest Is Nothing Then Return Nothing
            Dim redRes As Node = Ad(term1, Ml(NmR(New Rat(k - 2, k - 1)), rest))
            Say("Hasil: " & Mt(redRes))
            Return redRes
        End If

        ' sin^genap * cos^negatif  (atau sebaliknya): ubah memakai sin^2 = 1 - cos^2
        If (n < 0 AndAlso m > 0 AndAlso (m Mod 2) = 0) OrElse (m < 0 AndAlso n > 0 AndAlso (n Mod 2) = 0) Then
            Dim f3 As Node
            Dim sinw1 As Node = Fx("sin", w)
            Dim cosw1 As Node = Fx("cos", w)
            If n < 0 Then
                Say("Pangkat sin genap dan cos negatif: ubah " & Mt(Pw(sinw1, Nm(2))) & " = " & Mt(Ad(Nm(1), Ng(Pw(cosw1, Nm(2))))) & ", lalu jabarkan")
                f3 = Expand(Ml(Pw(Ad(Nm(1), Ng(Pw(cosw1, Nm(2)))), Nm(m \ 2)), Pw(cosw1, Nm(n))))
            Else
                Say("Pangkat cos genap dan sin negatif: ubah " & Mt(Pw(cosw1, Nm(2))) & " = " & Mt(Ad(Nm(1), Ng(Pw(sinw1, Nm(2))))) & ", lalu jabarkan")
                f3 = Expand(Ml(Pw(Ad(Nm(1), Ng(Pw(sinw1, Nm(2)))), Nm(n \ 2)), Pw(sinw1, Nm(m))))
            End If
            Say("Integran menjadi: " & IntS(f3, v))
            Return Integrate(f3, v)
        End If

        Dim wn As String = subNames(subCount)
        Dim u As Node = Sy(wn)
        Dim total As Integer = m + n
        Dim invA As Node = Dv(Nm(1), la)
        Dim g As Node
        Dim back As Node
        If (total Mod 2) = 0 Then
            g = Ml(Pw(u, Nm(m)), Pw(Ad(Nm(1), Pw(u, Nm(2))), Nm((-total) \ 2 - 1)), invA)
            back = Fx("tan", w)
            Say("Jumlah pangkat sin dan cos genap: gunakan " & Mv(wn) & " = " & Mt(back) & ", sehingga " & Mt(Fx("sin", w)) & " = " & Mt(Dv(u, Pw(Ad(Nm(1), Pw(u, Nm(2))), Qn(1, 2)))) & ", " & Mt(Fx("cos", w)) & " = " & Mt(Pw(Ad(Nm(1), Pw(u, Nm(2))), Qn(-1, 2))) & ", dan " & Mt(Sy("d" & wn)) & " = " & Mt(Dv(Nm(1), Ad(Nm(1), Pw(u, Nm(2))))) & " d" & Mv("w"))
        ElseIf (m Mod 2) <> 0 Then
            g = Ml(Nm(-1), Pw(Ad(Nm(1), Ng(Pw(u, Nm(2)))), Nm((m - 1) \ 2)), Pw(u, Nm(n)), invA)
            back = Fx("cos", w)
            Say("Pangkat sin ganjil: gunakan " & Mv(wn) & " = " & Mt(back) & ", " & Mt(Sy("d" & wn)) & " = " & Mt(Ng(Fx("sin", w))) & " d" & Mv("w") & ", dan " & Mt(Pw(Fx("sin", w), Nm(2))) & " = " & Mt(Ad(Nm(1), Ng(Pw(u, Nm(2))))))
        Else
            g = Ml(Pw(u, Nm(m)), Pw(Ad(Nm(1), Ng(Pw(u, Nm(2)))), Nm((n - 1) \ 2)), invA)
            back = Fx("sin", w)
            Say("Pangkat cos ganjil: gunakan " & Mv(wn) & " = " & Mt(back) & ", " & Mt(Sy("d" & wn)) & " = " & Mt(Fx("cos", w)) & " d" & Mv("w") & ", dan " & Mt(Pw(Fx("cos", w), Nm(2))) & " = " & Mt(Ad(Nm(1), Ng(Pw(u, Nm(2))))))
        End If
        Say("Integral menjadi: " & IntS(g, wn))
        subCount += 1
        lvl += 1
        Dim inner As Node = Integrate(g, wn)
        lvl -= 1
        subCount -= 1
        If inner Is Nothing Then Return Nothing
        Dim res As Node = Subst(inner, u, back)
        Say("Substitusi balik " & Mv(wn) & " = " & Mt(back) & ": " & Mt(res))
        Return res
    End Function

    ' ------------------------------------------------------------ tan/sec/cot/csc -> sin/cos
    Private Function FindTrigArg(ByVal n As Node, ByVal v As String) As Node
        If n.Args Is Nothing Then Return Nothing
        If n.Kind = NK.Fn AndAlso (n.Name = "tan" OrElse n.Name = "sec" OrElse n.Name = "cot" OrElse n.Name = "csc") AndAlso HasVar(n.Args(0), v) Then Return n.Args(0)
        For Each a As Node In n.Args
            Dim r As Node = FindTrigArg(a, v)
            If r IsNot Nothing Then Return r
        Next
        Return Nothing
    End Function

    Private Function RuleTrigRewrite(ByVal f As Node, ByVal v As String) As Node
        Dim w As Node = FindTrigArg(f, v)
        If w Is Nothing Then Return Nothing
        Dim f2 As Node = RewriteTrig(f, w)
        If f2.Key = f.Key Then Return Nothing
        Say("Tulis ulang tan, sec, cot, csc dalam sin dan cos: " & IntS(f, v) & " = " & IntS(f2, v))
        Return Integrate(f2, v)
    End Function

    ' ------------------------------------------------------------ fungsi khusus (tidak elementer)
    Private Function SpecDef(ByVal name As String) As String
        Dim z As Node = Sy("z")
        Dim t As Node = Sy("t")
        Dim eN As Node = Cs("e")
        Dim piN As Node = Cs("pi")
        Dim inf As Node = Sy(ChrW(&H221E))
        Dim lhs As String = Mt(Fx(name, z))
        Select Case name
            Case "erf"
                Return lhs & " = " & Mt(Ml(Nm(2), Pw(piN, Qn(-1, 2)), IntD(Pw(eN, Ng(Pw(t, Nm(2)))), "t", Nm(0), z)))
            Case "erfi"
                Return lhs & " = " & Mt(Ml(Nm(2), Pw(piN, Qn(-1, 2)), IntD(Pw(eN, Pw(t, Nm(2))), "t", Nm(0), z)))
            Case "fresnelS"
                Return lhs & " = " & Mt(IntD(Fx("sin", Ml(Qn(1, 2), piN, Pw(t, Nm(2)))), "t", Nm(0), z))
            Case "fresnelC"
                Return lhs & " = " & Mt(IntD(Fx("cos", Ml(Qn(1, 2), piN, Pw(t, Nm(2)))), "t", Nm(0), z))
            Case "Si"
                Return lhs & " = " & Mt(IntD(Dv(Fx("sin", t), t), "t", Nm(0), z))
            Case "Ci"
                Return lhs & " = " & Mt(Ml(Nm(-1), IntD(Dv(Fx("cos", t), t), "t", z, inf)))
            Case "Ei"
                Return lhs & " = " & Mt(IntD(Dv(Pw(eN, t), t), "t", Ml(Nm(-1), inf), z)) & " (nilai utama Cauchy)"
            Case "li"
                Return lhs & " = " & Mt(IntD(Pw(Fx("ln", t), Nm(-1)), "t", Nm(0), z)) & " (nilai utama Cauchy)"
        End Select
        Return ""
    End Function

    Private Function SpecialResult(ByVal f As Node, ByVal v As String, ByRef fname As String) As Node
        Dim x As Node = Sy(v)
        Dim eN As Node = Cs("e")
        Dim piN As Node = Cs("pi")
        Dim half As Node = Qn(1, 2)

        ' 1. e^(a x^2 + b x + c)  ->  erf / erfi
        If f.Kind = NK.Pow AndAlso f.Args(0).Kind = NK.Cst AndAlso f.Args(0).Name = "e" Then
            Dim p As Poly = Poly.FromNode(f.Args(1), v)
            If p IsNot Nothing AndAlso p.Deg = 2 Then
                Dim a As Rat = p.Coef(2)
                Dim hh As Rat = -p.Coef(1) / (New Rat(2, 1) * a)
                Dim kk As Rat = p.Coef(0) - a * hh * hh
                Dim absA As Rat = a
                If a.Sign < 0 Then absA = -a
                Dim sq As Node = Pw(NmR(absA), half)
                Dim arg As Node = Ml(sq, Subt(x, NmR(hh)))
                Dim pre As Node = Ml(Pw(eN, NmR(kk)), Pw(piN, half), Pw(Ml(Nm(2), sq), Nm(-1)))
                If a.Sign < 0 Then
                    fname = "erf"
                    Return Ml(pre, Fx("erf", arg))
                End If
                fname = "erfi"
                Return Ml(pre, Fx("erfi", arg))
            End If
        End If

        ' 2. sin / cos (a x^2 + c)  ->  integral Fresnel
        If f.Kind = NK.Fn AndAlso (f.Name = "sin" OrElse f.Name = "cos") Then
            Dim p2 As Poly = Poly.FromNode(f.Args(0), v)
            If p2 IsNot Nothing AndAlso p2.Deg = 2 AndAlso p2.Coef(1).IsZero Then
                Dim a2 As Rat = p2.Coef(2)
                Dim c0 As Rat = p2.Coef(0)
                Dim absA2 As Rat = a2
                If a2.Sign < 0 Then absA2 = -a2
                Dim sgn As Node = Nm(1)
                If a2.Sign < 0 Then sgn = Nm(-1)
                Dim pre2 As Node = Pw(Ml(piN, Pw(Ml(Nm(2), NmR(absA2)), Nm(-1))), half)
                Dim sc As Node = Pw(Ml(Nm(2), NmR(absA2), Pw(piN, Nm(-1))), half)
                Dim fs As Node = Ml(pre2, Fx("fresnelS", Ml(x, sc)))
                Dim fc As Node = Ml(pre2, Fx("fresnelC", Ml(x, sc)))
                Dim cosc As Node = Fx("cos", NmR(c0))
                Dim sinc As Node = Fx("sin", NmR(c0))
                fname = "fresnelS"
                If f.Name = "sin" Then
                    ' sin(a x^2 + c) = sgn sin(|a| x^2) cos c + cos(|a| x^2) sin c
                    Return Ad(Ml(sgn, cosc, fs), Ml(sinc, fc))
                End If
                ' cos(a x^2 + c) = cos(|a| x^2) cos c - sgn sin(|a| x^2) sin c
                Return Ad(Ml(cosc, fc), Ng(Ml(sgn, sinc, fs)))
            End If
        End If

        ' 3. sin(a x)/x, cos(a x)/x, e^(a x)/x^n
        If f.Kind = NK.Mul AndAlso f.Args.Count = 2 Then
            Dim g As Node = Nothing
            Dim pw1 As Node = Nothing
            For Each t As Node In f.Args
                If t.Kind = NK.Pow AndAlso t.Args(0).Kind = NK.Sym AndAlso t.Args(0).Name = v AndAlso t.Args(1).Kind = NK.Num AndAlso t.Args(1).Val.IsInt AndAlso t.Args(1).Val.N <= -1 Then
                    pw1 = t
                Else
                    g = t
                End If
            Next
            If g IsNot Nothing AndAlso pw1 IsNot Nothing Then
                Dim nn As Integer = CInt(-pw1.Args(1).Val.N)
                Dim la As Node = Nothing
                Dim lb As Node = Nothing
                If nn = 1 AndAlso g.Kind = NK.Fn AndAlso (g.Name = "sin" OrElse g.Name = "cos") AndAlso IsLinear(g.Args(0), v, la, lb) AndAlso lb.Kind = NK.Num AndAlso lb.Val.IsZero Then
                    If g.Name = "sin" Then
                        fname = "Si"
                        Return Fx("Si", Ml(la, x))
                    End If
                    fname = "Ci"
                    Return Fx("Ci", Ml(la, x))
                End If
                If g.Kind = NK.Pow AndAlso g.Args(0).Kind = NK.Cst AndAlso g.Args(0).Name = "e" AndAlso IsLinear(g.Args(1), v, la, lb) AndAlso lb.Kind = NK.Num AndAlso lb.Val.IsZero Then
                    If nn = 1 Then
                        fname = "Ei"
                        Return Fx("Ei", Ml(la, x))
                    End If
                    ' reduksi: integral e^(ax) x^(-n) dx
                    fname = "reduce"
                    Return g
                End If
            End If
        End If

        ' 4. 1/ln(x)  ->  li(x)
        If f.Kind = NK.Pow AndAlso f.Args(0).Kind = NK.Fn AndAlso f.Args(0).Name = "ln" AndAlso f.Args(0).Args(0).Kind = NK.Sym AndAlso f.Args(0).Args(0).Name = v AndAlso f.Args(1).Kind = NK.Num AndAlso f.Args(1).Val.N = -1 AndAlso f.Args(1).Val.D = 1 Then
            fname = "li"
            Return Fx("li", x)
        End If
        Return Nothing
    End Function

    Private Function RuleSpecial(ByVal f As Node, ByVal v As String) As Node
        Dim fname As String = Nothing
        Dim res As Node = SpecialResult(f, v, fname)
        If res Is Nothing Then Return Nothing
        Dim x As Node = Sy(v)
        If fname = "reduce" Then
            ' f = e^(a x) * x^(-n), n >= 2  ->  integral parsial
            Dim eAx As Node = res
            Dim nn As Integer = 0
            For Each t As Node In f.Args
                If t.Kind = NK.Pow AndAlso t.Args(0).Kind = NK.Sym Then nn = CInt(-t.Args(1).Val.N)
            Next
            Dim la As Node = Nothing
            Dim lb As Node = Nothing
            IsLinear(eAx.Args(1), v, la, lb)
            Dim lower As Node = Ml(eAx, Pw(x, Nm(1 - nn)))
            Say("Tidak ada bentuk elementer, gunakan integral parsial dengan " & Mv("u") & " = " & Mt(Pw(x, Nm(-nn))) & " dan " & Mt(Sy("dv")) & " = " & Mt(eAx) & " d" & Mv(v))
            Say("Diperoleh: " & IntS(f, v) & " = " & Mt(Ml(Nm(-1), eAx, Pw(x, Nm(1 - nn)), Dv(Nm(1), Nm(nn - 1)))) & " + " & Mt(Ml(Dv(la, Nm(nn - 1)))) & " " & IntS(lower, v))
            lvl += 1
            Dim inner As Node = Integrate(lower, v)
            lvl -= 1
            If inner Is Nothing Then Return Nothing
            Dim total As Node = Ad(Ml(Nm(-1), eAx, Pw(x, Nm(1 - nn)), Dv(Nm(1), Nm(nn - 1))), Ml(Dv(la, Nm(nn - 1)), inner))
            Say("Hasil: " & Mt(total))
            Return total
        End If
        Say("Integral ini tidak memiliki antiturunan elementer; hasilnya dinyatakan dengan fungsi khusus:")
        Say("Definisi: " & SpecDef(fname))
        Say("Hasil: " & IntS(f, v) & " = " & Mt(res))
        Return res
    End Function

    ' ------------------------------------------------------------ deret Maclaurin -> fungsi hipergeometrik
    Private Function PowerTerm(ByVal arg As Node, ByVal v As String, ByRef a As Rat, ByRef n As Integer) As Boolean
        Dim b As Node = arg
        a = Rat.One
        If arg.Kind = NK.Mul AndAlso arg.Args.Count = 2 AndAlso arg.Args(0).Kind = NK.Num Then
            a = arg.Args(0).Val
            b = arg.Args(1)
        End If
        If b.Kind = NK.Pow AndAlso b.Args(0).Kind = NK.Sym AndAlso b.Args(0).Name = v AndAlso IsIntNum(b.Args(1)) AndAlso b.Args(1).Val.N >= 2 AndAlso b.Args(1).Val.N <= 12 Then
            n = CInt(b.Args(1).Val.N)
            Return True
        End If
        Return False
    End Function

    Private Function SeriesText(ByVal terms As List(Of Node)) As String
        Dim sb As New System.Text.StringBuilder()
        For i As Integer = 0 To terms.Count - 1
            Dim t As Node = terms(i)
            If i = 0 Then
                sb.Append(Mt(t))
            ElseIf LeadNeg(t) Then
                sb.Append(" - ").Append(Mt(Ng(t)))
            Else
                sb.Append(" + ").Append(Mt(t))
            End If
        Next
        sb.Append(" + " & ChrW(&H2026))
        Return sb.ToString()
    End Function

    Private Function RuleSeries(ByVal f As Node, ByVal v As String) As Node
        Dim a As Rat = Rat.One
        Dim n As Integer = 0
        Dim kind As Integer
        Dim mp As Integer = 0
        Dim g As Node = f
        If f.Kind = NK.Mul AndAlso f.Args.Count = 2 Then
            For i As Integer = 0 To 1
                Dim t As Node = f.Args(i)
                If t.Kind = NK.Sym AndAlso t.Name = v Then
                    mp = 1
                    g = f.Args(1 - i)
                End If
                If t.Kind = NK.Pow AndAlso t.Args(0).Kind = NK.Sym AndAlso t.Args(0).Name = v AndAlso IsIntNum(t.Args(1)) AndAlso t.Args(1).Val.N >= 1 AndAlso t.Args(1).Val.N <= 12 Then
                    mp = CInt(t.Args(1).Val.N)
                    g = f.Args(1 - i)
                End If
            Next
        End If
        If g.Kind = NK.Fn AndAlso (g.Name = "sin" OrElse g.Name = "cos") AndAlso PowerTerm(g.Args(0), v, a, n) Then
            If g.Name = "sin" Then kind = 1 Else kind = 2
        ElseIf g.Kind = NK.Pow AndAlso g.Args(0).Kind = NK.Cst AndAlso g.Args(0).Name = "e" AndAlso PowerTerm(g.Args(1), v, a, n) Then
            kind = 3
        Else
            Return Nothing
        End If
        ' bila (m+1) kelipatan n, integralnya elementer (substitusi + parsial)
        If ((mp + 1) Mod n) = 0 Then Return Nothing
        Dim x As Node = Sy(v)
        Dim tt As Node = Sy("t")
        Dim arg As Node = g.Args(0)
        If kind = 3 Then arg = g.Args(1)

        ' deret Maclaurin fungsi dasarnya
        Dim baseSeries As List(Of Node) = New List(Of Node)
        Dim baseFn As Node
        If kind = 1 Then
            baseFn = Fx("sin", tt)
            baseSeries.Add(tt)
            baseSeries.Add(Ml(Qn(-1, 6), Pw(tt, Nm(3))))
            baseSeries.Add(Ml(Qn(1, 120), Pw(tt, Nm(5))))
        ElseIf kind = 2 Then
            baseFn = Fx("cos", tt)
            baseSeries.Add(Nm(1))
            baseSeries.Add(Ml(Qn(-1, 2), Pw(tt, Nm(2))))
            baseSeries.Add(Ml(Qn(1, 24), Pw(tt, Nm(4))))
        Else
            baseFn = Pw(Cs("e"), tt)
            baseSeries.Add(Nm(1))
            baseSeries.Add(tt)
            baseSeries.Add(Ml(Qn(1, 2), Pw(tt, Nm(2))))
            baseSeries.Add(Ml(Qn(1, 6), Pw(tt, Nm(3))))
        End If

        ' tiga suku pertama deret integran dan deret integralnya
        Dim ser As New List(Of Node)
        Dim integ As New List(Of Node)
        For k As Integer = 0 To 2
            Dim coef As Rat
            Dim pwr As Integer
            Dim sg As Integer = 1
            If (k Mod 2) = 1 Then sg = -1
            Dim fact As Long = 1
            Select Case kind
                Case 1
                    pwr = n * (2 * k + 1) + mp
                    For j As Integer = 2 To 2 * k + 1
                        fact *= j
                    Next
                    coef = New Rat(sg, fact) * a.IPow(2 * k + 1)
                Case 2
                    pwr = 2 * n * k + mp
                    For j As Integer = 2 To 2 * k
                        fact *= j
                    Next
                    coef = New Rat(sg, fact) * a.IPow(2 * k)
                Case Else
                    pwr = n * k + mp
                    For j As Integer = 2 To k
                        fact *= j
                    Next
                    coef = New Rat(1, fact) * a.IPow(k)
            End Select
            ser.Add(Ml(NmR(coef), Pw(x, Nm(pwr))))
            integ.Add(Ml(NmR(coef / New Rat(pwr + 1, 1)), Pw(x, Nm(pwr + 1))))
        Next

        ' bentuk tertutup (hipergeometrik)
        Dim res As Node
        Dim two As New Rat(2, 1)
        Dim nR As New Rat(n, 1)
        Dim m1 As Rat = New Rat(mp + 1, 1)
        If kind = 3 Then
            Dim zE As Node = Ml(NmR(a), Pw(x, Nm(n)))
            Dim c1 As Rat = m1 / nR
            Dim args1 As New List(Of Node)
            args1.Add(NmR(c1))
            args1.Add(NmR(c1 + Rat.One))
            args1.Add(zE)
            res = Ml(Pw(x, Nm(mp + 1)), NmR(Rat.One / m1), HypN(1, 1, args1))
        Else
            Dim zS As Node = Ml(NmR(-(a * a) / New Rat(4, 1)), Pw(x, Nm(2 * n)))
            Dim args2 As New List(Of Node)
            If kind = 1 Then
                Dim nn1 As Integer = n + mp + 1
                Dim c As Rat = New Rat(nn1, 1) / (two * nR)
                args2.Add(NmR(c))
                args2.Add(Qn(3, 2))
                args2.Add(NmR(c + Rat.One))
                args2.Add(zS)
                res = Ml(NmR(a), Pw(x, Nm(nn1)), Qn(1, nn1), HypN(1, 2, args2))
            Else
                Dim c2 As Rat = m1 / (two * nR)
                args2.Add(NmR(c2))
                args2.Add(Qn(1, 2))
                args2.Add(NmR(c2 + Rat.One))
                args2.Add(zS)
                res = Ml(Pw(x, Nm(mp + 1)), NmR(Rat.One / m1), HypN(1, 2, args2))
            End If
        End If

        Dim dots As String = ChrW(&H2026)
        Say("Integran " & Mt(f) & " tidak memiliki antiturunan elementer. Gunakan deret Maclaurin " & Mt(baseFn) & " = " & SeriesText(baseSeries) & ", lalu ganti " & Mv("t") & " = " & Mt(arg))
        Say("Deret integran: " & Mt(f) & " = " & SeriesText(ser))
        Say("Integralkan suku demi suku: " & IntS(f, v) & " = " & SeriesText(integ))
        Say("Deret ini adalah fungsi hipergeometrik, sehingga " & IntS(f, v) & " = " & Mt(res))
        Say("Definisi: pFq(a1..ap; b1..bq; z) = jumlah untuk k = 0, 1, 2, ... dari [(a1)k...(ap)k / ((b1)k...(bq)k)] z^k / k!, dengan (a)k = a(a+1)...(a+k-1)")
        Return res
    End Function

    ' ------------------------------------------------------------ substitusi trigonometri
    Private Function FindQuad(ByVal n As Node, ByVal v As String) As Node
        If n.Args Is Nothing Then Return Nothing
        If n.Kind = NK.Pow AndAlso n.Args(0).Kind = NK.Add AndAlso n.Args(1).Kind = NK.Num Then
            Dim e As Rat = n.Args(1).Val
            If e.D = 2 OrElse (e.IsInt AndAlso e.N <= -2) Then
                Dim p As Poly = Poly.FromNode(n.Args(0), v)
                If p IsNot Nothing AndAlso p.Deg = 2 Then Return n.Args(0)
            End If
        End If
        For Each a As Node In n.Args
            Dim r As Node = FindQuad(a, v)
            If r IsNot Nothing Then Return r
        Next
        Return Nothing
    End Function

    Private Function ReplaceQ(ByVal n As Node, ByVal qKey As String, ByVal absA As Rat, ByVal root As Node) As Node
        Select Case n.Kind
            Case NK.Add
                Dim l As New List(Of Node)
                For Each t As Node In n.Args
                    l.Add(ReplaceQ(t, qKey, absA, root))
                Next
                Return AdL(l)
            Case NK.Mul
                Dim l2 As New List(Of Node)
                For Each t As Node In n.Args
                    l2.Add(ReplaceQ(t, qKey, absA, root))
                Next
                Return MlL(l2)
            Case NK.Pow
                If n.Args(0).Key = qKey AndAlso n.Args(1).Kind = NK.Num Then
                    Dim e As Rat = n.Args(1).Val
                    Dim twoE As Rat = e * New Rat(2, 1)
                    Return Ml(Pw(NmR(absA), NmR(e)), Pw(root, NmR(twoE)))
                End If
                Return Pw(ReplaceQ(n.Args(0), qKey, absA, root), ReplaceQ(n.Args(1), qKey, absA, root))
            Case NK.Fn
                Return Fx(n.Name, ReplaceQ(n.Args(0), qKey, absA, root))
            Case Else
                Return n
        End Select
    End Function

    Private Function TrigOk(ByVal n As Node, ByVal th As Node, ByVal v As String) As Boolean
        Select Case n.Kind
            Case NK.Num, NK.Cst
                Return True
            Case NK.Sym
                Return n.Name <> v AndAlso n.Key <> th.Key
            Case NK.Fn
                Return (n.Name = "sin" OrElse n.Name = "cos") AndAlso n.Args(0).Key = th.Key
            Case NK.Pow
                Dim b As Node = n.Args(0)
                If b.Kind = NK.Num AndAlso n.Args(1).Kind = NK.Num Then Return True
                If b.Kind = NK.Fn AndAlso n.Args(1).Kind = NK.Num AndAlso n.Args(1).Val.IsInt Then Return TrigOk(b, th, v)
                Return False
            Case Else
                For Each t As Node In n.Args
                    If Not TrigOk(t, th, v) Then Return False
                Next
                Return True
        End Select
    End Function

    Private Function MultiAngle(ByVal name As String, ByVal k As Integer, ByVal th As Node) As Node
        Dim s1 As Node = Fx("sin", th)
        Dim c1 As Node = Fx("cos", th)
        Dim sk As Node = s1
        Dim ck As Node = c1
        For j As Integer = 1 To k - 1
            Dim sNew As Node = Expand(Ad(Ml(s1, ck), Ml(c1, sk)))
            Dim cNew As Node = Expand(Ad(Ml(c1, ck), Ng(Ml(s1, sk))))
            sk = sNew
            ck = cNew
        Next
        If name = "sin" Then Return sk
        Return ck
    End Function

    Private Function RewriteTrig(ByVal n As Node, ByVal th As Node) As Node
        Select Case n.Kind
            Case NK.Add
                Dim l As New List(Of Node)
                For Each t As Node In n.Args
                    l.Add(RewriteTrig(t, th))
                Next
                Return AdL(l)
            Case NK.Mul
                Dim l2 As New List(Of Node)
                For Each t As Node In n.Args
                    l2.Add(RewriteTrig(t, th))
                Next
                Return MlL(l2)
            Case NK.Pow
                Return Pw(RewriteTrig(n.Args(0), th), RewriteTrig(n.Args(1), th))
            Case NK.Fn
                Dim a As Node = n.Args(0)
                If a.Key = th.Key Then
                    Select Case n.Name
                        Case "tan" : Return Ml(Fx("sin", th), Pw(Fx("cos", th), Nm(-1)))
                        Case "sec" : Return Pw(Fx("cos", th), Nm(-1))
                        Case "csc" : Return Pw(Fx("sin", th), Nm(-1))
                        Case "cot" : Return Ml(Fx("cos", th), Pw(Fx("sin", th), Nm(-1)))
                    End Select
                    Return n
                End If
                If (n.Name = "sin" OrElse n.Name = "cos") AndAlso a.Kind = NK.Mul AndAlso a.Args.Count = 2 AndAlso a.Args(0).Kind = NK.Num AndAlso a.Args(0).Val.IsInt AndAlso a.Args(1).Key = th.Key AndAlso a.Args(0).Val.N >= 2 AndAlso a.Args(0).Val.N <= 8 Then
                    Return MultiAngle(n.Name, CInt(a.Args(0).Val.N), th)
                End If
                Return Fx(n.Name, RewriteTrig(a, th))
            Case Else
                Return n
        End Select
    End Function

    Private Function RuleTrigSub(ByVal f As Node, ByVal v As String) As Node
        Dim qNode As Node = FindQuad(f, v)
        If qNode Is Nothing Then Return Nothing
        Dim qp As Poly = Poly.FromNode(qNode, v)
        Dim a As Rat = qp.Coef(2)
        Dim b As Rat = qp.Coef(1)
        Dim c As Rat = qp.Coef(0)
        Dim hh As Rat = b / (New Rat(2, 1) * a)
        Dim kk As Rat = c - a * hh * hh
        Dim absA As Rat = a
        If a.Sign < 0 Then absA = -a
        Dim mode As Integer      ' 1 sin, 2 tan, 3 sec
        Dim m2 As Rat
        If a.Sign < 0 Then
            If kk.Sign <= 0 Then Return Nothing
            mode = 1
            m2 = kk / absA
        Else
            Dim d As Rat = kk / a
            If d.IsZero Then Return Nothing
            If d.Sign > 0 Then
                mode = 2
                m2 = d
            Else
                mode = 3
                m2 = -d
            End If
        End If
        Dim x As Node = Sy(v)
        Dim th As String = ChrW(&H3B8)
        Dim thN As Node = Sy(th)
        Dim sinT As Node = Fx("sin", thN)
        Dim cosT As Node = Fx("cos", thN)
        Dim uN As Node = Ad(x, NmR(hh))
        Dim mN As Node = Pw(NmR(m2), Qn(1, 2))
        Dim pNode As Node
        Dim root As Node
        Dim xOfT As Node
        Dim dX As Node
        Dim sBack As Node
        Dim cBack As Node
        Dim thBack As Node
        Dim modeTxt As String
        Dim sq As Node
        Select Case mode
            Case 1
                pNode = Ad(NmR(m2), Ng(Pw(uN, Nm(2))))
                sq = Pw(pNode, Qn(1, 2))
                root = Ml(mN, cosT)
                xOfT = Ml(mN, sinT)
                dX = Ml(mN, cosT)
                sBack = Dv(uN, mN)
                cBack = Dv(sq, mN)
                thBack = Fx("asin", Dv(uN, mN))
                modeTxt = "bentuk " & Mf("m^2 - u^2")
            Case 2
                pNode = Ad(Pw(uN, Nm(2)), NmR(m2))
                sq = Pw(pNode, Qn(1, 2))
                root = Ml(mN, Pw(cosT, Nm(-1)))
                xOfT = Ml(mN, sinT, Pw(cosT, Nm(-1)))
                dX = Ml(mN, Pw(cosT, Nm(-2)))
                sBack = Dv(uN, sq)
                cBack = Dv(mN, sq)
                thBack = Fx("atan", Dv(uN, mN))
                modeTxt = "bentuk " & Mf("u^2 + m^2")
            Case Else
                pNode = Ad(Pw(uN, Nm(2)), NmR(-m2))
                sq = Pw(pNode, Qn(1, 2))
                root = Ml(mN, sinT, Pw(cosT, Nm(-1)))
                xOfT = Ml(mN, Pw(cosT, Nm(-1)))
                dX = Ml(mN, sinT, Pw(cosT, Nm(-2)))
                sBack = Dv(sq, uN)
                cBack = Dv(mN, uN)
                thBack = Fx("acos", Dv(mN, uN))
                modeTxt = "bentuk " & Mf("u^2 - m^2")
        End Select

        Dim g0 As Node = ReplaceQ(f, qNode.Key, absA, root)
        Dim g1 As Node = Subst(g0, x, Subt(xOfT, NmR(hh)))
        Dim g2 As Node = Expand(Ml(g1, dX))
        If HasVar(g2, v) OrElse Not TrigOk(g2, thN, v) Then Return Nothing

        If hh.IsZero Then
            Say("Pada " & Mt(qNode) & " berlaku " & Mv("u") & " = " & Mt(x))
        Else
            Say("Lengkapi kuadrat: " & Mt(qNode) & " = " & Mt(Ad(NmR(kk), Ml(NmR(a), Pw(uN, Nm(2))))) & ", dengan " & Mv("u") & " = " & Mt(uN))
        End If
        Say("Gunakan substitusi trigonometri (" & modeTxt & "): " & Mt(uN) & " = " & Mt(xOfT) & ", sehingga " & Mt(sq) & " = " & Mt(root))
        Say("Diferensial: d" & Mv(v) & " = " & Mt(dX) & " d" & Mv(th))
        Note("Ganti " & Mv(v) & " di integran: " & Mt(g1) & ", lalu kalikan dengan " & Par(dX))
        Say("Integral menjadi: " & IntS(g2, th))
        lvl += 1
        Dim inner As Node = Integrate(g2, th)
        lvl -= 1
        If inner Is Nothing Then Return Nothing

        Say("Hasil dalam " & Mv(th) & ": " & Mt(inner))
        Dim r1 As Node = RewriteTrig(inner, thN)
        Dim r2 As Node = Subst(r1, sinT, sBack)
        Dim r3 As Node = Subst(r2, cosT, cBack)
        Dim r4 As Node = Subst(r3, thN, thBack)
        If HasVar(r4, th) Then Return Nothing
        Say("Kembali ke " & Mv(v) & ": " & Mt(sinT) & " = " & Mt(sBack) & ",  " & Mt(cosT) & " = " & Mt(cBack) & ",  " & Mv(th) & " = " & Mt(thBack))
        If mode = 3 Then
            AssumePositive = True
            Say("Catatan: hasil ini berlaku untuk cabang " & Mt(uN) & " > " & Mt(mN))
        End If
        Dim res As Node = Tidy(r4)
        Say("Hasil: " & Mt(res))
        Return res
    End Function

    ' ------------------------------------------------------------ substitusi
    Private Function RuleSubst(ByVal f As Node, ByVal v As String) As Node
        If subCount >= subNames.Count Then Return Nothing
        Dim cands As List(Of Node) = Candidates(f, v)
        Dim w As String = subNames(subCount)
        For Each u As Node In cands
            Dim mark As Integer = Steps.Count
            Dim res As Node = TrySubst(f, v, u, w)
            If res IsNot Nothing Then Return res
            Rollback(mark)
        Next
        Return Nothing
    End Function

    Private Function CmpLen(ByVal a As Node, ByVal b As Node) As Integer
        Dim c As Integer = b.Key.Length.CompareTo(a.Key.Length)
        If c <> 0 Then Return c
        Return String.CompareOrdinal(a.Key, b.Key)
    End Function

    Private Sub AddCand(ByVal c As Node, ByVal v As String, ByVal rootKey As String, ByVal lst As List(Of Node), ByVal seen As HashSet(Of String))
        If c.Kind = NK.Sym OrElse c.Kind = NK.Num OrElse c.Kind = NK.Cst Then Return
        If Not HasVar(c, v) Then Return
        If c.Key = rootKey Then Return
        If seen.Contains(c.Key) Then Return
        seen.Add(c.Key)
        lst.Add(c)
    End Sub

    Private Sub CollectC(ByVal n As Node, ByVal v As String, ByVal rootKey As String, ByVal t1 As List(Of Node), ByVal t2 As List(Of Node), ByVal seen As HashSet(Of String))
        If n.Args Is Nothing Then Return
        If n.Kind = NK.Fn Then
            AddCand(n.Args(0), v, rootKey, t1, seen)
            AddCand(n, v, rootKey, t2, seen)
        ElseIf n.Kind = NK.Pow Then
            AddCand(n.Args(0), v, rootKey, t1, seen)
            AddCand(n.Args(1), v, rootKey, t1, seen)
            AddCand(n, v, rootKey, t2, seen)
        End If
        For Each a As Node In n.Args
            CollectC(a, v, rootKey, t1, t2, seen)
        Next
    End Sub

    Private Function Candidates(ByVal f As Node, ByVal v As String) As List(Of Node)
        Dim t1 As New List(Of Node)
        Dim t2 As New List(Of Node)
        Dim seen As New HashSet(Of String)
        CollectC(f, v, f.Key, t1, t2, seen)
        t1.Sort(AddressOf CmpLen)
        t2.Sort(AddressOf CmpLen)
        t1.AddRange(t2)
        Return t1
    End Function

    ' apakah f = P(x)/Q(x) dengan P, Q polinom berkoefisien rasional dan Q berderajat >= 1?
    Private Function IsRationalFn(ByVal f As Node, ByVal v As String) As Boolean
        Dim fac As New List(Of Node)
        If f.Kind = NK.Mul Then fac.AddRange(f.Args) Else fac.Add(f)
        Dim numF As New List(Of Node)
        Dim denB As New List(Of Node)
        For Each t As Node In fac
            If t.Kind = NK.Pow AndAlso IsIntNum(t.Args(1)) AndAlso t.Args(1).Val.Sign < 0 Then
                denB.Add(Pw(t.Args(0), NmR(-t.Args(1).Val)))
            Else
                numF.Add(t)
            End If
        Next
        If denB.Count = 0 Then Return False
        Dim pN As Poly = Poly.FromNode(MlL(numF), v)
        Dim qD As Poly = Poly.FromNode(MlL(denB), v)
        Return pN IsNot Nothing AndAlso qD IsNot Nothing AndAlso qD.Deg >= 1
    End Function

    Private Function OccursInner(ByVal n As Node, ByVal u As Node) As Boolean
        If n.Args Is Nothing Then Return False
        If n.Kind = NK.Pow AndAlso n.Args(0).Key = u.Key Then Return True
        If n.Kind = NK.Fn AndAlso n.Args(0).Key = u.Key Then Return True
        For Each a As Node In n.Args
            If OccursInner(a, u) Then Return True
        Next
        Return False
    End Function

    Private Function TrySubst(ByVal f As Node, ByVal v As String, ByVal u As Node, ByVal w As String) As Node
        Dim du As Node = Deriv(u, v)
        If du.Kind = NK.Num AndAlso du.Val.IsZero Then Return Nothing
        Dim ratio As Node = Ml(f, Pw(du, Nm(-1)))
        Dim wn As Node = Sy(w)
        Dim g As Node = Subst(ratio, u, wn)
        Dim la As Node = Nothing
        Dim lb As Node = Nothing
        Dim isLin As Boolean = IsLinear(u, v, la, lb)
        Dim xs As Node = Nothing
        If HasVar(g, v) Then
            If Not isLin Then Return Nothing
            If Not OccursInner(ratio, u) Then Return Nothing
            If IsRationalFn(f, v) Then Return Nothing
            xs = Dv(Subt(wn, lb), la)
            g = Expand(Subst(g, Sy(v), xs))
            If HasVar(g, v) Then Return Nothing
        End If

        Say("Substitusi: misalkan " & Mv(w) & " = " & Mt(u))
        If isLin Then
            Note("Alasan: " & Mt(u) & " adalah bagian dalam yang linear, turunannya konstanta")
        Else
            Note("Alasan: turunan dari " & Mt(u) & " muncul sebagai faktor integran")
        End If
        Say("Diferensial: d" & Mv(w) & " = " & Par(du) & " d" & Mv(v))
        Note("Jadi d" & Mv(v) & " = d" & Mv(w) & " / " & Par(du))
        Note("Integran dibagi turunan u: " & Par(f) & " / " & Par(du) & " = " & Mt(ratio) & ", lalu ganti " & Mt(u) & " dengan " & Mv(w))
        If xs Is Nothing Then
            Say("Integral menjadi: " & IntS(g, w))
        Else
            Say("Nyatakan " & Mv(v) & " dalam " & Mv(w) & ": " & Mv(v) & " = " & Mt(xs) & ", sehingga integral menjadi: " & IntS(g, w))
        End If
        subCount += 1
        lvl += 1
        Dim inner As Node = Integrate(g, w)
        lvl -= 1
        subCount -= 1
        If inner Is Nothing Then Return Nothing
        Dim back As Node = Subst(inner, wn, u)
        Say("Hasil dalam " & Mv(w) & ": " & IntS(g, w) & " = " & Mt(inner))
        Say("Substitusi balik " & Mv(w) & " = " & Mt(u) & ": " & Mt(back))
        Return back
    End Function

    ' ------------------------------------------------------------ integral parsial
    Private Function LiateRank(ByVal t As Node, ByVal v As String) As Integer
        Dim la As Node = Nothing
        Dim lb As Node = Nothing
        Select Case t.Kind
            Case NK.Sym
                If t.Name = v Then Return 3
            Case NK.Fn
                If t.Name = "ln" Then Return 1
                If t.Name = "atan" OrElse t.Name = "asin" OrElse t.Name = "acos" Then Return 2
                If (t.Name = "sin" OrElse t.Name = "cos" OrElse t.Name = "sinh" OrElse t.Name = "cosh") AndAlso IsLinear(t.Args(0), v, la, lb) Then Return 4
            Case NK.Pow
                Dim b As Node = t.Args(0)
                Dim e As Node = t.Args(1)
                If b.Kind = NK.Fn AndAlso b.Name = "ln" AndAlso IsIntNum(e) AndAlso e.Val.N > 0 Then Return 1
                If b.Kind = NK.Sym AndAlso b.Name = v AndAlso IsIntNum(e) AndAlso e.Val.N > 0 Then Return 3
                If Not HasVar(b, v) AndAlso IsLinear(e, v, la, lb) Then Return 5
        End Select
        Return 9
    End Function

    Private Function RuleParts(ByVal f As Node, ByVal v As String) As Node
        Dim factors As New List(Of Node)
        If f.Kind = NK.Mul Then factors.AddRange(f.Args) Else factors.Add(f)
        Dim bestI As Integer = -1
        Dim bestR As Integer = 99
        Dim has5 As Boolean = False
        For i As Integer = 0 To factors.Count - 1
            Dim rk As Integer = LiateRank(factors(i), v)
            If rk = 5 Then has5 = True
            If rk < bestR Then
                bestR = rk
                bestI = i
            End If
        Next
        If bestI < 0 OrElse bestR >= 9 Then Return Nothing
        If f.Kind <> NK.Mul Then
            If bestR > 2 Then Return Nothing
        ElseIf bestR > 3 Then
            If Not (bestR = 4 AndAlso has5 AndAlso factors.Count = 2) Then Return Nothing
        End If

        Dim u As Node = factors(bestI)
        Dim rest As New List(Of Node)
        For i As Integer = 0 To factors.Count - 1
            If i <> bestI Then rest.Add(factors(i))
        Next
        Dim dv0 As Node = MlL(rest)
        Dim du As Node = Deriv(u, v)

        Say("Gunakan integral parsial: " & IntS(Sy("u"), "v") & " = " & Mt(Ml(Sy("u"), Sy("v"))) & " - " & IntS(Sy("v"), "u") & "   (pilih " & Mv("u") & " dengan urutan LIATE)")
        Say("Pilih " & Mv("u") & " = " & Mt(u) & "  dan  " & Mt(Sy("dv")) & " = " & Par(dv0) & " d" & Mv(v))
        Dim jenis() As String = {"", "logaritma", "invers trigonometri", "aljabar (pangkat x)", "trigonometri", "eksponen"}
        If bestR >= 1 AndAlso bestR <= 5 Then Note("u diambil dari jenis " & jenis(bestR) & " (urutan LIATE: Logaritma, Invers trig, Aljabar, Trigonometri, Eksponen)")
        Say("Maka " & Mt(Sy("du")) & " = " & Par(du) & " d" & Mv(v))
        Say("Cari " & Mv("v") & " = " & IntS(dv0, v))
        lvl += 1
        Dim vv As Node = Integrate(dv0, v)
        lvl -= 1
        If vv Is Nothing Then Return Nothing
        Say("Diperoleh " & Mv("v") & " = " & Mt(vv))
        Dim uv As Node = Ml(u, vv)
        Dim vdu As Node = Ml(vv, du)
        Say("Terapkan rumus: " & IntS(f, v) & " = " & Mt(uv) & " - " & IntS(vdu, v))
        Note("u" & ChrW(&HB7) & "v = " & Par(u) & " " & ChrW(&HB7) & " " & Par(vv) & " = " & Mt(uv))
        Note("v du = " & Par(vv) & " " & ChrW(&HB7) & " " & Par(du) & " d" & Mv(v) & " = " & Mt(vdu) & " d" & Mv(v))

        Dim phNames() As String = {"I", "J", "K", "L", "M"}
        Dim phName As String = phNames(Math.Min(frames.Count, 4))
        Dim fr As New CycFrame(f, v, Sy(phName))
        frames.Add(fr)
        Say("Hitung " & IntS(vdu, v))
        lvl += 1
        Dim inner As Node = Integrate(vdu, v)
        lvl -= 1
        frames.Remove(fr)
        If inner Is Nothing Then Return Nothing

        Dim total As Node = Subt(uv, inner)
        Say("Gabungkan: " & IntS(f, v) & " = " & Par(uv) & " - " & Bag.Add(ParN(inner)))
        If fr.Used Then
            Note("Misalkan " & Mv(phName) & " = " & IntS(f, v))
            total = Expand(total)
            Dim r0 As Node = Subst(total, fr.Placeholder, Nm(0))
            Dim r1 As Node = Subst(total, fr.Placeholder, Nm(1))
            Dim c As Node = Expand(Subt(r1, r0))
            If c.Kind = NK.Num AndAlso Not c.Val.IsZero Then
                Dim denom As Rat = Rat.One - c.Val
                If denom.IsZero Then Return Nothing
                Say("Integral awal muncul lagi di ruas kanan:  " & Mv(phName) & " = " & Mt(total))
                Say("Pindahkan ke ruas kiri:  " & Par(NmR(denom)) & " " & Mv(phName) & " = " & Mt(r0))
                Dim solved As Node = Tidy(Ml(r0, NmR(Rat.One / denom)))
                Say("Bagi dengan " & Mt(NmR(denom)) & ":  " & Mv(phName) & " = " & Mt(solved))
                Return solved
            End If
        End If
        total = Tidy(total)
        Say("Hasil: " & Mt(total))
        Return total
    End Function

    ' ------------------------------------------------------------ fungsi rasional
    Private Shared Function Gcd2(ByVal a As Long, ByVal b As Long) As Long
        While b <> 0
            Dim t As Long = b
            b = a Mod b
            a = t
        End While
        Return Math.Abs(a)
    End Function

    Private Shared Function Divisors(ByVal n As Long) As List(Of Long)
        Dim l As New List(Of Long)
        Dim i As Long = 1
        While i * i <= n
            If n Mod i = 0 Then
                l.Add(i)
                If i * i <> n Then l.Add(n \ i)
            End If
            i += 1
        End While
        Return l
    End Function

    Private Function FindRoot(ByVal p As Poly) As Rat
        Try
            If p.Deg < 1 Then Return Nothing
            If p.Coef(0).IsZero Then Return Rat.Zero
            Dim lcm As Long = 1
            For Each c As Rat In p.Cf
                lcm = lcm \ Gcd2(lcm, c.D) * c.D
            Next
            Dim a0 As Long = Math.Abs(p.Coef(0).N * (lcm \ p.Coef(0).D))
            Dim an As Long = Math.Abs(p.Coef(p.Deg).N * (lcm \ p.Coef(p.Deg).D))
            If a0 > 2000000000L OrElse an > 2000000000L Then Return Nothing
            Dim d0 As List(Of Long) = Divisors(a0)
            Dim dn As List(Of Long) = Divisors(an)
            For Each pp As Long In d0
                For Each qq As Long In dn
                    Dim cand As New Rat(pp, qq)
                    If p.EvalAt(cand).IsZero Then Return cand
                    Dim cneg As Rat = -cand
                    If p.EvalAt(cneg).IsZero Then Return cneg
                Next
            Next
        Catch ex As OverflowException
            Return Nothing
        End Try
        Return Nothing
    End Function

    Private Sub FactorRational(ByVal qp As Poly, ByVal roots As List(Of Rat), ByVal mults As List(Of Integer), ByRef remP As Poly)
        Dim cur As Poly = qp
        Dim guard As Integer = 0
        While cur.Deg >= 1 AndAlso guard < 30
            guard += 1
            Dim r As Rat = FindRoot(cur)
            If r Is Nothing Then Exit While
            Dim cnt As Integer = 0
            Dim lin As Poly = Poly.LinPoly(r)
            While cur.Deg >= 1
                Dim qq As Poly = Nothing
                Dim rr As Poly = Nothing
                Poly.DivMod(cur, lin, qq, rr)
                If rr.Deg >= 0 Then Exit While
                cur = qq
                cnt += 1
            End While
            roots.Add(r)
            mults.Add(cnt)
        End While
        remP = cur
    End Sub

    Private Shared Function ExactDiv(ByVal a As Poly, ByVal b As Poly) As Poly
        Dim q As Poly = Nothing
        Dim r As Poly = Nothing
        Poly.DivMod(a, b, q, r)
        Return q
    End Function

    Private Shared Function SolveSystem(ByVal a As Rat(,), ByVal n As Integer) As Rat()
        For col As Integer = 0 To n - 1
            Dim piv As Integer = -1
            For r As Integer = col To n - 1
                If Not a(r, col).IsZero Then
                    piv = r
                    Exit For
                End If
            Next
            If piv < 0 Then Return Nothing
            If piv <> col Then
                For c As Integer = 0 To n
                    Dim tmp As Rat = a(col, c)
                    a(col, c) = a(piv, c)
                    a(piv, c) = tmp
                Next
            End If
            Dim pv As Rat = a(col, col)
            For c As Integer = col To n
                a(col, c) = a(col, c) / pv
            Next
            For r As Integer = 0 To n - 1
                If r <> col AndAlso Not a(r, col).IsZero Then
                    Dim fct As Rat = a(r, col)
                    For c As Integer = col To n
                        a(r, c) = a(r, c) - fct * a(col, c)
                    Next
                End If
            Next
        Next
        Dim res(n - 1) As Rat
        For i As Integer = 0 To n - 1
            res(i) = a(i, n)
        Next
        Return res
    End Function

    Private Function RuleRational(ByVal f As Node, ByVal v As String) As Node
        Dim fac As New List(Of Node)
        If f.Kind = NK.Mul Then fac.AddRange(f.Args) Else fac.Add(f)
        Dim numF As New List(Of Node)
        Dim denB As New List(Of Node)
        For Each t As Node In fac
            If t.Kind = NK.Pow AndAlso IsIntNum(t.Args(1)) AndAlso t.Args(1).Val.Sign < 0 Then
                denB.Add(Pw(t.Args(0), NmR(-t.Args(1).Val)))
            Else
                numF.Add(t)
            End If
        Next
        If denB.Count = 0 Then Return Nothing
        Dim pN As Poly = Poly.FromNode(MlL(numF), v)
        Dim qD As Poly = Poly.FromNode(MlL(denB), v)
        If pN Is Nothing OrElse qD Is Nothing OrElse qD.Deg < 1 Then Return Nothing

        Say("Integran adalah fungsi rasional " & Mt(Dv(Fx("P", Sy(v)), Fx("Q", Sy(v)))) & " dengan " & Mt(Fx("P", Sy(v))) & " = " & Mt(pN.ToNode(v)) & " dan " & Mt(Fx("Q", Sy(v))) & " = " & Mt(qD.ToNode(v)))
        Dim result As Node = Nm(0)
        Dim prop As Poly = pN
        If pN.Deg >= qD.Deg Then
            Dim qq As Poly = Nothing
            Dim rr As Poly = Nothing
            Poly.DivMod(pN, qD, qq, rr)
            Say("Derajat pembilang " & ChrW(&H2265) & " derajat penyebut, lakukan pembagian polinom: " & Mt(Dv(pN.ToNode(v), qD.ToNode(v))) & " = " & Mt(qq.ToNode(v)) & " + " & Mt(Dv(rr.ToNode(v), qD.ToNode(v))))
            Dim sisa(pN.Deg) As Rat
            For i As Integer = 0 To pN.Deg
                sisa(i) = pN.Coef(i)
            Next
            For i As Integer = pN.Deg - qD.Deg To 0 Step -1
                Dim c As Rat = sisa(i + qD.Deg) / qD.Coef(qD.Deg)
                If c.IsZero Then Continue For
                Dim suku As Node = Ml(NmR(c), Pw(Sy(v), Nm(i)))
                For j As Integer = 0 To qD.Deg
                    sisa(i + j) = sisa(i + j) - c * qD.Coef(j)
                Next
                Dim sl As New List(Of Node) From {Nm(0)}
                For j As Integer = 0 To pN.Deg
                    sl.Add(Ml(NmR(sisa(j)), Pw(Sy(v), Nm(j))))
                Next
                Note("Suku hasil bagi " & Mt(suku) & "; kurangi " & Par(suku) & " " & ChrW(&HB7) & " " & Bag.Add(ParN(qD.ToNode(v))) & ", sisa = " & Mt(AdL(sl)))
            Next
            Say("Integralkan hasil bagi: " & IntS(qq.ToNode(v), v))
            lvl += 1
            Dim iq As Node = Integrate(qq.ToNode(v), v)
            lvl -= 1
            If iq Is Nothing Then Return Nothing
            result = iq
            prop = rr
            If prop.Deg < 0 Then Return result
        End If
        Dim frac As Node = ProperFraction(prop, qD, v)
        If frac Is Nothing Then Return Nothing
        Return Ad(result, frac)
    End Function

    Private Function ProperFraction(ByVal pn As Poly, ByVal qp As Poly, ByVal v As String) As Node
        Dim roots As New List(Of Rat)
        Dim mults As New List(Of Integer)
        Dim remP As Poly = Nothing
        FactorRational(qp, roots, mults, remP)
        Dim x As Node = Sy(v)

        ' faktor kuadrat tak tereduksi (boleh berpangkat)
        Dim quads As New List(Of Poly)
        Dim qmult As New List(Of Integer)
        Dim kappa As Rat = Rat.One
        If remP.Deg = 0 Then
            kappa = remP.Coef(0)
        ElseIf remP.Deg >= 2 AndAlso (remP.Deg Mod 2) = 0 Then
            kappa = remP.Cf(remP.Deg)
            Dim sfParts As New List(Of Poly)
            Dim sfMult As New List(Of Integer)
            Poly.SqFree(remP, sfParts, sfMult)
            For i As Integer = 0 To sfParts.Count - 1
                If sfParts(i).Deg <> 2 Then Return Nothing
                quads.Add(sfParts(i))
                qmult.Add(sfMult(i))
            Next
        Else
            Return Nothing
        End If

        Dim facNodes As New List(Of Node)
        If Not kappa.IsOne Then facNodes.Add(NmR(kappa))
        For j As Integer = 0 To roots.Count - 1
            facNodes.Add(Pw(Ad(x, NmR(-roots(j))), Nm(mults(j))))
        Next
        For j As Integer = 0 To quads.Count - 1
            facNodes.Add(Pw(quads(j).ToNode(v), Nm(qmult(j))))
        Next
        Say("Faktorkan penyebut: " & Mt(Fx("Q", x)) & " = " & Mt(MlL(facNodes)))
        For j As Integer = 0 To roots.Count - 1
            Note(Mv(v) & " = " & Mt(NmR(roots(j))) & " membuat Q = 0 (pengulangan " & mults(j) & " kali), jadi " & Mt(Ad(x, NmR(-roots(j)))) & " adalah faktor")
        Next
        For j As Integer = 0 To quads.Count - 1
            Dim d As Rat = quads(j).Coef(1) * quads(j).Coef(1) - New Rat(4, 1) * quads(j).Coef(2) * quads(j).Coef(0)
            Note(Mt(quads(j).ToNode(v)) & " punya diskriminan " & d.ToString() & " < 0 atau akarnya tak rasional")
        Next

        ' basis polinom
        Dim basis As New List(Of Poly)
        For j As Integer = 0 To roots.Count - 1
            Dim lin As Poly = Poly.LinPoly(roots(j))
            Dim pwr As Poly = Poly.FromConst(Rat.One)
            For k As Integer = 1 To mults(j)
                pwr = Poly.PMul(pwr, lin)
                basis.Add(ExactDiv(qp, pwr))
            Next
        Next
        For j As Integer = 0 To quads.Count - 1
            For k As Integer = 1 To qmult(j)
                Dim qr As Poly = ExactDiv(qp, Poly.PPow(quads(j), k))
                basis.Add(Poly.PMul(Poly.XPoly(), qr))
                basis.Add(qr)
            Next
        Next
        Dim n As Integer = qp.Deg
        If basis.Count <> n Then Return Nothing

        ' bentuk umum (nama koefisien A, B, C, ...)
        Dim letters As String = "ABCDEFGHJKLMNOPQRSTUVWXYZ"
        If n > letters.Length Then Return Nothing
        Dim tmpl As New List(Of String)
        Dim li As Integer = 0
        For j As Integer = 0 To roots.Count - 1
            Dim lnode As Node = Ad(x, NmR(-roots(j)))
            For k As Integer = 1 To mults(j)
                tmpl.Add(Mt(Ml(Sy(letters(li).ToString()), Pw(lnode, Nm(-k)))))
                li += 1
            Next
        Next
        For j As Integer = 0 To quads.Count - 1
            For k As Integer = 1 To qmult(j)
                Dim bsym As Node = Sy(letters(li).ToString())
                Dim csym As Node = Sy(letters(li + 1).ToString())
                tmpl.Add(Mt(Dv(Ad(Ml(bsym, x), csym), Pw(quads(j).ToNode(v), Nm(k)))))
                li += 2
            Next
        Next
        Say("Uraikan menjadi pecahan parsial: " & Mt(Dv(Fx("P", x), Fx("Q", x))) & " = " & String.Join(" + ", tmpl.ToArray()))
        Dim unk As New List(Of String)
        For i As Integer = 0 To n - 1
            unk.Add(Mv(letters(i).ToString()))
        Next
        Say("Kalikan kedua ruas dengan " & Mt(Fx("Q", x)) & ", lalu tentukan nilai " & String.Join(", ", unk.ToArray()))

        Dim aug(n - 1, n) As Rat
        For i As Integer = 0 To n - 1
            For j As Integer = 0 To n
                aug(i, j) = Rat.Zero
            Next
        Next
        For i As Integer = 0 To n - 1
            For j As Integer = 0 To n - 1
                aug(i, j) = basis(j).Coef(i)
            Next
            aug(i, n) = pn.Coef(i)
        Next
        Dim sol As Rat() = SolveSystem(aug, n)
        If sol Is Nothing Then Return Nothing
        Dim solTxt As New List(Of String)
        For i As Integer = 0 To n - 1
            solTxt.Add(Mv(letters(i).ToString()) & " = " & Mt(NmR(sol(i))))
        Next
        Dim kanan As New List(Of String)
        For i As Integer = 0 To n - 1
            kanan.Add(Mv(letters(i).ToString()) & ChrW(&HB7) & Bag.Add(ParN(basis(i).ToNode(v))))
        Next
        Note(Mt(pn.ToNode(v)) & " = " & String.Join(" + ", kanan.ToArray()))
        ' akar tunggal: substitusi langsung
        Dim posisi As Integer = 0
        Dim langsung As Integer = 0
        For j As Integer = 0 To roots.Count - 1
            If mults(j) = 1 Then
                Note("Substitusi " & Mv(v) & " = " & Mt(NmR(roots(j))) & " (suku lain jadi 0): " & pn.EvalAt(roots(j)).ToString() & " = " & Mv(letters(posisi).ToString()) & ChrW(&HB7) & "(" & basis(posisi).EvalAt(roots(j)).ToString() & "), sehingga " & Mv(letters(posisi).ToString()) & " = " & Mt(NmR(sol(posisi))))
                langsung += 1
            End If
            posisi += mults(j)
        Next
        If langsung < n Then
            Note("Samakan koefisien ruas kiri dan kanan:")
            For p As Integer = n - 1 To 0 Step -1
                Dim kiri As New List(Of Node) From {Nm(0)}
                For i As Integer = 0 To n - 1
                    kiri.Add(Ml(NmR(basis(i).Coef(p)), Sy(letters(i).ToString())))
                Next
                Note("Koefisien " & If(p = 0, "konstanta", Mt(Pw(x, Nm(p)))) & ": " & Mt(AdL(kiri)) & " = " & pn.Coef(p).ToString())
            Next
        End If
        Say("Penyelesaian sistem: " & String.Join(", ", solTxt.ToArray()))

        ' dekomposisi dan integral tiap suku
        Dim decomp As New List(Of Node)
        Dim idx As Integer = 0
        For j As Integer = 0 To roots.Count - 1
            Dim lnode As Node = Ad(x, NmR(-roots(j)))
            For k As Integer = 1 To mults(j)
                Dim aCoef As Rat = sol(idx)
                idx += 1
                If Not aCoef.IsZero Then decomp.Add(Ml(NmR(aCoef), Pw(lnode, Nm(-k))))
            Next
        Next
        For j As Integer = 0 To quads.Count - 1
            For k As Integer = 1 To qmult(j)
                Dim bQ As Rat = sol(idx)
                Dim cQ As Rat = sol(idx + 1)
                idx += 2
                If Not bQ.IsZero OrElse Not cQ.IsZero Then
                    decomp.Add(Dv(Ad(Ml(NmR(bQ), x), NmR(cQ)), Pw(quads(j).ToNode(v), Nm(k))))
                End If
            Next
        Next
        Say("Hasil dekomposisi: " & Mt(AdL(decomp)))

        Dim pieces As New List(Of Node)
        idx = 0
        For j As Integer = 0 To roots.Count - 1
            Dim lnode As Node = Ad(x, NmR(-roots(j)))
            For k As Integer = 1 To mults(j)
                Dim aCoef As Rat = sol(idx)
                idx += 1
                If aCoef.IsZero Then Continue For
                Dim term As Node = Ml(NmR(aCoef), Pw(lnode, Nm(-k)))
                Dim piece As Node
                If k = 1 Then
                    piece = Ml(NmR(aCoef), Fx("ln", Fx("abs", lnode)))
                Else
                    piece = Ml(NmR(aCoef), Pw(lnode, Nm(1 - k)), NmR(New Rat(1, 1 - k)))
                End If
                Say("Suku " & Mt(term) & ": " & IntS(term, v) & " = " & Mt(piece))
                If k = 1 Then
                    Note("Bentuk A/(x - r) berintegral A ln|x - r|")
                Else
                    Note("Tulis sebagai pangkat -" & k & " lalu pakai aturan pangkat")
                End If
                pieces.Add(piece)
            Next
        Next
        For j As Integer = 0 To quads.Count - 1
            For k As Integer = 1 To qmult(j)
                Dim bQ As Rat = sol(idx)
                Dim cQ As Rat = sol(idx + 1)
                idx += 2
                If bQ.IsZero AndAlso cQ.IsZero Then Continue For
                Dim qt As Node
                If k = 1 Then
                    qt = QuadTerm(bQ, cQ, quads(j), v)
                Else
                    qt = QuadPowTerm(bQ, cQ, quads(j), k, v)
                End If
                If qt Is Nothing Then Return Nothing
                pieces.Add(qt)
            Next
        Next
        Return AdL(pieces)
    End Function

    Private Function QuadTerm(ByVal bb As Rat, ByVal cc As Rat, ByVal rq As Poly, ByVal v As String) As Node
        Dim a As Rat = rq.Coef(2)
        Dim b As Rat = rq.Coef(1)
        Dim c As Rat = rq.Coef(0)
        Dim x As Node = Sy(v)
        Dim rn As Node = rq.ToNode(v)
        Dim two As New Rat(2, 1)
        Dim four As New Rat(4, 1)
        Dim lead As Rat = bb / (two * a)
        Dim kk As Rat = cc - lead * b
        Dim pieces As New List(Of Node)
        Dim numer As Node = Ad(Ml(NmR(bb), x), NmR(cc))
        Say("Suku kuadrat " & Mt(Dv(numer, rn)) & "  (penyebut tak dapat difaktorkan)")
        If Not bb.IsZero Then
            Say("Pisahkan pembilang: " & Mt(numer) & " = " & Par(NmR(lead)) & Mt(ParN(Deriv(rn, v))) & " + " & Par(NmR(kk)))
            Dim lnArg As Node
            If a.Sign > 0 Then lnArg = rn Else lnArg = Fx("abs", rn)
            Dim p1 As Node = Ml(NmR(lead), Fx("ln", lnArg))
            Say("Bagian turunan penyebut memakai " & IntS(Dv(Sy("Q'"), Sy("Q")), v) & " = " & Mt(Fx("ln", Fx("abs", Sy("Q")))) & ", hasilnya " & Mt(p1))
            pieces.Add(p1)
        End If
        If Not kk.IsZero Then
            Dim disc As Rat = b * b - four * a * c
            Dim h As Rat = b / (two * a)
            If disc.Sign < 0 Then
                Dim dp As Rat = (-disc) / (four * a * a)
                Dim sq As Node = Pw(NmR(dp), Qn(-1, 2))
                Say("Lengkapi kuadrat: " & Mt(rn) & " = " & Mt(Ml(NmR(a), Ad(Pw(Ad(x, NmR(h)), Nm(2)), NmR(dp)))))
                Dim su As Node = Sy("u")
                Dim sk As Node = Sy("k")
                Say("Gunakan " & IntS(Pw(Ad(Pw(su, Nm(2)), Pw(sk, Nm(2))), Nm(-1)), "u") & " = " & Mt(Ml(Dv(Nm(1), sk), Fx("atan", Dv(su, sk)))) & ", dengan " & Mv("u") & " = " & Mt(Ad(x, NmR(h))) & " dan " & Mv("k") & " = " & Mt(Pw(NmR(dp), Qn(1, 2))))
                Dim p2 As Node = Ml(NmR(kk / a), sq, Fx("atan", Ml(Ad(x, NmR(h)), sq)))
                Say("Bagian sisa:  " & Mt(p2))
                pieces.Add(p2)
            ElseIf disc.Sign > 0 Then
                Dim m2 As Rat = disc / (four * a * a)
                Dim m As Node = Pw(NmR(m2), Qn(1, 2))
                Say("Lengkapi kuadrat: " & Mt(rn) & " = " & Mt(Ml(NmR(a), Ad(Pw(Ad(x, NmR(h)), Nm(2)), NmR(-m2)))))
                Dim su2 As Node = Sy("u")
                Dim sm2 As Node = Sy("m")
                Say("Gunakan " & IntS(Pw(Ad(Pw(su2, Nm(2)), Ng(Pw(sm2, Nm(2)))), Nm(-1)), "u") & " = " & Mt(Ml(Dv(Nm(1), Ml(Nm(2), sm2)), Fx("ln", Fx("abs", Dv(Subt(su2, sm2), Ad(su2, sm2)))))) & ", dengan " & Mv("u") & " = " & Mt(Ad(x, NmR(h))) & " dan " & Mv("m") & " = " & Mt(Pw(NmR(m2), Qn(1, 2))))
                Dim p3 As Node = Ml(NmR(kk / a), Pw(Ml(Nm(2), m), Nm(-1)), Fx("ln", Fx("abs", Dv(Ad(x, NmR(h), Ng(m)), Ad(x, NmR(h), m)))))
                Say("Bagian sisa:  " & Mt(p3))
                pieces.Add(p3)
            Else
                Return Nothing
            End If
        End If
        Return AdL(pieces)
    End Function
    ' reduksi: integral du/(u^2+d)^k  (d > 0)
    Private Function IReduce(ByVal uN As Node, ByVal rn As Node, ByVal d As Rat, ByVal k As Integer) As Node
        If k = 1 Then
            Dim sq As Node = Pw(NmR(d), Qn(-1, 2))
            Return Ml(sq, Fx("atan", Ml(uN, sq)))
        End If
        Dim prev As Node = IReduce(uN, rn, d, k - 1)
        Dim den As Rat = d * New Rat(2 * (k - 1), 1)
        Dim t1 As Node = Ml(uN, Pw(Ml(NmR(den), Pw(rn, Nm(k - 1))), Nm(-1)))
        Dim t2 As Node = Ml(NmR(New Rat(2 * k - 3, 1) / den), prev)
        Return Ad(t1, t2)
    End Function

    Private Function QuadPowTerm(ByVal bb As Rat, ByVal cc As Rat, ByVal rq As Poly, ByVal j As Integer, ByVal v As String) As Node
        Dim b As Rat = rq.Coef(1)
        Dim c As Rat = rq.Coef(0)
        Dim x As Node = Sy(v)
        Dim rn As Node = rq.ToNode(v)
        Dim two As New Rat(2, 1)
        Dim four As New Rat(4, 1)
        If (b * b - four * c).Sign >= 0 Then Return Nothing
        Dim lead As Rat = bb / two
        Dim kk As Rat = cc - lead * b
        Dim numer As Node = Ad(Ml(NmR(bb), x), NmR(cc))
        Dim pieces As New List(Of Node)
        Say("Suku kuadrat berpangkat " & Mt(Dv(numer, Pw(rn, Nm(j)))) & "  (penyebut tak dapat difaktorkan)")
        If Not bb.IsZero Then
            Dim p1 As Node = Ml(NmR(lead), Pw(rn, Nm(1 - j)), NmR(New Rat(1, 1 - j)))
            Say("Pisahkan pembilang: " & Mt(numer) & " = " & Par(NmR(lead)) & Mt(ParN(Deriv(rn, v))) & " + " & Par(NmR(kk)) & ". Bagian turunan penyebut memakai aturan pangkat: " & Mt(p1))
            pieces.Add(p1)
        End If
        If Not kk.IsZero Then
            Dim d As Rat = c - (b * b) / four
            Dim uN As Node = Ad(x, NmR(b / two))
            Say("Lengkapi kuadrat: " & Mt(rn) & " = " & Mt(Ad(Pw(uN, Nm(2)), NmR(d))) & ", dengan " & Mv("u") & " = " & Mt(uN))
            Dim su As Node = Sy("u")
            Dim sd As Node = Sy("d")
            Dim sk As Node = Sy("k")
            Dim q2 As Node = Ad(Pw(su, Nm(2)), sd)
            Dim lhs As Node = Pw(Pw(q2, sk), Nm(-1))
            Dim rhs1 As Node = Ml(su, Pw(Ml(Nm(2), sd, Ad(sk, Nm(-1)), Pw(q2, Ad(sk, Nm(-1)))), Nm(-1)))
            Dim rhs2 As Node = Ml(Ad(Ml(Nm(2), sk), Nm(-3)), Pw(Ml(Nm(2), sd, Ad(sk, Nm(-1))), Nm(-1)))
            Dim lhs2 As Node = Pw(Pw(q2, Ad(sk, Nm(-1))), Nm(-1))
            Say("Rumus reduksi: " & IntS(lhs, "u") & " = " & Mt(rhs1) & " + " & Mt(rhs2) & " " & IntS(lhs2, "u"))
            Dim ij As Node = IReduce(uN, rn, d, j)
            Dim p2 As Node = Ml(NmR(kk), ij)
            Say("Terapkan berulang dari " & Mv("k") & " = 1 sampai " & Mv("k") & " = " & j.ToString() & ": " & Mt(p2))
            pieces.Add(p2)
        End If
        Return AdL(pieces)
    End Function
End Class

' =====================================================================
'  Penyusun laporan: parsing, penyelesaian, verifikasi, integral tentu
' =====================================================================
Public Module IntegralEngine

    Private Function Verify(ByVal f As Node, ByVal anti As Node, ByVal v As String, ByVal positiveOnly As Boolean, ByRef total As Integer) As Integer
        Dim syms As New HashSet(Of String)
        CollectSyms(f, syms)
        CollectSyms(anti, syms)
        syms.Remove(v)
        Dim vals As New Dictionary(Of String, Double)
        Dim k As Integer = 0
        Dim presets() As Double = {1.3, 0.8, 2.2, 1.7, 0.6}
        For Each s As String In syms
            vals(s) = presets(k Mod presets.Length)
            k += 1
        Next
        Dim d As Node = Deriv(anti, v)
        Dim pts() As Double = {0.31, 0.77, 1.23, 1.71, 2.35, 0.55, -0.43, -1.17, -2.05, 3.1, 0.12, 4.2}
        Dim okN As Integer = 0
        Dim bad As Integer = 0
        For Each p As Double In pts
            If positiveOnly AndAlso p <= 0 Then Continue For
            vals(v) = p
            Dim a As Double = EvalNode(d, vals)
            Dim b As Double = EvalNode(f, vals)
            If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Double.IsNaN(b) OrElse Double.IsInfinity(b) Then Continue For
            If Math.Abs(a - b) <= 0.000001 * Math.Max(1.0, Math.Abs(b)) Then okN += 1 Else bad += 1
        Next
        total = okN + bad
        If bad > 0 Then Return -1
        If okN >= 3 Then Return 1
        Return 0
    End Function

    Private Function NumFmt(ByVal d As Double) As String
        Return d.ToString("0.##########", CultureInfo.InvariantCulture)
    End Function

    Private Function HasSpecial(ByVal n As Node) As Boolean
        If n.Kind = NK.Fn Then
            Select Case n.Name
                Case "erf", "erfi", "fresnelS", "fresnelC", "Si", "Ci", "Ei", "li"
                    Return True
            End Select
            If n.Name.StartsWith("$hyp", StringComparison.Ordinal) Then Return True
        End If
        If n.Args Is Nothing Then Return False
        For Each a As Node In n.Args
            If HasSpecial(a) Then Return True
        Next
        Return False
    End Function

    ' ------------------------------------------------------------ cadangan: deret dan numerik
    Private Function SerTerms(ByVal c() As Rat, ByVal x As Node, ByVal shift As Integer, ByVal maxTerms As Integer) As List(Of Node)
        Dim res As New List(Of Node)
        For k As Integer = 0 To c.Length - 1
            If c(k).IsZero Then Continue For
            Dim coef As Rat = c(k)
            If shift = 1 Then coef = coef / New Rat(k + 1, 1)
            res.Add(Ml(NmR(coef), Pw(x, Nm(k + shift))))
            If res.Count >= maxTerms Then Exit For
        Next
        Return res
    End Function

    Private Function SerText(ByVal bag As TokenBag, ByVal terms As List(Of Node)) As String
        Dim sb As New System.Text.StringBuilder()
        For i As Integer = 0 To terms.Count - 1
            Dim t As Node = terms(i)
            If i = 0 Then
                sb.Append(bag.Add(t))
            ElseIf LeadNeg(t) Then
                sb.Append(" - ").Append(bag.Add(Ng(t)))
            Else
                sb.Append(" + ").Append(bag.Add(t))
            End If
        Next
        sb.Append(" + " & ChrW(&H2026))
        Return sb.ToString()
    End Function

    Private Function XxPartial(ByVal x As Node, ByVal kk As Integer, ByVal j As Integer) As Node
        ' integral x^k ln^j x dx
        Dim lnx As Node = Fx("ln", x)
        If j = 0 Then Return Ml(Pw(x, Nm(kk + 1)), Qn(1, kk + 1))
        Return Ad(Ml(Pw(x, Nm(kk + 1)), Pw(lnx, Nm(j)), Qn(1, kk + 1)), Ml(Qn(-j, kk + 1), XxPartial(x, kk, j - 1)))
    End Function

    Private Function FallbackReport(ByVal rp As Report, ByVal bag As TokenBag, ByVal fx0 As Node, ByVal v As String, ByVal hasLo As Boolean, ByVal loN As Node, ByVal hiN As Node) As Boolean
        Dim x As Node = Sy(v)
        Dim produced As Boolean = False
        Dim isXx As Boolean = (fx0.Key = Pw(x, x).Key)
        Dim coeffs() As Rat = Nothing
        If Not isXx Then
            For Each nt As Integer In New Integer() {12, 9, 7}
                coeffs = MaclaurinCoeffs(fx0, v, nt)
                If coeffs IsNot Nothing Then Exit For
            Next
        End If
        If Not isXx AndAlso coeffs Is Nothing AndAlso Not hasLo Then Return False

        AddLn(rp, bag, LK.Plain, 0, "Catatan: integral ini tidak memiliki antiturunan elementer maupun fungsi khusus baku yang didukung. Berikut representasi deret dan/atau nilai numeriknya.")
        AddLn(rp, bag, LK.Blank, 0, "")

        If isXx Then
            AddLn(rp, bag, LK.Heading, 0, "DERET (x^x tidak punya bentuk tertutup)")
            AddLn(rp, bag, LK.Plain, 0, "Tulis " & bag.Add(fx0) & " = " & bag.Add(Pw(Cs("e"), Ml(x, Fx("ln", x)))) & ", lalu gunakan deret eksponen " & bag.Add(Pw(Cs("e"), Sy("t"))) & " = 1 + t + t^2/2! + ... dengan t = " & bag.Add(Ml(x, Fx("ln", x))))
            Dim ser As New List(Of Node)
            Dim integ As New List(Of Node)
            Dim fact As Long = 1
            For k As Integer = 0 To 3
                If k > 0 Then fact *= k
                ser.Add(Ml(Qn(1, fact), Pw(x, Nm(k)), Pw(Fx("ln", x), Nm(k))))
                Dim grp As Node = Expand(Ml(Qn(1, fact), XxPartial(x, k, k)))
                If grp.Kind = NK.Add Then
                    For Each t As Node In OrderedTerms(grp)
                        integ.Add(t)
                    Next
                Else
                    integ.Add(grp)
                End If
            Next
            AddLn(rp, bag, LK.Plain, 0, "Deret integran: " & bag.Add(fx0) & " = " & SerText(bag, ser))
            AddLn(rp, bag, LK.Plain, 0, "Suku " & bag.Add(Ml(Pw(x, Sy("k")), Pw(Fx("ln", x), Sy("k")))) & " diintegralkan dengan integral parsial berulang: " & bag.Add(IntN(Ml(Pw(x, Sy("k")), Pw(Fx("ln", x), Sy("j"))), v)) & " = " & bag.Add(Ad(Ml(Pw(x, Ad(Sy("k"), Nm(1))), Pw(Fx("ln", x), Sy("j")), Pw(Ad(Sy("k"), Nm(1)), Nm(-1))), Ng(Ml(Sy("j"), Pw(Ad(Sy("k"), Nm(1)), Nm(-1)), IntN(Ml(Pw(x, Sy("k")), Pw(Fx("ln", x), Ad(Sy("j"), Nm(-1)))), v))))))
            AddLn(rp, bag, LK.Result, 0, bag.Add(IntN(fx0, v)) & " = " & SerText(bag, integ) & " + " & bag.Add(Sy("C")))
            rp.Solved = True
            rp.ResultPlain = "integral x^x dx = deret di atas + C"
            Dim lx As New System.Text.StringBuilder("\int x^{x}\,dx = ")
            For i As Integer = 0 To Math.Min(integ.Count, 6) - 1
                If i = 0 Then
                    lx.Append(ToLatex(integ(i)))
                ElseIf LeadNeg(integ(i)) Then
                    lx.Append(" - ").Append(ToLatex(Ng(integ(i))))
                Else
                    lx.Append(" + ").Append(ToLatex(integ(i)))
                End If
            Next
            lx.Append(" + \cdots + C")
            rp.ResultLatex = lx.ToString()
            produced = True
            If hasLo AndAlso loN.Kind = NK.Num AndAlso loN.Val.IsZero AndAlso hiN.Kind = NK.Num AndAlso hiN.Val.IsOne Then
                AddLn(rp, bag, LK.Plain, 0, "Untuk batas 0 sampai 1 berlaku identitas ""sophomore's dream"": " & bag.Add(IntD(fx0, v, loN, hiN)) & " = jumlah n = 1, 2, 3, ... dari (-1)^(n+1) / n^n = " & bag.Add(Nm(1)) & " - " & bag.Add(Qn(1, 4)) & " + " & bag.Add(Qn(1, 27)) & " - " & bag.Add(Qn(1, 256)) & " + " & ChrW(&H2026))
            End If
        ElseIf coeffs IsNot Nothing Then
            Dim sT As List(Of Node) = SerTerms(coeffs, x, 0, 6)
            Dim iT As List(Of Node) = SerTerms(coeffs, x, 1, 6)
            If sT.Count = 0 Then Return False
            AddLn(rp, bag, LK.Heading, 0, "DERET MACLAURIN (di sekitar x = 0)")
            AddLn(rp, bag, LK.Plain, 0, "Deret integran: " & bag.Add(fx0) & " = " & SerText(bag, sT))
            AddLn(rp, bag, LK.Plain, 0, "Integralkan suku demi suku (" & bag.Add(IntN(Pw(x, Sy("k")), v)) & " = " & bag.Add(Dv(Pw(x, Ad(Sy("k"), Nm(1))), Ad(Sy("k"), Nm(1)))) & "):")
            AddLn(rp, bag, LK.Result, 0, bag.Add(IntN(fx0, v)) & " = " & SerText(bag, iT) & " + " & bag.Add(Sy("C")))
            rp.Solved = True
            rp.ResultPlain = "integral f dx = deret di atas + C"
            Dim lt As New System.Text.StringBuilder("\int " & ToLatex(fx0) & "\,dx = ")
            For i As Integer = 0 To iT.Count - 1
                If i = 0 Then
                    lt.Append(ToLatex(iT(i)))
                ElseIf LeadNeg(iT(i)) Then
                    lt.Append(" - ").Append(ToLatex(Ng(iT(i))))
                Else
                    lt.Append(" + ").Append(ToLatex(iT(i)))
                End If
            Next
            lt.Append(" + \cdots + C")
            rp.ResultLatex = lt.ToString()
            produced = True
            Dim vals As New Dictionary(Of String, Double)
            vals(v) = 0.15
            Dim fv As Double = EvalNode(fx0, vals)
            Dim sv As Double = SeriesValue(coeffs, 0.15)
            If Not Double.IsNaN(fv) AndAlso Math.Abs(fv - sv) <= 0.00001 * Math.Max(1.0, Math.Abs(fv)) Then
                AddLn(rp, bag, LK.Plain, 0, "Verifikasi: jumlah deret di x = 0.15 sama dengan nilai fungsi (" & NumFmt(fv) & ").")
            Else
                AddLn(rp, bag, LK.Warn, 0, "PERINGATAN: deret tidak cocok dengan fungsi di x = 0.15 (deret hanya berlaku dekat x = 0).")
            End If
            AddLn(rp, bag, LK.Plain, 0, "Catatan: deret hanya perkiraan di sekitar x = 0 (radius konvergensi terbatas bila fungsi punya titik singular); untuk nilai pada interval tertentu gunakan integral tentu di bawah.")
        End If

        If hasLo Then
            AddLn(rp, bag, LK.Blank, 0, "")
            AddLn(rp, bag, LK.Heading, 0, "INTEGRAL TENTU (numerik)")
            Dim empty As New Dictionary(Of String, Double)
            Dim a As Double = EvalNode(loN, empty)
            Dim b As Double = EvalNode(hiN, empty)
            If Double.IsNaN(a) OrElse Double.IsNaN(b) Then
                AddLn(rp, bag, LK.Warn, 0, "GAGAL: batas integral tidak dapat dihitung.")
                Return produced
            End If
            Dim vals2 As New Dictionary(Of String, Double)
            Dim fn As Func(Of Double, Double) = Function(t As Double) As Double
                                                    vals2(v) = t
                                                    Return EvalNode(fx0, vals2)
                                                End Function
            Dim errEst As Double = 0
            Dim ok As Boolean = False
            Dim val As Double = Integrate(fn, a, b, errEst, ok)
            If Not ok OrElse Double.IsNaN(val) Then
                AddLn(rp, bag, LK.Warn, 0, "PERINGATAN: integran tak terdefinisi/tak terbatas di dalam interval atau integralnya tidak konvergen, sehingga nilai numerik tidak dapat diberikan.")
            Else
                AddLn(rp, bag, LK.Plain, 0, "Metode: kuadratur Gauss-Kronrod adaptif (15 titik), perkiraan galat " & errEst.ToString("0.0E+0", CultureInfo.InvariantCulture) & ".")
                AddLn(rp, bag, LK.Result, 0, bag.Add(IntD(fx0, v, loN, hiN)) & " " & ChrW(&H2248) & " " & val.ToString("0.##########", CultureInfo.InvariantCulture))
                rp.Solved = True
                rp.ResultPlain = Fmt(IntD(fx0, v, loN, hiN)) & " ~ " & val.ToString("0.##########", CultureInfo.InvariantCulture)
                rp.ResultLatex = "\int_{" & ToLatex(loN) & "}^{" & ToLatex(hiN) & "} " & ToLatex(fx0) & "\,dx \approx " & val.ToString("0.##########", CultureInfo.InvariantCulture)
                produced = True
            End If
        ElseIf Not produced Then
            Return False
        End If
        Return produced
    End Function

    Private Sub AddLn(ByVal rp As Report, ByVal bag As TokenBag, ByVal kind As LK, ByVal level As Integer, ByVal text As String)
        rp.Lines.Add(New RLine(kind, level, bag.Split(text)))
    End Sub

    Public Function SolveToText(ByVal exprText As String, ByVal loText As String, ByVal hiText As String) As String
        Return SolveToReport(exprText, loText, hiText).ToPlain()
    End Function

    Public Function SolveToReport(ByVal exprText As String, ByVal loText As String, ByVal hiText As String) As Report
        Dim rp As New Report()
        Dim bag As New TokenBag()
        If exprText Is Nothing OrElse exprText.Trim().Length = 0 Then
            AddLn(rp, bag, LK.Plain, 0, "Masukkan fungsi yang akan diintegralkan, misalnya:  x^2*e^x")
            Return rp
        End If
        Dim trik As List(Of String) = Kreatif.Ubah(exprText)
        If trik.Count > 0 Then
            AddLn(rp, bag, LK.Heading, 0, "TRIK AKAR TAK HINGGA")
            For Each baris As String In trik
                AddLn(rp, bag, LK.Plain, 0, baris)
            Next
        End If
        Dim v As String = "x"
        Dim fx0 As Node
        Try
            fx0 = New ExprParser().Parse(exprText)
        Catch ex As FormatException
            AddLn(rp, bag, LK.Warn, 0, "GAGAL membaca ekspresi: " & ex.Message)
            Return rp
        End Try

        Dim hasLo As Boolean = Not String.IsNullOrEmpty(loText) AndAlso loText.Trim().Length > 0
        Dim hasHi As Boolean = Not String.IsNullOrEmpty(hiText) AndAlso hiText.Trim().Length > 0
        If hasLo <> hasHi Then
            AddLn(rp, bag, LK.Warn, 0, "GAGAL: isi kedua batas (bawah dan atas), atau kosongkan keduanya untuk integral tak tentu.")
            Return rp
        End If
        Dim loN As Node = Nothing
        Dim hiN As Node = Nothing
        If hasLo Then
            Try
                loN = New ExprParser().Parse(loText)
                hiN = New ExprParser().Parse(hiText)
            Catch ex As FormatException
                AddLn(rp, bag, LK.Warn, 0, "GAGAL membaca batas integral: " & ex.Message)
                Return rp
            End Try
            If HasVar(loN, v) OrElse HasVar(hiN, v) Then
                AddLn(rp, bag, LK.Warn, 0, "GAGAL: batas integral tidak boleh memuat variabel x.")
                Return rp
            End If
        End If

        AddLn(rp, bag, LK.Heading, 0, "SOAL")
        If hasLo Then
            AddLn(rp, bag, LK.Plain, 0, bag.Add(IntD(fx0, v, loN, hiN)))
        Else
            AddLn(rp, bag, LK.Plain, 0, bag.Add(IntN(fx0, v)))
        End If
        AddLn(rp, bag, LK.Plain, 0, "bentuk terbaca: " & bag.Add(Fx("f", Sy(v))) & " = " & bag.Add(fx0))
        AddLn(rp, bag, LK.Blank, 0, "")

        Dim syms As New HashSet(Of String)
        CollectSyms(fx0, syms)
        Dim solver As New Solver(syms, v, bag)
        Dim anti As Node = Nothing
        Dim failMsg As String = Nothing
        Try
            anti = solver.Integrate(fx0, v)
        Catch ex As SolverLimitException
            failMsg = "pencarian dihentikan karena terlalu rumit untuk metode yang tersedia."
        Catch ex As OverflowException
            failMsg = "bilangan menjadi terlalu besar saat perhitungan eksak."
        Catch ex As DivideByZeroException
            failMsg = "terjadi pembagian dengan nol."
        Catch ex As FormatException
            failMsg = ex.Message
        End Try

        If anti Is Nothing Then
            If FallbackReport(rp, bag, fx0, v, hasLo, loN, hiN) Then Return rp
            If failMsg Is Nothing Then failMsg = "tidak ditemukan metode yang cocok (bisa jadi integral ini tidak memiliki bentuk elementer)."
            AddLn(rp, bag, LK.Warn, 0, "GAGAL: " & failMsg)
            AddLn(rp, bag, LK.Plain, 0, "Metode yang tersedia: linearitas, rumus dasar, substitusi, substitusi trigonometri, parsial (LIATE, termasuk siklik), pangkat sin/cos, pecahan parsial (termasuk kuadrat berpangkat), dan fungsi khusus (erf, Fresnel, Si, Ci, Ei, li).")
            AddLn(rp, bag, LK.Plain, 0, "Belum didukung: bentuk akar/kuadrat yang bercampur dengan faktor lain yang tak dapat diubah ke sin dan cos. Untuk integral tentu, isi batas bawah dan atas agar nilai numeriknya dihitung.")
            Return rp
        End If
        anti = Tidy(Simp(anti))

        AddLn(rp, bag, LK.Heading, 0, "LANGKAH PENYELESAIAN")
        Dim n As Integer = 0
        For Each st As StepItem In solver.Steps
            Dim ln As RLine
            If st.IsDetail Then
                ln = New RLine(LK.Plain, st.Level + 1, bag.Split(st.Text))
            Else
                ln = New RLine(LK.Stp, st.Level, bag.Split(st.Text))
            End If
            If Not st.IsDetail AndAlso st.Level = 0 Then
                n += 1
                ln.Number = n
            End If
            rp.Lines.Add(ln)
        Next
        AddLn(rp, bag, LK.Blank, 0, "")

        Dim special As Boolean = HasSpecial(anti)
        AddLn(rp, bag, LK.Heading, 0, "HASIL (integral tak tentu)")
        AddLn(rp, bag, LK.Result, 0, bag.Add(IntN(fx0, v)) & " = " & bag.Add(anti) & " + " & bag.Add(Sy("C")))
        rp.Solved = True
        rp.ResultLatex = "\int " & ToLatex(fx0) & "\,dx = " & ToLatex(anti) & " + C"
        rp.ResultPlain = IntSym & " " & Fmt(fx0) & " d" & v & " = " & Fmt(anti) & " + C"

        Dim tot As Integer = 0
        Dim vr As Integer = Verify(fx0, anti, v, solver.AssumePositive, tot)
        If vr = 1 Then
            AddLn(rp, bag, LK.Plain, 0, "Verifikasi: turunan hasil = integran (cocok di " & tot & " titik uji).")
        ElseIf vr = -1 Then
            AddLn(rp, bag, LK.Warn, 0, "PERINGATAN: uji numerik menunjukkan turunan hasil tidak cocok dengan integran. Periksa kembali jawaban ini!")
        Else
            AddLn(rp, bag, LK.Plain, 0, "Verifikasi numerik tidak dapat dilakukan (terlalu sedikit titik uji yang terdefinisi).")
        End If

        If special Then
            AddLn(rp, bag, LK.Plain, 0, "Catatan: hasil memuat fungsi khusus (bukan fungsi elementer); nilai numeriknya dihitung dengan deret/integral numerik, akurasi sekitar 8 angka.")
        End If

        If hasLo Then
            AddLn(rp, bag, LK.Blank, 0, "")
            AddLn(rp, bag, LK.Heading, 0, "INTEGRAL TENTU")
            Dim fb As Node = Subst(anti, Sy(v), hiN)
            Dim fa As Node = Subst(anti, Sy(v), loN)
            Dim ex As Node = Subt(fb, fa)
            Dim fF As Node = Fx("F", Sy(v))
            AddLn(rp, bag, LK.Plain, 0, "Dengan " & bag.Add(fF) & " = " & bag.Add(anti) & ", hitung " & bag.Add(Fx("F", hiN)) & " - " & bag.Add(Fx("F", loN)) & ":")
            AddLn(rp, bag, LK.Plain, 0, bag.Add(Fx("F", hiN)) & " = " & bag.Add(fb))
            AddLn(rp, bag, LK.Plain, 0, bag.Add(Fx("F", loN)) & " = " & bag.Add(fa))
            Dim kosong As New Dictionary(Of String, Double)
            Dim nb As Double = EvalNode(fb, kosong)
            Dim na As Double = EvalNode(fa, kosong)
            If Not Double.IsNaN(nb) AndAlso Not Double.IsNaN(na) AndAlso Not Double.IsInfinity(nb) AndAlso Not Double.IsInfinity(na) Then
                AddLn(rp, bag, LK.Plain, 0, "Nilai desimal: " & NumFmt(nb) & " - (" & NumFmt(na) & ") = " & NumFmt(nb - na))
            End If
            AddLn(rp, bag, LK.Plain, 0, bag.Add(Fx("F", hiN)) & " - " & bag.Add(Fx("F", loN)) & " = " & bag.Add(ex))

            Dim empty As New Dictionary(Of String, Double)
            Dim a As Double = EvalNode(loN, empty)
            Dim b As Double = EvalNode(hiN, empty)
            Dim vals As New Dictionary(Of String, Double)
            Dim exact As Double = EvalNode(ex, vals)
            Dim singular As Boolean = False
            If Not Double.IsNaN(a) AndAlso Not Double.IsNaN(b) Then
                For i As Integer = 0 To 400
                    vals(v) = a + (b - a) * (i + 0.5) / 401.0
                    Dim y As Double = EvalNode(fx0, vals)
                    If Double.IsNaN(y) OrElse Double.IsInfinity(y) OrElse Math.Abs(y) > 1.0E+9 Then
                        singular = True
                        Exit For
                    End If
                Next
            End If
            If singular OrElse Double.IsNaN(exact) OrElse Double.IsInfinity(exact) Then
                AddLn(rp, bag, LK.Warn, 0, "PERINGATAN: integran tidak terdefinisi atau tak terbatas di dalam interval [" & NumFmt(a) & ", " & NumFmt(b) & "]. Ini integral tak wajar; rumus F(b) - F(a) di atas tidak berlaku.")
            Else
                Dim approx As String = ""
                If Not (ex.Kind = NK.Num AndAlso ex.Val.IsInt) Then approx = " " & ChrW(&H2248) & " " & If(special, exact.ToString("0.######", CultureInfo.InvariantCulture), NumFmt(exact))
                AddLn(rp, bag, LK.Result, 0, bag.Add(IntD(fx0, v, loN, hiN)) & " = " & bag.Add(ex) & approx)
                rp.ResultLatex = "\int_{" & ToLatex(loN) & "}^{" & ToLatex(hiN) & "} " & ToLatex(fx0) & "\,dx = " & ToLatex(ex)
                If approx.Length > 0 Then rp.ResultLatex &= " \approx " & NumFmt(exact)
                rp.ResultPlain = Fmt(IntD(fx0, v, loN, hiN)) & " = " & Fmt(ex) & approx

                Dim nn As Integer = 2000
                Dim hstep As Double = (b - a) / nn
                Dim ssum As Double = 0
                For i As Integer = 0 To nn
                    vals(v) = a + i * hstep
                    If i = 0 Then vals(v) = a + 0.0000000001 * (b - a)
                    If i = nn Then vals(v) = b - 0.0000000001 * (b - a)
                    Dim y As Double = EvalNode(fx0, vals)
                    Dim wgt As Double = 2
                    If i = 0 OrElse i = nn Then
                        wgt = 1
                    ElseIf (i Mod 2) = 1 Then
                        wgt = 4
                    End If
                    ssum += wgt * y
                Next
                Dim simp3 As Double = ssum * hstep / 3.0
                If Math.Abs(simp3 - exact) <= 0.0001 * Math.Max(1.0, Math.Abs(exact)) Then
                    AddLn(rp, bag, LK.Plain, 0, "Cek numerik (aturan Simpson) = " & NumFmt(simp3) & " : cocok.")
                Else
                    AddLn(rp, bag, LK.Warn, 0, "PERINGATAN: cek numerik (Simpson) = " & NumFmt(simp3) & " berbeda dari hasil eksak.")
                End If
            End If
        End If
        Return rp
    End Function
End Module
