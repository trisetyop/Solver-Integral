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
    Public Sub New(ByVal lv As Integer, ByVal tx As String)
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
        r = RuleSubst(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        mark = Steps.Count
        r = RuleRational(f, v)
        If r IsNot Nothing Then Return r
        Rollback(mark)

        mark = Steps.Count
        r = RuleParts(f, v)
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
            Say("Integran menjadi: " & IntS(f2, v))
            Return Integrate(f2, v)
        ElseIf (m Mod 2) = 1 Then
            Dim k2 As Integer = (m - 1) \ 2
            Say("Pangkat sin ganjil: sisihkan satu sin, ubah sisanya memakai " & Mf("sin(t)^2") & " = " & Mf("1 - cos(t)^2"))
            f2 = Ml(Pw(Ad(Nm(1), Ng(Pw(cosw, Nm(2)))), Nm(k2)), sinw, Pw(cosw, Nm(n)))
            Say("Integran menjadi: " & IntS(f2, v))
            Return Integrate(f2, v)
        Else
            Say("Kedua pangkat genap: gunakan " & Mf("sin(t)^2") & " = " & Mf("(1 - cos(2*t))/2") & " dan " & Mf("cos(t)^2") & " = " & Mf("(1 + cos(2*t))/2") & ", dengan " & Mv("t") & " = " & Mt(w))
            Dim c2 As Node = Fx("cos", Ml(Nm(2), w))
            Dim sin2 As Node = Ml(Qn(1, 2), Ad(Nm(1), Ng(c2)))
            Dim cos2 As Node = Ml(Qn(1, 2), Ad(Nm(1), c2))
            f2 = Expand(Ml(Pw(sin2, Nm(m \ 2)), Pw(cos2, Nm(n \ 2))))
            Say("Setelah dijabarkan: " & IntS(f2, v))
            Return Integrate(f2, v)
        End If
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
            xs = Dv(Subt(wn, lb), la)
            g = Expand(Subst(g, Sy(v), xs))
            If HasVar(g, v) Then Return Nothing
        End If

        Say("Substitusi: misalkan " & Mv(w) & " = " & Mt(u))
        Say("Diferensial: d" & Mv(w) & " = " & Par(du) & " d" & Mv(v))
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
        If fr.Used Then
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
        If remP.Deg = 1 OrElse remP.Deg > 2 Then Return Nothing
        Dim x As Node = Sy(v)

        Dim facNodes As New List(Of Node)
        For j As Integer = 0 To roots.Count - 1
            facNodes.Add(Pw(Ad(x, NmR(-roots(j))), Nm(mults(j))))
        Next
        If remP.Deg = 2 Then
            facNodes.Add(remP.ToNode(v))
        ElseIf Not remP.Coef(0).IsOne Then
            facNodes.Insert(0, NmR(remP.Coef(0)))
        End If
        Say("Faktorkan penyebut: " & Mt(Fx("Q", x)) & " = " & Mt(MlL(facNodes)))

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
        If remP.Deg = 2 Then
            Dim qr As Poly = ExactDiv(qp, remP)
            basis.Add(Poly.PMul(Poly.XPoly(), qr))
            basis.Add(qr)
        End If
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
        If remP.Deg = 2 Then
            Dim bsym As Node = Sy(letters(li).ToString())
            Dim csym As Node = Sy(letters(li + 1).ToString())
            tmpl.Add(Mt(Dv(Ad(Ml(bsym, x), csym), remP.ToNode(v))))
        End If
        Say("Uraikan menjadi pecahan parsial: " & Mt(Dv(Fx("P", x), Fx("Q", x))) & " = " & String.Join(" + ", tmpl.ToArray()))
        Dim unk As New List(Of String)
        For i As Integer = 0 To n - 1
            unk.Add(Mv(letters(i).ToString()))
        Next
        Say("Kalikan kedua ruas dengan " & Mt(Fx("Q", x)) & ", lalu samakan koefisien setiap pangkat " & Mv(v) & " sehingga diperoleh sistem persamaan linear untuk " & String.Join(", ", unk.ToArray()))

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
        Say("Penyelesaian sistem: " & String.Join(", ", solTxt.ToArray()))

        ' dekomposisi dan integral tiap suku
        Dim decomp As New List(Of Node)
        Dim pieces As New List(Of Node)
        Dim idx As Integer = 0
        For j As Integer = 0 To roots.Count - 1
            Dim lnode As Node = Ad(x, NmR(-roots(j)))
            For k As Integer = 1 To mults(j)
                Dim aCoef As Rat = sol(idx)
                idx += 1
                If aCoef.IsZero Then Continue For
                Dim term As Node = Ml(NmR(aCoef), Pw(lnode, Nm(-k)))
                decomp.Add(term)
                Dim piece As Node
                If k = 1 Then
                    piece = Ml(NmR(aCoef), Fx("ln", Fx("abs", lnode)))
                Else
                    piece = Ml(NmR(aCoef), Pw(lnode, Nm(1 - k)), NmR(New Rat(1, 1 - k)))
                End If
                pieces.Add(piece)
            Next
        Next
        Dim bQ As Rat = Rat.Zero
        Dim cQ As Rat = Rat.Zero
        If remP.Deg = 2 Then
            bQ = sol(idx)
            cQ = sol(idx + 1)
            If Not bQ.IsZero OrElse Not cQ.IsZero Then
                decomp.Add(Dv(Ad(Ml(NmR(bQ), x), NmR(cQ)), remP.ToNode(v)))
            End If
        End If
        Say("Hasil dekomposisi: " & Mt(AdL(decomp)))

        For Each term As Node In decomp
            ' hanya untuk keterangan; integral dihitung langsung di bawah
        Next
        Dim lineNo As Integer = 0
        idx = 0
        For j As Integer = 0 To roots.Count - 1
            Dim lnode As Node = Ad(x, NmR(-roots(j)))
            For k As Integer = 1 To mults(j)
                Dim aCoef As Rat = sol(idx)
                idx += 1
                If aCoef.IsZero Then Continue For
                Dim term As Node = Ml(NmR(aCoef), Pw(lnode, Nm(-k)))
                Say("Suku " & Mt(term) & ": " & IntS(term, v) & " = " & Mt(pieces(lineNo)))
                lineNo += 1
            Next
        Next
        If remP.Deg = 2 AndAlso (Not bQ.IsZero OrElse Not cQ.IsZero) Then
            Dim qt As Node = QuadTerm(bQ, cQ, remP, v)
            If qt Is Nothing Then Return Nothing
            pieces.Add(qt)
        End If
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
End Class

' =====================================================================
'  Penyusun laporan: parsing, penyelesaian, verifikasi, integral tentu
' =====================================================================
Public Module IntegralEngine

    Private Function Verify(ByVal f As Node, ByVal anti As Node, ByVal v As String, ByRef total As Integer) As Integer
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
            If failMsg Is Nothing Then failMsg = "tidak ditemukan metode yang cocok (bisa jadi integral ini tidak memiliki bentuk elementer)."
            AddLn(rp, bag, LK.Warn, 0, "GAGAL: " & failMsg)
            AddLn(rp, bag, LK.Plain, 0, "Metode yang tersedia: linearitas, rumus dasar, substitusi, parsial (LIATE, termasuk siklik), pangkat sin/cos, pecahan parsial.")
            AddLn(rp, bag, LK.Plain, 0, "Belum didukung: substitusi trigonometri (mis. sqrt(1-x^2)), penyebut kuadrat berpangkat, dan fungsi khusus.")
            Return rp
        End If
        anti = Tidy(Simp(anti))

        AddLn(rp, bag, LK.Heading, 0, "LANGKAH PENYELESAIAN")
        Dim n As Integer = 0
        For Each st As StepItem In solver.Steps
            Dim ln As New RLine(LK.Stp, st.Level, bag.Split(st.Text))
            If st.Level = 0 Then
                n += 1
                ln.Number = n
            End If
            rp.Lines.Add(ln)
        Next
        AddLn(rp, bag, LK.Blank, 0, "")

        AddLn(rp, bag, LK.Heading, 0, "HASIL (integral tak tentu)")
        AddLn(rp, bag, LK.Result, 0, bag.Add(IntN(fx0, v)) & " = " & bag.Add(anti) & " + " & bag.Add(Sy("C")))
        rp.Solved = True
        rp.ResultLatex = "\int " & ToLatex(fx0) & "\,dx = " & ToLatex(anti) & " + C"
        rp.ResultPlain = IntSym & " " & Fmt(fx0) & " d" & v & " = " & Fmt(anti) & " + C"

        Dim tot As Integer = 0
        Dim vr As Integer = Verify(fx0, anti, v, tot)
        If vr = 1 Then
            AddLn(rp, bag, LK.Plain, 0, "Verifikasi: turunan hasil = integran (cocok di " & tot & " titik uji).")
        ElseIf vr = -1 Then
            AddLn(rp, bag, LK.Warn, 0, "PERINGATAN: uji numerik menunjukkan turunan hasil tidak cocok dengan integran. Periksa kembali jawaban ini!")
        Else
            AddLn(rp, bag, LK.Plain, 0, "Verifikasi numerik tidak dapat dilakukan (terlalu sedikit titik uji yang terdefinisi).")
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
                If Not (ex.Kind = NK.Num AndAlso ex.Val.IsInt) Then approx = " " & ChrW(&H2248) & " " & NumFmt(exact)
                AddLn(rp, bag, LK.Result, 0, bag.Add(IntD(fx0, v, loN, hiN)) & " = " & bag.Add(ex) & approx)
                rp.ResultLatex = "\int_{" & ToLatex(loN) & "}^{" & ToLatex(hiN) & "} " & ToLatex(fx0) & "\,dx = " & ToLatex(ex)
                If approx.Length > 0 Then rp.ResultLatex &= " \approx " & NumFmt(exact)
                rp.ResultPlain = Fmt(IntD(fx0, v, loN, hiN)) & " = " & Fmt(ex) & approx

                Dim nn As Integer = 2000
                Dim hstep As Double = (b - a) / nn
                Dim ssum As Double = 0
                For i As Integer = 0 To nn
                    vals(v) = a + i * hstep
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
