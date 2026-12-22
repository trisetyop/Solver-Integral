Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualBasic
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Text

' =====================================================================
'  SOLVER INTEGRAL LANGKAH DEMI LANGKAH  -  mesin (engine)
'  Kompatibel dengan vbc.exe bawaan Windows (VB 11 / .NET Framework 4.x)
'  Sumber hanya berisi karakter ASCII (simbol Unicode dibuat via ChrW).
' =====================================================================

' ---------------------------------------------------------------------
'  Bilangan rasional (pecahan) dengan aritmetika eksak
' ---------------------------------------------------------------------
Public NotInheritable Class Rat
    Public ReadOnly N As Long
    Public ReadOnly D As Long
    Public Shared ReadOnly Zero As New Rat(0, 1)
    Public Shared ReadOnly One As New Rat(1, 1)

    Public Sub New(ByVal num As Long, ByVal den As Long)
        If den = 0 Then Throw New DivideByZeroException("Pembagi nol")
        If den < 0 Then
            num = -num
            den = -den
        End If
        Dim g As Long = Gcd(Math.Abs(num), den)
        If g > 1 Then
            num = num \ g
            den = den \ g
        End If
        N = num
        D = den
    End Sub

    Private Shared Function Gcd(ByVal a As Long, ByVal b As Long) As Long
        While b <> 0
            Dim t As Long = b
            b = a Mod b
            a = t
        End While
        Return a
    End Function

    Public Shared Operator +(ByVal a As Rat, ByVal b As Rat) As Rat
        Return New Rat(a.N * b.D + b.N * a.D, a.D * b.D)
    End Operator
    Public Shared Operator -(ByVal a As Rat, ByVal b As Rat) As Rat
        Return New Rat(a.N * b.D - b.N * a.D, a.D * b.D)
    End Operator
    Public Shared Operator *(ByVal a As Rat, ByVal b As Rat) As Rat
        Return New Rat(a.N * b.N, a.D * b.D)
    End Operator
    Public Shared Operator /(ByVal a As Rat, ByVal b As Rat) As Rat
        Return New Rat(a.N * b.D, a.D * b.N)
    End Operator
    Public Shared Operator -(ByVal a As Rat) As Rat
        Return New Rat(-a.N, a.D)
    End Operator

    Public ReadOnly Property IsZero As Boolean
        Get
            Return N = 0
        End Get
    End Property
    Public ReadOnly Property IsOne As Boolean
        Get
            Return N = 1 AndAlso D = 1
        End Get
    End Property
    Public ReadOnly Property IsInt As Boolean
        Get
            Return D = 1
        End Get
    End Property
    Public ReadOnly Property Sign As Integer
        Get
            Return Math.Sign(N)
        End Get
    End Property

    Public Function ToDouble() As Double
        Return CDbl(N) / CDbl(D)
    End Function

    Public Function Eq(ByVal o As Rat) As Boolean
        Return N = o.N AndAlso D = o.D
    End Function

    Public Function IPow(ByVal e As Integer) As Rat
        Dim r As Rat = Rat.One
        For i As Integer = 1 To Math.Abs(e)
            r = r * Me
        Next
        If e < 0 Then r = Rat.One / r
        Return r
    End Function

    Public Overrides Function ToString() As String
        If D = 1 Then Return N.ToString(CultureInfo.InvariantCulture)
        Return N.ToString(CultureInfo.InvariantCulture) & "/" & D.ToString(CultureInfo.InvariantCulture)
    End Function
End Class

' ---------------------------------------------------------------------
'  Pohon ekspresi (tidak dapat diubah / immutable)
' ---------------------------------------------------------------------
Public Enum NK
    Num
    Sym
    Cst
    Add
    Mul
    Pow
    Fn
End Enum

Public NotInheritable Class Node
    Public ReadOnly Kind As NK
    Public ReadOnly Val As Rat
    Public ReadOnly Name As String
    Public ReadOnly Args As List(Of Node)
    Private _key As String

    Public Sub New(ByVal k As NK, ByVal v As Rat, ByVal nm As String, ByVal a As List(Of Node))
        Kind = k
        Val = v
        Name = nm
        Args = a
    End Sub

    Public ReadOnly Property Key As String
        Get
            If _key Is Nothing Then _key = BuildKey()
            Return _key
        End Get
    End Property

    Private Function BuildKey() As String
        Select Case Kind
            Case NK.Num
                Return "#" & Val.ToString()
            Case NK.Sym
                Return Name
            Case NK.Cst
                Return "@" & Name
            Case NK.Fn
                If Args.Count = 1 Then Return Name & "(" & Args(0).Key & ")"
                Dim fk As New StringBuilder(Name & "(")
                For i As Integer = 0 To Args.Count - 1
                    If i > 0 Then fk.Append(",")
                    fk.Append(Args(i).Key)
                Next
                fk.Append(")")
                Return fk.ToString()
            Case NK.Pow
                Return "^(" & Args(0).Key & "," & Args(1).Key & ")"
            Case Else
                Dim sb As New StringBuilder(If(Kind = NK.Add, "+(", "*("))
                For i As Integer = 0 To Args.Count - 1
                    If i > 0 Then sb.Append(",")
                    sb.Append(Args(i).Key)
                Next
                sb.Append(")")
                Return sb.ToString()
        End Select
    End Function
End Class

' ---------------------------------------------------------------------
'  Polinom berkoefisien rasional
' ---------------------------------------------------------------------
Public NotInheritable Class Poly
    Public ReadOnly Cf As List(Of Rat)

    Public Sub New(ByVal coefs As List(Of Rat))
        Cf = coefs
        While Cf.Count > 0 AndAlso Cf(Cf.Count - 1).IsZero
            Cf.RemoveAt(Cf.Count - 1)
        End While
    End Sub

    Public ReadOnly Property Deg As Integer
        Get
            Return Cf.Count - 1
        End Get
    End Property

    Public Function Coef(ByVal i As Integer) As Rat
        If i >= 0 AndAlso i < Cf.Count Then Return Cf(i)
        Return Rat.Zero
    End Function

    Public Shared Function FromConst(ByVal r As Rat) As Poly
        Dim l As New List(Of Rat)
        l.Add(r)
        Return New Poly(l)
    End Function

    Public Shared Function XPoly() As Poly
        Dim l As New List(Of Rat)
        l.Add(Rat.Zero)
        l.Add(Rat.One)
        Return New Poly(l)
    End Function

    Public Shared Function LinPoly(ByVal root As Rat) As Poly
        Dim l As New List(Of Rat)
        l.Add(-root)
        l.Add(Rat.One)
        Return New Poly(l)
    End Function

    Public Shared Function PAdd(ByVal a As Poly, ByVal b As Poly) As Poly
        Dim n As Integer = Math.Max(a.Cf.Count, b.Cf.Count)
        Dim l As New List(Of Rat)
        For i As Integer = 0 To n - 1
            l.Add(a.Coef(i) + b.Coef(i))
        Next
        Return New Poly(l)
    End Function

    Public Shared Function PMul(ByVal a As Poly, ByVal b As Poly) As Poly
        Dim l As New List(Of Rat)
        If a.Cf.Count = 0 OrElse b.Cf.Count = 0 Then Return New Poly(l)
        For i As Integer = 0 To a.Cf.Count + b.Cf.Count - 2
            l.Add(Rat.Zero)
        Next
        For i As Integer = 0 To a.Cf.Count - 1
            For j As Integer = 0 To b.Cf.Count - 1
                l(i + j) = l(i + j) + a.Cf(i) * b.Cf(j)
            Next
        Next
        Return New Poly(l)
    End Function

    Public Shared Sub DivMod(ByVal a As Poly, ByVal b As Poly, ByRef quo As Poly, ByRef remn As Poly)
        If b.Deg < 0 Then Throw New DivideByZeroException("Pembagi polinom nol")
        If a.Deg < b.Deg Then
            quo = New Poly(New List(Of Rat))
            remn = a
            Return
        End If
        Dim work As New List(Of Rat)(a.Cf)
        Dim qd As Integer = a.Deg - b.Deg
        Dim qc As New List(Of Rat)
        For i As Integer = 0 To qd
            qc.Add(Rat.Zero)
        Next
        For i As Integer = qd To 0 Step -1
            Dim cq As Rat = work(i + b.Deg) / b.Cf(b.Deg)
            qc(i) = cq
            For j As Integer = 0 To b.Deg
                work(i + j) = work(i + j) - cq * b.Cf(j)
            Next
        Next
        quo = New Poly(qc)
        remn = New Poly(work.GetRange(0, b.Deg))
    End Sub

    Public Function Derivative() As Poly
        Dim l As New List(Of Rat)
        For i As Integer = 1 To Cf.Count - 1
            l.Add(Cf(i) * New Rat(i, 1))
        Next
        Return New Poly(l)
    End Function

    Public Function Scaled(ByVal r As Rat) As Poly
        Dim l As New List(Of Rat)
        For Each c As Rat In Cf
            l.Add(c * r)
        Next
        Return New Poly(l)
    End Function

    Public Function Monic() As Poly
        If Cf.Count = 0 Then Return Me
        Return Scaled(Rat.One / Cf(Cf.Count - 1))
    End Function

    Public Shared Function PSub(ByVal a As Poly, ByVal b As Poly) As Poly
        Return PAdd(a, b.Scaled(New Rat(-1, 1)))
    End Function

    Public Shared Function PPow(ByVal a As Poly, ByVal k As Integer) As Poly
        Dim r As Poly = FromConst(Rat.One)
        For i As Integer = 1 To k
            r = PMul(r, a)
        Next
        Return r
    End Function

    Public Shared Function PGcd(ByVal a As Poly, ByVal b As Poly) As Poly
        Dim x As Poly = a
        Dim y As Poly = b
        While y.Deg >= 0
            Dim q As Poly = Nothing
            Dim r As Poly = Nothing
            DivMod(x, y, q, r)
            x = y
            y = r
        End While
        If x.Deg < 0 Then Return x
        Return x.Monic()
    End Function

    ' dekomposisi bebas-kuadrat (Yun): p = hasil kali (parts(i))^(mults(i))
    Public Shared Sub SqFree(ByVal p As Poly, ByVal parts As List(Of Poly), ByVal mults As List(Of Integer))
        Dim f As Poly = p.Monic()
        Dim fd As Poly = f.Derivative()
        Dim a0 As Poly = PGcd(f, fd)
        Dim q As Poly = Nothing
        Dim r As Poly = Nothing
        DivMod(f, a0, q, r)
        Dim b As Poly = q
        DivMod(fd, a0, q, r)
        Dim c As Poly = q
        Dim d As Poly = PSub(c, b.Derivative())
        Dim i As Integer = 1
        While b.Deg > 0 AndAlso i < 20
            Dim a As Poly = PGcd(b, d)
            If a.Deg > 0 Then
                parts.Add(a)
                mults.Add(i)
            End If
            DivMod(b, a, q, r)
            b = q
            DivMod(d, a, q, r)
            c = q
            d = PSub(c, b.Derivative())
            i += 1
        End While
    End Sub

    Public Function EvalAt(ByVal x As Rat) As Rat
        Dim r As Rat = Rat.Zero
        For i As Integer = Cf.Count - 1 To 0 Step -1
            r = r * x + Cf(i)
        Next
        Return r
    End Function

    Public Function ToNode(ByVal v As String) As Node
        Dim terms As New List(Of Node)
        For i As Integer = 0 To Cf.Count - 1
            If Not Cf(i).IsZero Then terms.Add(MathCore.Ml(MathCore.NmR(Cf(i)), MathCore.Pw(MathCore.Sy(v), MathCore.Nm(i))))
        Next
        If terms.Count = 0 Then Return MathCore.Nm(0)
        Return MathCore.AdL(terms)
    End Function

    Public Shared Function FromNode(ByVal n As Node, ByVal v As String) As Poly
        Select Case n.Kind
            Case NK.Num
                Return FromConst(n.Val)
            Case NK.Sym
                If n.Name = v Then Return XPoly()
                Return Nothing
            Case NK.Add
                Dim acc As Poly = FromConst(Rat.Zero)
                For Each t As Node In n.Args
                    Dim p As Poly = FromNode(t, v)
                    If p Is Nothing Then Return Nothing
                    acc = PAdd(acc, p)
                Next
                Return acc
            Case NK.Mul
                Dim prod As Poly = FromConst(Rat.One)
                For Each t As Node In n.Args
                    Dim p2 As Poly = FromNode(t, v)
                    If p2 Is Nothing Then Return Nothing
                    prod = PMul(prod, p2)
                Next
                Return prod
            Case NK.Pow
                Dim e As Node = n.Args(1)
                If e.Kind <> NK.Num OrElse Not e.Val.IsInt OrElse e.Val.N < 0 OrElse e.Val.N > 12 Then Return Nothing
                Dim bp As Poly = FromNode(n.Args(0), v)
                If bp Is Nothing Then Return Nothing
                Dim pw As Poly = FromConst(Rat.One)
                For i As Long = 1 To e.Val.N
                    pw = PMul(pw, bp)
                Next
                Return pw
            Case Else
                Return Nothing
        End Select
    End Function
End Class

' ---------------------------------------------------------------------
'  Inti matematika: pembangun, penyederhana, turunan, substitusi, cetak
' ---------------------------------------------------------------------
Public Module MathCore

    Public ReadOnly IntSym As String = ChrW(&H222B)

    ' ----- pembangun node -----
    Public Function Nm(ByVal v As Long) As Node
        Return New Node(NK.Num, New Rat(v, 1), Nothing, Nothing)
    End Function
    Public Function NmR(ByVal r As Rat) As Node
        Return New Node(NK.Num, r, Nothing, Nothing)
    End Function
    Public Function Qn(ByVal a As Long, ByVal b As Long) As Node
        Return New Node(NK.Num, New Rat(a, b), Nothing, Nothing)
    End Function
    Public Function Sy(ByVal name As String) As Node
        Return New Node(NK.Sym, Nothing, name, Nothing)
    End Function
    Public Function Cs(ByVal name As String) As Node
        Return New Node(NK.Cst, Nothing, name, Nothing)
    End Function
    Public Function Ad(ByVal ParamArray t() As Node) As Node
        Return Simp(New Node(NK.Add, Nothing, Nothing, New List(Of Node)(t)))
    End Function
    Public Function AdL(ByVal t As List(Of Node)) As Node
        Return Simp(New Node(NK.Add, Nothing, Nothing, New List(Of Node)(t)))
    End Function
    Public Function Ml(ByVal ParamArray t() As Node) As Node
        Return Simp(New Node(NK.Mul, Nothing, Nothing, New List(Of Node)(t)))
    End Function
    Public Function MlL(ByVal t As List(Of Node)) As Node
        If t.Count = 0 Then Return Nm(1)
        Return Simp(New Node(NK.Mul, Nothing, Nothing, New List(Of Node)(t)))
    End Function
    Public Function Pw(ByVal b As Node, ByVal e As Node) As Node
        Return Simp(New Node(NK.Pow, Nothing, Nothing, New List(Of Node) From {b, e}))
    End Function
    Public Function Fx(ByVal name As String, ByVal a As Node) As Node
        Return Simp(New Node(NK.Fn, Nothing, name, New List(Of Node) From {a}))
    End Function
    Public Function Ng(ByVal a As Node) As Node
        Return Ml(Nm(-1), a)
    End Function
    Public Function Subt(ByVal a As Node, ByVal b As Node) As Node
        Return Ad(a, Ng(b))
    End Function
    Public Function Dv(ByVal a As Node, ByVal b As Node) As Node
        Return Ml(a, Pw(b, Nm(-1)))
    End Function

    ' node khusus tampilan: integral (opsional dengan batas) dan tanda kurung
    Public Function IntN(ByVal f As Node, ByVal v As String) As Node
        Return New Node(NK.Fn, Nothing, "$int", New List(Of Node) From {f, Sy(v)})
    End Function
    Public Function IntD(ByVal f As Node, ByVal v As String, ByVal lo As Node, ByVal hi As Node) As Node
        Return New Node(NK.Fn, Nothing, "$int", New List(Of Node) From {f, Sy(v), lo, hi})
    End Function
    Public Function ParN(ByVal n As Node) As Node
        Return New Node(NK.Fn, Nothing, "$par", New List(Of Node) From {n})
    End Function

    Public Function IsIntNum(ByVal n As Node) As Boolean
        Return n.Kind = NK.Num AndAlso n.Val.IsInt
    End Function

    Public Function HasVar(ByVal n As Node, ByVal v As String) As Boolean
        If n.Kind = NK.Sym Then Return n.Name = v
        If n.Args Is Nothing Then Return False
        For Each a As Node In n.Args
            If HasVar(a, v) Then Return True
        Next
        Return False
    End Function

    Public Sub CollectSyms(ByVal n As Node, ByVal acc As HashSet(Of String))
        If n.Kind = NK.Sym Then acc.Add(n.Name)
        If n.Args Is Nothing Then Return
        For Each a As Node In n.Args
            CollectSyms(a, acc)
        Next
    End Sub

    ' ----- tanda / positif -----
    Public Function LeadNeg(ByVal a As Node) As Boolean
        If a.Kind = NK.Num Then Return a.Val.Sign < 0
        If a.Kind = NK.Mul AndAlso a.Args(0).Kind = NK.Num Then Return a.Args(0).Val.Sign < 0
        Return False
    End Function

    Public Function IsPos(ByVal n As Node) As Boolean
        Select Case n.Kind
            Case NK.Num
                Return n.Val.Sign > 0
            Case NK.Cst
                Return True
            Case NK.Pow
                Return IsPos(n.Args(0))
            Case NK.Add
                Dim anyPos As Boolean = False
                For Each t As Node In n.Args
                    If IsPos(t) Then
                        anyPos = True
                    ElseIf Not IsNonNeg(t) Then
                        Return False
                    End If
                Next
                Return anyPos
            Case NK.Mul
                For Each t As Node In n.Args
                    If Not IsPos(t) Then Return False
                Next
                Return True
            Case Else
                Return False
        End Select
    End Function

    Public Function IsNonNeg(ByVal n As Node) As Boolean
        If IsPos(n) Then Return True
        Select Case n.Kind
            Case NK.Num
                Return n.Val.Sign >= 0
            Case NK.Pow
                Dim e As Node = n.Args(1)
                If e.Kind = NK.Num AndAlso e.Val.IsInt AndAlso e.Val.N > 0 AndAlso (e.Val.N Mod 2) = 0 Then Return True
                Return IsNonNeg(n.Args(0))
            Case NK.Add, NK.Mul
                For Each t As Node In n.Args
                    If Not IsNonNeg(t) Then Return False
                Next
                Return True
            Case Else
                Return False
        End Select
    End Function

    ' ----- penyederhana -----
    Public Function Simp(ByVal n As Node) As Node
        Select Case n.Kind
            Case NK.Num, NK.Sym, NK.Cst
                Return n
            Case NK.Fn
                If n.Name.StartsWith("$", StringComparison.Ordinal) Then Return n
                Return SimpFn(n.Name, Simp(n.Args(0)))
            Case NK.Pow
                Return SimpPow(Simp(n.Args(0)), Simp(n.Args(1)))
            Case NK.Add
                Return SimpAdd(n.Args)
            Case Else
                Return SimpMul(n.Args)
        End Select
    End Function

    Private Function PiMult(ByVal a As Node) As Rat
        If a.Kind = NK.Cst AndAlso a.Name = "pi" Then Return Rat.One
        If a.Kind = NK.Mul AndAlso a.Args.Count = 2 AndAlso a.Args(0).Kind = NK.Num AndAlso a.Args(1).Kind = NK.Cst AndAlso a.Args(1).Name = "pi" Then Return a.Args(0).Val
        Return Nothing
    End Function

    Private Function Mod4(ByVal n As Long) As Long
        Return ((n Mod 4) + 4) Mod 4
    End Function

    Private Function SimpFn(ByVal name As String, ByVal a As Node) As Node
        Dim isZero As Boolean = (a.Kind = NK.Num AndAlso a.Val.IsZero)
        Dim pm As Rat = PiMult(a)
        If a.Kind = NK.Num Then
            If name = "asin" AndAlso a.Val.IsOne Then Return Ml(Qn(1, 2), Cs("pi"))
            If name = "atan" AndAlso a.Val.IsOne Then Return Ml(Qn(1, 4), Cs("pi"))
            If name = "acos" AndAlso a.Val.IsOne Then Return Nm(0)
            If name = "acos" AndAlso a.Val.IsZero Then Return Ml(Qn(1, 2), Cs("pi"))
        End If
        Select Case name
            Case "ln"
                If a.Kind = NK.Num AndAlso a.Val.IsOne Then Return Nm(0)
                If a.Kind = NK.Cst AndAlso a.Name = "e" Then Return Nm(1)
                If a.Kind = NK.Pow AndAlso a.Args(0).Kind = NK.Cst AndAlso a.Args(0).Name = "e" Then Return a.Args(1)
                If a.Kind = NK.Fn AndAlso a.Name = "abs" AndAlso a.Args(0).Kind = NK.Pow AndAlso a.Args(0).Args(0).Kind = NK.Cst AndAlso a.Args(0).Args(0).Name = "e" Then Return a.Args(0).Args(1)
            Case "sin", "tan", "asin", "atan", "sinh", "tanh", "cot", "csc", "erf", "erfi", "fresnelS", "fresnelC", "Si"
                If isZero AndAlso name <> "cot" AndAlso name <> "csc" Then Return Nm(0)
                If LeadNeg(a) Then Return Ng(Fx(name, Ng(a)))
                If pm IsNot Nothing Then
                    If name = "sin" Then
                        If pm.IsInt Then Return Nm(0)
                        If pm.D = 2 Then Return Nm(If(Mod4(pm.N) = 1, 1, -1))
                    ElseIf name = "tan" Then
                        If pm.IsInt Then Return Nm(0)
                    End If
                End If
            Case "cos", "cosh", "sec"
                If isZero Then Return Nm(1)
                If LeadNeg(a) Then Return Fx(name, Ng(a))
                If pm IsNot Nothing AndAlso name = "cos" Then
                    If pm.IsInt Then Return Nm(If((pm.N Mod 2) = 0, 1, -1))
                    If pm.D = 2 Then Return Nm(0)
                End If
            Case "abs"
                If a.Kind = NK.Num Then Return NmR(If(a.Val.Sign < 0, -a.Val, a.Val))
                If a.Kind = NK.Fn AndAlso a.Name = "abs" Then Return a
                If IsNonNeg(a) Then Return a
                If LeadNeg(a) Then Return Fx("abs", Ng(a))
        End Select
        Return New Node(NK.Fn, Nothing, name, New List(Of Node) From {a})
    End Function

    Private Function IRoot(ByVal n As Long, ByVal q As Integer) As Long
        Dim r As Long = CLng(Math.Round(Math.Pow(CDbl(n), 1.0 / q)))
        For c As Long = Math.Max(0, r - 1) To r + 1
            Dim p As Long = 1
            For i As Integer = 1 To q
                p = p * c
            Next
            If p = n Then Return c
        Next
        Return -1
    End Function

    Public Function RatPow(ByVal b As Rat, ByVal e As Rat) As Rat
        Try
            If e.IsInt Then
                If Math.Abs(e.N) > 40 Then Return Nothing
                If b.IsZero AndAlso e.N < 0 Then Return Nothing
                Return b.IPow(CInt(e.N))
            End If
            If e.D > 8 OrElse b.Sign <= 0 OrElse Math.Abs(e.N) > 40 Then Return Nothing
            Dim q As Integer = CInt(e.D)
            Dim rn As Long = IRoot(b.N, q)
            Dim rd As Long = IRoot(b.D, q)
            If rn < 0 OrElse rd < 0 Then Return Nothing
            Return New Rat(rn, rd).IPow(CInt(e.N))
        Catch ex As OverflowException
            Return Nothing
        End Try
    End Function

    ' b^(q/2) dengan q ganjil: keluarkan faktor kuadrat sempurna dari akar
    Private Function HalfPow(ByVal b As Rat, ByVal q As Long) As Node
        Try
            If Math.Abs(q) > 9 Then Return Nothing
            Dim m As Long = b.N * b.D
            Dim k As Long = 1
            Dim i As Long = 2
            While i * i <= m
                While m Mod (i * i) = 0
                    k *= i
                    m \= (i * i)
                End While
                i += 1
            End While
            If m = 1 Then Return Nothing
            If k = 1 AndAlso b.D = 1 AndAlso q = 1 Then Return Nothing
            Dim coef As Rat = New Rat(k, b.D).IPow(CInt(q)) * New Rat(m, 1).IPow(CInt((q - 1) \ 2))
            Dim rootM As Node = New Node(NK.Pow, Nothing, Nothing, New List(Of Node) From {NmR(New Rat(m, 1)), Qn(1, 2)})
            If coef.IsOne Then Return rootM
            Return New Node(NK.Mul, Nothing, Nothing, New List(Of Node) From {NmR(coef), rootM})
        Catch ex As OverflowException
            Return Nothing
        End Try
    End Function

    Private Function SimpPow(ByVal b As Node, ByVal e As Node) As Node
        If e.Kind = NK.Num Then
            If e.Val.IsZero Then Return Nm(1)
            If e.Val.IsOne Then Return b
            If b.Kind = NK.Num Then
                Dim r As Rat = RatPow(b.Val, e.Val)
                If r IsNot Nothing Then Return NmR(r)
            End If
        End If
        If b.Kind = NK.Num AndAlso e.Kind = NK.Num AndAlso e.Val.D = 2 AndAlso b.Val.Sign > 0 Then
            Dim sq As Node = HalfPow(b.Val, e.Val.N)
            If sq IsNot Nothing Then Return sq
        End If
        If b.Kind = NK.Num Then
            If b.Val.IsOne Then Return Nm(1)
            If b.Val.IsZero AndAlso e.Kind = NK.Num AndAlso e.Val.Sign > 0 Then Return Nm(0)
        End If
        If b.Kind = NK.Pow Then
            Dim b2 As Node = b.Args(0)
            Dim e2 As Node = b.Args(1)
            If IsIntNum(e) OrElse IsPos(b2) Then
                Return SimpPow(b2, SimpMul(New List(Of Node) From {e2, e}))
            End If
        End If
        If b.Kind = NK.Mul Then
            If IsIntNum(e) Then
                Dim parts As New List(Of Node)
                For Each f As Node In b.Args
                    parts.Add(SimpPow(f, e))
                Next
                Return SimpMul(parts)
            ElseIf e.Kind = NK.Num AndAlso b.Args(0).Kind = NK.Num AndAlso b.Args(0).Val.Sign > 0 Then
                Dim r2 As Rat = RatPow(b.Args(0).Val, e.Val)
                If r2 IsNot Nothing Then
                    Dim restL As New List(Of Node)
                    For i As Integer = 1 To b.Args.Count - 1
                        restL.Add(b.Args(i))
                    Next
                    Dim restN As Node = SimpMul(restL)
                    Return SimpMul(New List(Of Node) From {NmR(r2), SimpPow(restN, e)})
                End If
            End If
        End If
        Return New Node(NK.Pow, Nothing, Nothing, New List(Of Node) From {b, e})
    End Function

    Private Sub SplitCoef(ByVal t As Node, ByRef c As Rat, ByRef rest As Node)
        If t.Kind = NK.Mul AndAlso t.Args(0).Kind = NK.Num Then
            c = t.Args(0).Val
            If t.Args.Count = 2 Then
                rest = t.Args(1)
            Else
                rest = New Node(NK.Mul, Nothing, Nothing, t.Args.GetRange(1, t.Args.Count - 1))
            End If
        Else
            c = Rat.One
            rest = t
        End If
    End Sub

    Private Function MulCoef(ByVal c As Rat, ByVal rest As Node) As Node
        If c.IsOne Then Return rest
        Dim l As New List(Of Node)
        l.Add(NmR(c))
        If rest.Kind = NK.Mul Then
            l.AddRange(rest.Args)
        Else
            l.Add(rest)
        End If
        Return New Node(NK.Mul, Nothing, Nothing, l)
    End Function

    Private Function SimpAdd(ByVal terms As List(Of Node)) As Node
        Dim flat As New List(Of Node)
        For Each t As Node In terms
            Dim st As Node = Simp(t)
            If st.Kind = NK.Add Then
                flat.AddRange(st.Args)
            Else
                flat.Add(st)
            End If
        Next
        Dim konst As Rat = Rat.Zero
        Dim keys As New List(Of String)
        Dim coefs As New Dictionary(Of String, Rat)
        Dim rests As New Dictionary(Of String, Node)
        For Each t As Node In flat
            If t.Kind = NK.Num Then
                konst = konst + t.Val
            Else
                Dim c As Rat = Nothing
                Dim rest As Node = Nothing
                SplitCoef(t, c, rest)
                Dim k As String = rest.Key
                If coefs.ContainsKey(k) Then
                    coefs(k) = coefs(k) + c
                Else
                    coefs(k) = c
                    rests(k) = rest
                    keys.Add(k)
                End If
            End If
        Next
        keys.Sort(StringComparer.Ordinal)
        Dim outT As New List(Of Node)
        For Each k As String In keys
            If Not coefs(k).IsZero Then outT.Add(MulCoef(coefs(k), rests(k)))
        Next
        If Not konst.IsZero Then outT.Add(NmR(konst))
        If outT.Count = 0 Then Return Nm(0)
        If outT.Count = 1 Then Return outT(0)
        Return New Node(NK.Add, Nothing, Nothing, outT)
    End Function

    Private Function SimpMul(ByVal factors As List(Of Node)) As Node
        Dim flat As New List(Of Node)
        For Each f As Node In factors
            Dim sf As Node = Simp(f)
            If sf.Kind = NK.Mul Then
                flat.AddRange(sf.Args)
            Else
                flat.Add(sf)
            End If
        Next
        Dim coef As Rat = Rat.One
        Dim keys As New List(Of String)
        Dim bases As New Dictionary(Of String, Node)
        Dim exps As New Dictionary(Of String, List(Of Node))
        For Each f As Node In flat
            If f.Kind = NK.Num Then
                coef = coef * f.Val
                If coef.IsZero Then Return Nm(0)
            Else
                Dim b As Node = f
                Dim e As Node
                If f.Kind = NK.Pow Then
                    b = f.Args(0)
                    e = f.Args(1)
                Else
                    e = Nm(1)
                End If
                Dim k As String = b.Key
                If Not bases.ContainsKey(k) Then
                    bases(k) = b
                    exps(k) = New List(Of Node)
                    keys.Add(k)
                End If
                exps(k).Add(e)
            End If
        Next
        keys.Sort(StringComparer.Ordinal)
        Dim outF As New List(Of Node)
        For Each k As String In keys
            Dim ex As Node
            If exps(k).Count = 1 Then ex = exps(k)(0) Else ex = SimpAdd(exps(k))
            Dim p As Node = SimpPow(bases(k), ex)
            If p.Kind = NK.Num Then
                coef = coef * p.Val
                If coef.IsZero Then Return Nm(0)
            ElseIf p.Kind = NK.Mul Then
                For Each q As Node In p.Args
                    If q.Kind = NK.Num Then
                        coef = coef * q.Val
                    Else
                        outF.Add(q)
                    End If
                Next
            Else
                outF.Add(p)
            End If
        Next
        If coef.IsZero Then Return Nm(0)
        If outF.Count = 0 Then Return NmR(coef)
        If coef.IsOne AndAlso outF.Count = 1 Then Return outF(0)
        outF.Sort(AddressOf CmpKey)
        Dim res As New List(Of Node)
        If Not coef.IsOne Then res.Add(NmR(coef))
        res.AddRange(outF)
        Return New Node(NK.Mul, Nothing, Nothing, res)
    End Function

    Private Function CmpKey(ByVal a As Node, ByVal b As Node) As Integer
        Return String.CompareOrdinal(a.Key, b.Key)
    End Function

    ' ----- penjabaran -----
    Private Function ExpandMul2(ByVal a As Node, ByVal b As Node) As Node
        Dim ta As List(Of Node)
        Dim tb As List(Of Node)
        If a.Kind = NK.Add Then ta = a.Args Else ta = New List(Of Node) From {a}
        If b.Kind = NK.Add Then tb = b.Args Else tb = New List(Of Node) From {b}
        Dim l As New List(Of Node)
        For Each x As Node In ta
            For Each y As Node In tb
                l.Add(Ml(x, y))
            Next
        Next
        Return AdL(l)
    End Function

    Public Function Expand(ByVal n As Node) As Node
        Select Case n.Kind
            Case NK.Add
                Dim l As New List(Of Node)
                For Each t As Node In n.Args
                    l.Add(Expand(t))
                Next
                Return AdL(l)
            Case NK.Mul
                Dim cur As Node = Nm(1)
                For Each t As Node In n.Args
                    cur = ExpandMul2(cur, Expand(t))
                Next
                Return cur
            Case NK.Pow
                Dim b As Node = Expand(n.Args(0))
                Dim e As Node = n.Args(1)
                If IsIntNum(e) AndAlso e.Val.N >= 2 AndAlso e.Val.N <= 12 AndAlso b.Kind = NK.Add Then
                    Dim acc As Node = b
                    For i As Long = 2 To e.Val.N
                        acc = ExpandMul2(acc, b)
                    Next
                    Return acc
                End If
                Return Pw(b, e)
            Case Else
                Return n
        End Select
    End Function

    ' ----- turunan -----
    Public Function Deriv(ByVal n As Node, ByVal v As String) As Node
        Select Case n.Kind
            Case NK.Num, NK.Cst
                Return Nm(0)
            Case NK.Sym
                If n.Name = v Then Return Nm(1)
                Return Nm(0)
            Case NK.Add
                Dim l As New List(Of Node)
                For Each t As Node In n.Args
                    l.Add(Deriv(t, v))
                Next
                Return AdL(l)
            Case NK.Mul
                Dim sum As New List(Of Node)
                For i As Integer = 0 To n.Args.Count - 1
                    Dim prod As New List(Of Node)
                    For j As Integer = 0 To n.Args.Count - 1
                        If i = j Then prod.Add(Deriv(n.Args(j), v)) Else prod.Add(n.Args(j))
                    Next
                    sum.Add(MlL(prod))
                Next
                Return AdL(sum)
            Case NK.Pow
                Dim b As Node = n.Args(0)
                Dim e As Node = n.Args(1)
                If Not HasVar(e, v) Then
                    Return Ml(e, Pw(b, Ad(e, Nm(-1))), Deriv(b, v))
                ElseIf Not HasVar(b, v) Then
                    Return Ml(n, Fx("ln", b), Deriv(e, v))
                Else
                    Return Ml(n, Ad(Ml(Deriv(e, v), Fx("ln", b)), Ml(e, Deriv(b, v), Pw(b, Nm(-1)))))
                End If
            Case Else
                If n.Name.StartsWith("$hyp", StringComparison.Ordinal) Then Return DerivHyp(n, v)
                Dim u As Node = n.Args(0)
                Dim du As Node = Deriv(u, v)
                Select Case n.Name
                    Case "sin" : Return Ml(Fx("cos", u), du)
                    Case "cos" : Return Ml(Nm(-1), Fx("sin", u), du)
                    Case "tan" : Return Ml(Pw(Fx("sec", u), Nm(2)), du)
                    Case "cot" : Return Ml(Nm(-1), Pw(Fx("csc", u), Nm(2)), du)
                    Case "sec" : Return Ml(Fx("sec", u), Fx("tan", u), du)
                    Case "csc" : Return Ml(Nm(-1), Fx("csc", u), Fx("cot", u), du)
                    Case "ln"
                        If u.Kind = NK.Fn AndAlso u.Name = "abs" Then
                            Dim w As Node = u.Args(0)
                            Return Ml(Deriv(w, v), Pw(w, Nm(-1)))
                        End If
                        Return Ml(du, Pw(u, Nm(-1)))
                    Case "asin" : Return Ml(du, Pw(Ad(Nm(1), Ng(Pw(u, Nm(2)))), Qn(-1, 2)))
                    Case "acos" : Return Ml(Nm(-1), du, Pw(Ad(Nm(1), Ng(Pw(u, Nm(2)))), Qn(-1, 2)))
                    Case "atan" : Return Ml(du, Pw(Ad(Nm(1), Pw(u, Nm(2))), Nm(-1)))
                    Case "sinh" : Return Ml(Fx("cosh", u), du)
                    Case "cosh" : Return Ml(Fx("sinh", u), du)
                    Case "tanh" : Return Ml(Pw(Fx("cosh", u), Nm(-2)), du)
                    Case "abs" : Return Ml(u, Pw(Fx("abs", u), Nm(-1)), du)
                    Case "erf" : Return Ml(Nm(2), Pw(Cs("pi"), Qn(-1, 2)), Pw(Cs("e"), Ng(Pw(u, Nm(2)))), du)
                    Case "erfi" : Return Ml(Nm(2), Pw(Cs("pi"), Qn(-1, 2)), Pw(Cs("e"), Pw(u, Nm(2))), du)
                    Case "fresnelS" : Return Ml(Fx("sin", Ml(Qn(1, 2), Cs("pi"), Pw(u, Nm(2)))), du)
                    Case "fresnelC" : Return Ml(Fx("cos", Ml(Qn(1, 2), Cs("pi"), Pw(u, Nm(2)))), du)
                    Case "Si" : Return Ml(Fx("sin", u), Pw(u, Nm(-1)), du)
                    Case "Ci" : Return Ml(Fx("cos", u), Pw(u, Nm(-1)), du)
                    Case "Ei" : Return Ml(Pw(Cs("e"), u), Pw(u, Nm(-1)), du)
                    Case "li" : Return Ml(Pw(Fx("ln", u), Nm(-1)), du)
                End Select
                Throw New FormatException("Fungsi '" & n.Name & "' tidak didukung")
        End Select
    End Function

    ' ----- fungsi hipergeometrik pFq: node "$hyp<p>F<q>" dengan argumen a1..ap, b1..bq, z -----
    Public Function HypN(ByVal p As Integer, ByVal q As Integer, ByVal args As List(Of Node)) As Node
        Return New Node(NK.Fn, Nothing, "$hyp" & p.ToString() & "F" & q.ToString(), args)
    End Function

    Private Function DerivHyp(ByVal n As Node, ByVal v As String) As Node
        Dim p As Integer = AscW(n.Name(4)) - 48
        Dim q As Integer = AscW(n.Name(6)) - 48
        Dim shifted As New List(Of Node)
        Dim num As New List(Of Node)
        Dim den As New List(Of Node)
        For i As Integer = 0 To p + q - 1
            shifted.Add(Ad(n.Args(i), Nm(1)))
            If i < p Then num.Add(n.Args(i)) Else den.Add(n.Args(i))
        Next
        Dim z As Node = n.Args(p + q)
        shifted.Add(z)
        Dim coef As Node = Ml(MlL(num), Pw(MlL(den), Nm(-1)))
        Return Ml(coef, HypN(p, q, shifted), Deriv(z, v))
    End Function

    ' ----- substitusi struktural -----
    Public Function Subst(ByVal n As Node, ByVal target As Node, ByVal repl As Node) As Node
        If n.Key = target.Key Then Return repl
        Select Case n.Kind
            Case NK.Add
                Dim l As New List(Of Node)
                For Each t As Node In n.Args
                    l.Add(Subst(t, target, repl))
                Next
                Return AdL(l)
            Case NK.Mul
                Dim l2 As New List(Of Node)
                For Each t As Node In n.Args
                    l2.Add(Subst(t, target, repl))
                Next
                Return MlL(l2)
            Case NK.Pow
                Dim b As Node = n.Args(0)
                Dim e As Node = n.Args(1)
                If target.Kind = NK.Pow AndAlso target.Args(1).Kind = NK.Num AndAlso e.Kind = NK.Num AndAlso target.Args(0).Key = b.Key Then
                    Dim ratioE As Rat = e.Val / target.Args(1).Val
                    If ratioE.IsInt Then Return Pw(repl, NmR(ratioE))
                End If
                Return Pw(Subst(b, target, repl), Subst(e, target, repl))
            Case NK.Fn
                If n.Name.StartsWith("$", StringComparison.Ordinal) Then
                    Dim la As New List(Of Node)
                    For Each t As Node In n.Args
                        la.Add(Subst(t, target, repl))
                    Next
                    Return New Node(NK.Fn, Nothing, n.Name, la)
                End If
                Return Fx(n.Name, Subst(n.Args(0), target, repl))
            Case Else
                Return n
        End Select
    End Function

    Public Function IsLinear(ByVal n As Node, ByVal v As String, ByRef a As Node, ByRef b As Node) As Boolean
        If Not HasVar(n, v) Then Return False
        Dim da As Node = Deriv(n, v)
        If HasVar(da, v) Then Return False
        Dim bb As Node = Subt(n, Ml(da, Sy(v)))
        If HasVar(bb, v) Then Return False
        a = da
        b = bb
        Return True
    End Function

    ' ----- evaluasi numerik -----
    Public Function EvalNode(ByVal n As Node, ByVal vars As Dictionary(Of String, Double)) As Double
        Select Case n.Kind
            Case NK.Num
                Return n.Val.ToDouble()
            Case NK.Sym
                Dim x As Double
                If vars.TryGetValue(n.Name, x) Then Return x
                Return Double.NaN
            Case NK.Cst
                If n.Name = "pi" Then Return Math.PI
                Return Math.E
            Case NK.Add
                Dim sum As Double = 0
                For Each t As Node In n.Args
                    sum += EvalNode(t, vars)
                Next
                Return sum
            Case NK.Mul
                Dim prod As Double = 1
                For Each t As Node In n.Args
                    prod *= EvalNode(t, vars)
                Next
                Return prod
            Case NK.Pow
                Return Math.Pow(EvalNode(n.Args(0), vars), EvalNode(n.Args(1), vars))
            Case Else
                If n.Name.StartsWith("$hyp", StringComparison.Ordinal) Then Return EvalHyp(n, vars)
                Dim a As Double = EvalNode(n.Args(0), vars)
                Select Case n.Name
                    Case "sin" : Return Math.Sin(a)
                    Case "cos" : Return Math.Cos(a)
                    Case "tan" : Return Math.Tan(a)
                    Case "cot" : Return 1.0 / Math.Tan(a)
                    Case "sec" : Return 1.0 / Math.Cos(a)
                    Case "csc" : Return 1.0 / Math.Sin(a)
                    Case "ln" : Return Math.Log(a)
                    Case "abs" : Return Math.Abs(a)
                    Case "asin" : Return Math.Asin(a)
                    Case "acos" : Return Math.Acos(a)
                    Case "atan" : Return Math.Atan(a)
                    Case "sinh" : Return Math.Sinh(a)
                    Case "cosh" : Return Math.Cosh(a)
                    Case "tanh" : Return Math.Tanh(a)
                    Case "erf" : Return SpecialFn.Erf(a)
                    Case "erfi" : Return SpecialFn.Erfi(a)
                    Case "fresnelS" : Return SpecialFn.FresnelS(a)
                    Case "fresnelC" : Return SpecialFn.FresnelC(a)
                    Case "Si" : Return SpecialFn.Si(a)
                    Case "Ci" : Return SpecialFn.Ci(a)
                    Case "Ei" : Return SpecialFn.Ei(a)
                    Case "li" : Return SpecialFn.Li(a)
                End Select
                Return Double.NaN
        End Select
    End Function

    ' ----- merapikan tampilan: koefisien angka dibagikan ke dalam jumlah -----
    Public Function Tidy(ByVal n As Node) As Node
        Select Case n.Kind
            Case NK.Add
                Dim l As New List(Of Node)
                For Each t As Node In n.Args
                    l.Add(Tidy(t))
                Next
                Return AdL(l)
            Case NK.Mul
                Dim parts As New List(Of Node)
                For Each t As Node In n.Args
                    parts.Add(Tidy(t))
                Next
                Dim m As Node = MlL(parts)
                If m.Kind = NK.Mul AndAlso m.Args.Count = 2 AndAlso m.Args(0).Kind = NK.Num AndAlso m.Args(1).Kind = NK.Add Then
                    Dim l2 As New List(Of Node)
                    For Each t As Node In m.Args(1).Args
                        l2.Add(Ml(m.Args(0), t))
                    Next
                    Return AdL(l2)
                End If
                Return m
            Case NK.Pow
                Return Pw(Tidy(n.Args(0)), Tidy(n.Args(1)))
            Case NK.Fn
                If n.Name.StartsWith("$", StringComparison.Ordinal) Then
                    Dim la As New List(Of Node)
                    For Each t As Node In n.Args
                        la.Add(Tidy(t))
                    Next
                    Return New Node(NK.Fn, Nothing, n.Name, la)
                End If
                Return Fx(n.Name, Tidy(n.Args(0)))
            Case Else
                Return n
        End Select
    End Function

    Private Function EvalHyp(ByVal n As Node, ByVal vars As Dictionary(Of String, Double)) As Double
        Dim p As Integer = AscW(n.Name(4)) - 48
        Dim q As Integer = AscW(n.Name(6)) - 48
        Dim av(p - 1) As Double
        Dim bv(q - 1) As Double
        For i As Integer = 0 To p - 1
            av(i) = EvalNode(n.Args(i), vars)
        Next
        For j As Integer = 0 To q - 1
            bv(j) = EvalNode(n.Args(p + j), vars)
        Next
        Return SpecialFn.HypPFQ(av, bv, EvalNode(n.Args(p + q), vars))
    End Function

    ' ----- pencetak (format teks) -----
    Public Function Fmt(ByVal n As Node) As String
        Return FmtP(n, 0)
    End Function

    Public Function PrecOf(ByVal n As Node) As Integer
        Select Case n.Kind
            Case NK.Num
                If n.Val.Sign < 0 Then Return 1
                If n.Val.D <> 1 Then Return 2
                Return 5
            Case NK.Add
                Return 1
            Case NK.Mul
                If n.Args(0).Kind = NK.Num AndAlso n.Args(0).Val.Sign < 0 Then Return 1
                Return 2
            Case NK.Pow
                Dim e As Node = n.Args(1)
                If e.Kind = NK.Num AndAlso e.Val.N = 1 AndAlso e.Val.D = 2 Then Return 5
                If e.Kind = NK.Num AndAlso e.Val.Sign < 0 Then Return 2
                Return 3
            Case Else
                Return 5
        End Select
    End Function

    Private Function FmtP(ByVal n As Node, ByVal minPrec As Integer) As String
        Dim s As String = RawFmt(n)
        If PrecOf(n) < minPrec Then Return "(" & s & ")"
        Return s
    End Function

    Public Function FnDisp(ByVal name As String) As String
        Select Case name
            Case "asin" : Return "arcsin"
            Case "acos" : Return "arccos"
            Case "atan" : Return "arctan"
            Case "fresnelS" : Return "S"
            Case "fresnelC" : Return "C"
        End Select
        Return name
    End Function

    Private Function RawFmt(ByVal n As Node) As String
        Select Case n.Kind
            Case NK.Num
                Return n.Val.ToString()
            Case NK.Sym, NK.Cst
                Return n.Name
            Case NK.Fn
                Dim a As Node = n.Args(0)
                If n.Name = "$int" Then
                    Dim body As String = Fmt(a)
                    If a.Kind = NK.Add Then body = "(" & body & ")"
                    If n.Args.Count = 4 Then Return IntSym & "[" & Fmt(n.Args(2)) & ", " & Fmt(n.Args(3)) & "] " & body & " d" & n.Args(1).Name
                    Return IntSym & " " & body & " d" & n.Args(1).Name
                End If
                If n.Name.StartsWith("$hyp", StringComparison.Ordinal) Then
                    Dim hp As Integer = AscW(n.Name(4)) - 48
                    Dim hq As Integer = AscW(n.Name(6)) - 48
                    Dim sa As New List(Of String)
                    Dim sb2 As New List(Of String)
                    For i As Integer = 0 To hp - 1
                        sa.Add(Fmt(n.Args(i)))
                    Next
                    For j As Integer = 0 To hq - 1
                        sb2.Add(Fmt(n.Args(hp + j)))
                    Next
                    Return hp.ToString() & "F" & hq.ToString() & "(" & String.Join(", ", sa.ToArray()) & "; " & String.Join(", ", sb2.ToArray()) & "; " & Fmt(n.Args(hp + hq)) & ")"
                End If
                If n.Name = "$par" Then Return "(" & Fmt(a) & ")"
                If n.Name = "abs" Then Return "|" & Fmt(a) & "|"
                If n.Name = "ln" AndAlso a.Kind = NK.Fn AndAlso a.Name = "abs" Then Return "ln" & Fmt(a)
                Return FnDisp(n.Name) & "(" & Fmt(a) & ")"
            Case NK.Pow
                Return FmtPow(n)
            Case NK.Add
                Return FmtAdd(n)
            Case Else
                Return FmtMul(n)
        End Select
    End Function

    Private Function FmtPow(ByVal n As Node) As String
        Dim b As Node = n.Args(0)
        Dim e As Node = n.Args(1)
        If e.Kind = NK.Num Then
            If e.Val.N = 1 AndAlso e.Val.D = 2 Then Return "sqrt(" & Fmt(b) & ")"
            If e.Val.Sign < 0 Then
                Dim pe As Rat = -e.Val
                Dim den As Node
                If pe.IsOne Then den = b Else den = Pw(b, NmR(pe))
                Return "1/" & FmtP(den, 3)
            End If
        End If
        Dim es As String
        If e.Kind = NK.Num AndAlso e.Val.IsInt Then es = e.Val.ToString() Else es = FmtP(e, 5)
        Return FmtP(b, 4) & "^" & es
    End Function

    Private Function FmtMul(ByVal n As Node) As String
        Dim c As Rat = Rat.One
        Dim numF As New List(Of String)
        Dim denF As New List(Of String)
        Dim numR As New List(Of Integer)
        Dim idx As Integer = 0
        If n.Args(0).Kind = NK.Num Then
            c = n.Args(0).Val
            idx = 1
        End If
        For i As Integer = idx To n.Args.Count - 1
            Dim f As Node = n.Args(i)
            If f.Kind = NK.Pow AndAlso f.Args(1).Kind = NK.Num AndAlso f.Args(1).Val.Sign < 0 Then
                Dim pe As Rat = -f.Args(1).Val
                Dim dn As Node
                If pe.IsOne Then dn = f.Args(0) Else dn = Pw(f.Args(0), NmR(pe))
                denF.Add(FmtP(dn, 3))
            Else
                numF.Add(FmtP(f, 3))
                numR.Add(FactorRank(f))
            End If
        Next
        SortByRank(numF, numR)
        Dim neg As Boolean = c.Sign < 0
        Dim cn As Long = Math.Abs(c.N)
        Dim cd As Long = c.D
        Dim numStr As String
        If numF.Count = 0 Then
            numStr = cn.ToString(CultureInfo.InvariantCulture)
        Else
            Dim sb As New StringBuilder()
            If cn <> 1 Then sb.Append(cn.ToString(CultureInfo.InvariantCulture))
            For i As Integer = 0 To numF.Count - 1
                Dim fs As String = numF(i)
                If i = 0 Then
                    If cn <> 1 AndAlso Char.IsDigit(fs(0)) Then sb.Append("*")
                Else
                    sb.Append("*")
                End If
                sb.Append(fs)
            Next
            numStr = sb.ToString()
        End If
        If cd <> 1 Then denF.Insert(0, cd.ToString(CultureInfo.InvariantCulture))
        Dim res As String = numStr
        If denF.Count > 0 Then
            Dim ds As String
            If denF.Count = 1 Then ds = denF(0) Else ds = "(" & String.Join("*", denF.ToArray()) & ")"
            res = numStr & "/" & ds
        End If
        If neg Then res = "-" & res
        Return res
    End Function

    Public Function IsConstExpr(ByVal n As Node) As Boolean
        If n.Kind = NK.Sym Then Return False
        If n.Args Is Nothing Then Return True
        For Each a As Node In n.Args
            If Not IsConstExpr(a) Then Return False
        Next
        Return True
    End Function

    ' urutan penulisan faktor: konstanta, variabel, eksponensial, fungsi, lainnya
    Public Function FactorRank(ByVal f As Node) As Integer
        If IsConstExpr(f) Then Return 0
        Dim b As Node = f
        If f.Kind = NK.Pow Then b = f.Args(0)
        If b.Kind = NK.Sym Then Return 1
        If f.Kind = NK.Pow AndAlso (b.Kind = NK.Cst OrElse b.Kind = NK.Num) Then Return 2
        If b.Kind = NK.Fn Then Return 3
        Return 4
    End Function

    Private Sub SortByRank(ByVal items As List(Of String), ByVal ranks As List(Of Integer))
        Dim res As New List(Of String)
        For r As Integer = 0 To 4
            For i As Integer = 0 To items.Count - 1
                If ranks(i) = r Then res.Add(items(i))
            Next
        Next
        items.Clear()
        items.AddRange(res)
    End Sub

    Private Function DegOf(ByVal t As Node) As Double
        Select Case t.Kind
            Case NK.Num
                Return -1
            Case NK.Sym
                If t.Name = "x" Then Return 1
                Return 0
            Case NK.Pow
                If t.Args(0).Kind = NK.Sym AndAlso t.Args(0).Name = "x" AndAlso t.Args(1).Kind = NK.Num Then Return t.Args(1).Val.ToDouble()
                Return 0
            Case NK.Mul
                Dim s As Double = 0
                For Each a As Node In t.Args
                    If a.Kind <> NK.Num Then s += DegOf(a)
                Next
                Return s
            Case Else
                Return 0
        End Select
    End Function

    Private Function CmpTerm(ByVal a As Node, ByVal b As Node) As Integer
        Dim c As Integer = DegOf(b).CompareTo(DegOf(a))
        If c <> 0 Then Return c
        Return String.CompareOrdinal(a.Key, b.Key)
    End Function

    Public Function OrderedTerms(ByVal n As Node) As List(Of Node)
        Dim terms As New List(Of Node)(n.Args)
        terms.Sort(AddressOf CmpTerm)
        Return terms
    End Function

    Private Function FmtAdd(ByVal n As Node) As String
        Dim terms As List(Of Node) = OrderedTerms(n)
        Dim sb As New StringBuilder()
        For i As Integer = 0 To terms.Count - 1
            Dim t As Node = terms(i)
            If i = 0 Then
                sb.Append(Fmt(t))
            ElseIf LeadNeg(t) Then
                sb.Append(" - ").Append(FmtP(Ng(t), 2))
            Else
                sb.Append(" + ").Append(Fmt(t))
            End If
        Next
        Return sb.ToString()
    End Function
End Module

' ---------------------------------------------------------------------
'  Parser ekspresi
' ---------------------------------------------------------------------
Public NotInheritable Class ExprParser
    Private Class Tok
        Public Kind As Char     ' n angka, i identifier, f fungsi, o operator, $ akhir
        Public Text As String
        Public Val As Rat
    End Class

    Private ReadOnly toks As New List(Of Tok)
    Private pos As Integer

    Private Shared ReadOnly Names() As String = {"arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "asin", "acos", "atan", "sqrt", "sin", "cos", "tan", "cot", "sec", "csc", "exp", "abs", "log", "ln", "pi"}

    Public Function Parse(ByVal text As String) As Node
        toks.Clear()
        pos = 0
        Tokenize(text)
        Dim t As New Tok()
        t.Kind = "$"c
        t.Text = "akhir ekspresi"
        toks.Add(t)
        Dim r As Node = ParseExpr()
        If Cur().Kind <> "$"c Then Throw New FormatException("Ekspresi tidak lengkap di dekat '" & Cur().Text & "'")
        Return r
    End Function

    Private Sub AddTok(ByVal k As Char, ByVal text As String, ByVal v As Rat)
        Dim t As New Tok()
        t.Kind = k
        t.Text = text
        t.Val = v
        toks.Add(t)
    End Sub

    Private Sub Tokenize(ByVal s As String)
        Dim i As Integer = 0
        While i < s.Length
            Dim ch As Char = s(i)
            If Char.IsWhiteSpace(ch) Then
                i += 1
            ElseIf Char.IsDigit(ch) OrElse ch = "."c Then
                Dim j As Integer = i
                Dim seenDot As Boolean = False
                While j < s.Length AndAlso (Char.IsDigit(s(j)) OrElse (s(j) = "."c AndAlso Not seenDot))
                    If s(j) = "."c Then seenDot = True
                    j += 1
                End While
                AddTok("n"c, s.Substring(i, j - i), ParseNumber(s.Substring(i, j - i)))
                i = j
            ElseIf Char.IsLetter(ch) Then
                Dim j2 As Integer = i
                While j2 < s.Length AndAlso Char.IsLetter(s(j2))
                    j2 += 1
                End While
                SplitWord(s.Substring(i, j2 - i))
                i = j2
            ElseIf ch = "*"c AndAlso i + 1 < s.Length AndAlso s(i + 1) = "*"c Then
                AddTok("o"c, "^", Nothing)
                i += 2
            ElseIf ch = "["c OrElse ch = "{"c Then
                AddTok("o"c, "(", Nothing)
                i += 1
            ElseIf ch = "]"c OrElse ch = "}"c Then
                AddTok("o"c, ")", Nothing)
                i += 1
            ElseIf "+-*/^()".IndexOf(ch) >= 0 Then
                AddTok("o"c, ch.ToString(), Nothing)
                i += 1
            ElseIf ch = ","c Then
                Throw New FormatException("Gunakan titik (.) untuk bilangan desimal, bukan koma")
            Else
                Throw New FormatException("Karakter tidak dikenal: '" & ch & "'")
            End If
        End While
    End Sub

    Private Function ParseNumber(ByVal t As String) As Rat
        If t = "." Then Throw New FormatException("Bilangan tidak valid: '.'")
        Dim dot As Integer = t.IndexOf("."c)
        If dot < 0 Then
            If t.Length > 15 Then Throw New FormatException("Bilangan terlalu besar")
            Return New Rat(Long.Parse(t, CultureInfo.InvariantCulture), 1)
        End If
        Dim digits As String = t.Replace(".", "")
        Dim frac As Integer = t.Length - dot - 1
        If digits.Length > 15 Then Throw New FormatException("Bilangan terlalu panjang")
        Dim den As Long = 1
        For k As Integer = 1 To frac
            den *= 10
        Next
        If digits.Length = 0 Then digits = "0"
        Return New Rat(Long.Parse(digits, CultureInfo.InvariantCulture), den)
    End Function

    Private Sub SplitWord(ByVal w As String)
        Dim p As Integer = 0
        While p < w.Length
            Dim matched As String = Nothing
            For Each nm As String In Names
                If String.CompareOrdinal(w, p, nm, 0, nm.Length) = 0 Then
                    matched = nm
                    Exit For
                End If
            Next
            If matched IsNot Nothing Then
                If matched = "pi" Then AddTok("i"c, "pi", Nothing) Else AddTok("f"c, matched, Nothing)
                p += matched.Length
            Else
                AddTok("i"c, w(p).ToString(), Nothing)
                p += 1
            End If
        End While
    End Sub

    Private Function Cur() As Tok
        Return toks(pos)
    End Function

    Private Function IsOp(ByVal c As Char) As Boolean
        Return Cur().Kind = "o"c AndAlso Cur().Text = c.ToString()
    End Function

    Private Function StartsFactor() As Boolean
        Dim k As Char = Cur().Kind
        If k = "n"c OrElse k = "i"c OrElse k = "f"c Then Return True
        Return IsOp("("c)
    End Function

    Private Sub Expect(ByVal c As Char)
        If Not IsOp(c) Then Throw New FormatException("Tanda '" & c & "' tidak ditemukan (dekat '" & Cur().Text & "')")
        pos += 1
    End Sub

    Private Function ParseExpr() As Node
        Dim left As Node = ParseTerm()
        While IsOp("+"c) OrElse IsOp("-"c)
            Dim plus As Boolean = IsOp("+"c)
            pos += 1
            Dim right As Node = ParseTerm()
            If plus Then left = Ad(left, right) Else left = Subt(left, right)
        End While
        Return left
    End Function

    Private Function ParseTerm() As Node
        Dim left As Node = ParseUnary()
        While True
            If IsOp("*"c) Then
                pos += 1
                left = Ml(left, ParseUnary())
            ElseIf IsOp("/"c) Then
                pos += 1
                left = Dv(left, ParseUnary())
            ElseIf StartsFactor() Then
                left = Ml(left, ParseUnary())
            Else
                Exit While
            End If
        End While
        Return left
    End Function

    Private Function ParseUnary() As Node
        If IsOp("-"c) Then
            pos += 1
            Return Ng(ParseUnary())
        End If
        If IsOp("+"c) Then
            pos += 1
            Return ParseUnary()
        End If
        Return ParsePower()
    End Function

    Private Function ParsePower() As Node
        Dim b As Node = ParseAtom()
        If IsOp("^"c) Then
            pos += 1
            Dim e As Node = ParseUnary()
            Return Pw(b, e)
        End If
        Return b
    End Function

    Private Function ParseAtom() As Node
        Dim t As Tok = Cur()
        Select Case t.Kind
            Case "n"c
                pos += 1
                Return NmR(t.Val)
            Case "i"c
                pos += 1
                If t.Text = "pi" Then Return Cs("pi")
                If t.Text = "e" Then Return Cs("e")
                Return Sy(t.Text)
            Case "f"c
                pos += 1
                Return ParseFunc(t.Text)
            Case "o"c
                If t.Text = "(" Then
                    pos += 1
                    Dim r As Node = ParseExpr()
                    Expect(")"c)
                    Return r
                End If
        End Select
        Throw New FormatException("Ekspresi tidak valid di dekat '" & t.Text & "'")
    End Function

    Private Function ParseFunc(ByVal name As String) As Node
        Dim ex As Node = Nothing
        If IsOp("^"c) Then
            pos += 1
            ex = ParseUnary()
        End If
        Dim arg As Node
        If IsOp("("c) Then
            pos += 1
            arg = ParseExpr()
            Expect(")"c)
        Else
            arg = ParsePower()
        End If
        Dim r As Node = ApplyFn(name, arg)
        If ex IsNot Nothing Then r = Pw(r, ex)
        Return r
    End Function

    Private Function ApplyFn(ByVal name As String, ByVal arg As Node) As Node
        Select Case name
            Case "sqrt" : Return Pw(arg, Qn(1, 2))
            Case "exp" : Return Pw(Cs("e"), arg)
            Case "log", "ln" : Return Fx("ln", arg)
            Case "arcsin" : Return Fx("asin", arg)
            Case "arccos" : Return Fx("acos", arg)
            Case "arctan" : Return Fx("atan", arg)
        End Select
        Return Fx(name, arg)
    End Function
End Class


' ---------------------------------------------------------------------
'  Ekspor LaTeX
' ---------------------------------------------------------------------
Public Module LatexOut
    Public Function ToLatex(ByVal n As Node) As String
        Return LP(n, 0)
    End Function

    Private Function LP(ByVal n As Node, ByVal minPrec As Integer) As String
        Dim s As String = LRaw(n)
        If PrecOf(n) < minPrec Then Return "\left(" & s & "\right)"
        Return s
    End Function

    Private Function LNum(ByVal r As Rat) As String
        If r.IsInt Then Return r.N.ToString(CultureInfo.InvariantCulture)
        Dim sg As String = ""
        If r.Sign < 0 Then sg = "-"
        Return sg & "\frac{" & Math.Abs(r.N).ToString(CultureInfo.InvariantCulture) & "}{" & r.D.ToString(CultureInfo.InvariantCulture) & "}"
    End Function

    Private Function LRaw(ByVal n As Node) As String
        Select Case n.Kind
            Case NK.Num
                Return LNum(n.Val)
            Case NK.Sym
                Return n.Name
            Case NK.Cst
                If n.Name = "pi" Then Return "\pi"
                Return "e"
            Case NK.Fn
                Return LFn(n)
            Case NK.Pow
                Return LPow(n)
            Case NK.Add
                Dim terms As List(Of Node) = OrderedTerms(n)
                Dim sb As New StringBuilder()
                For i As Integer = 0 To terms.Count - 1
                    Dim t As Node = terms(i)
                    If i = 0 Then
                        sb.Append(ToLatex(t))
                    ElseIf LeadNeg(t) Then
                        sb.Append(" - ").Append(LP(Ng(t), 2))
                    Else
                        sb.Append(" + ").Append(ToLatex(t))
                    End If
                Next
                Return sb.ToString()
            Case Else
                Return LMul(n)
        End Select
    End Function

    Private Function LFn(ByVal n As Node) As String
        Dim a As Node = n.Args(0)
        If n.Name.StartsWith("$hyp", StringComparison.Ordinal) Then
            Dim hp As Integer = AscW(n.Name(4)) - 48
            Dim hq As Integer = AscW(n.Name(6)) - 48
            Dim sa As New List(Of String)
            Dim sb2 As New List(Of String)
            For i As Integer = 0 To hp - 1
                sa.Add(ToLatex(n.Args(i)))
            Next
            For j As Integer = 0 To hq - 1
                sb2.Add(ToLatex(n.Args(hp + j)))
            Next
            Return "{}_{" & hp.ToString() & "}F_{" & hq.ToString() & "}\left(" & String.Join(", ", sa.ToArray()) & "; " & String.Join(", ", sb2.ToArray()) & "; " & ToLatex(n.Args(hp + hq)) & "\right)"
        End If
        Select Case n.Name
            Case "$int"
                Dim body As String = ToLatex(a)
                Dim vn As String = n.Args(1).Name
                If n.Args.Count = 4 Then Return "\int_{" & ToLatex(n.Args(2)) & "}^{" & ToLatex(n.Args(3)) & "} " & body & "\,d" & vn
                Return "\int " & body & "\,d" & vn
            Case "$par"
                Return "\left(" & ToLatex(a) & "\right)"
            Case "abs"
                Return "\left|" & ToLatex(a) & "\right|"
            Case "ln"
                If a.Kind = NK.Fn AndAlso a.Name = "abs" Then Return "\ln\left|" & ToLatex(a.Args(0)) & "\right|"
                Return "\ln\left(" & ToLatex(a) & "\right)"
            Case "sin", "cos", "tan", "cot", "sec", "csc", "sinh", "cosh", "tanh"
                Return "\" & n.Name & "\left(" & ToLatex(a) & "\right)"
            Case "asin", "acos", "atan"
                Return "\arc" & n.Name.Substring(1) & "\left(" & ToLatex(a) & "\right)"
            Case "erf", "erfi", "Si", "Ci", "Ei", "li"
                Return "\operatorname{" & n.Name & "}\left(" & ToLatex(a) & "\right)"
            Case "fresnelS"
                Return "S\left(" & ToLatex(a) & "\right)"
            Case "fresnelC"
                Return "C\left(" & ToLatex(a) & "\right)"
        End Select
        Return n.Name & "\left(" & ToLatex(a) & "\right)"
    End Function

    Private Function LPow(ByVal n As Node) As String
        Dim b As Node = n.Args(0)
        Dim e As Node = n.Args(1)
        If e.Kind = NK.Num Then
            If e.Val.N = 1 AndAlso e.Val.D = 2 Then Return "\sqrt{" & ToLatex(b) & "}"
            If e.Val.Sign < 0 Then
                Dim pe As Rat = -e.Val
                Dim den As Node
                If pe.IsOne Then den = b Else den = Pw(b, NmR(pe))
                Return "\frac{1}{" & ToLatex(den) & "}"
            End If
        End If
        If b.Kind = NK.Fn AndAlso IsIntNum(e) AndAlso e.Val.N > 0 Then
            Select Case b.Name
                Case "sin", "cos", "tan", "cot", "sec", "csc", "sinh", "cosh", "tanh", "ln"
                    Return "\" & b.Name & "^{" & e.Val.ToString() & "}\left(" & ToLatex(b.Args(0)) & "\right)"
            End Select
        End If
        Return LP(b, 4) & "^{" & ToLatex(e) & "}"
    End Function

    Private Function StartsDigit(ByVal f As Node) As Boolean
        Return f.Kind = NK.Num OrElse (f.Kind = NK.Pow AndAlso f.Args(0).Kind = NK.Num)
    End Function

    Private Function LMul(ByVal n As Node) As String
        Dim c As Rat = Rat.One
        Dim idx As Integer = 0
        If n.Args(0).Kind = NK.Num Then
            c = n.Args(0).Val
            idx = 1
        End If
        Dim numS As New List(Of String)
        Dim numD As New List(Of Boolean)
        Dim numR As New List(Of Integer)
        Dim denS As New List(Of String)
        Dim denRaw As New List(Of String)
        Dim numRaw As New List(Of String)
        For i As Integer = idx To n.Args.Count - 1
            Dim f As Node = n.Args(i)
            If f.Kind = NK.Pow AndAlso f.Args(1).Kind = NK.Num AndAlso f.Args(1).Val.Sign < 0 Then
                Dim pe As Rat = -f.Args(1).Val
                Dim dn As Node
                If pe.IsOne Then dn = f.Args(0) Else dn = Pw(f.Args(0), NmR(pe))
                denS.Add(LP(dn, 3))
                denRaw.Add(ToLatex(dn))
            Else
                numRaw.Add(ToLatex(f))
                numS.Add(LP(f, 3))
                numD.Add(StartsDigit(f))
                numR.Add(FactorRank(f))
            End If
        Next
        Dim cn As Long = Math.Abs(c.N)
        Dim sb As New StringBuilder()
        Dim first As Boolean = True
        If numS.Count = 0 Then
            sb.Append(cn.ToString(CultureInfo.InvariantCulture))
        Else
            If cn <> 1 Then
                sb.Append(cn.ToString(CultureInfo.InvariantCulture))
                first = False
            End If
            For r As Integer = 0 To 4
                For i As Integer = 0 To numS.Count - 1
                    If numR(i) <> r Then Continue For
                    If Not first Then
                        If numD(i) Then sb.Append("\cdot ") Else sb.Append(" ")
                    End If
                    sb.Append(numS(i))
                    first = False
                Next
            Next
        End If
        Dim res As String = sb.ToString()
        Dim hasFrac As Boolean = denS.Count > 0 OrElse c.D <> 1
        If hasFrac AndAlso numS.Count = 1 AndAlso cn = 1 Then res = numRaw(0)
        If hasFrac Then
            Dim denStr As String
            If denS.Count = 1 AndAlso c.D = 1 Then
                denStr = denRaw(0)
            Else
                If c.D <> 1 Then denS.Insert(0, c.D.ToString(CultureInfo.InvariantCulture))
                denStr = String.Join(" ", denS.ToArray())
            End If
            res = "\frac{" & res & "}{" & denStr & "}"
        End If
        If c.Sign < 0 Then res = "-" & res
        Return res
    End Function
End Module


' ---------------------------------------------------------------------
'  Fungsi khusus (numerik): erf, erfi, Fresnel S/C, Si, Ci, Ei, li
' ---------------------------------------------------------------------
Public Module SpecialFn
    Private Const EulerG As Double = 0.57721566490153286

    Public Function Erf(ByVal x As Double) As Double
        If Double.IsNaN(x) Then Return x
        Dim ax As Double = Math.Abs(x)
        If ax > 6.0 Then Return Math.Sign(x)
        If ax < 3.0 Then
            Dim term As Double = ax
            Dim sum As Double = ax
            Dim x2 As Double = ax * ax
            Dim n As Integer = 0
            Dim add As Double
            Do
                n += 1
                term = -term * x2 / n
                add = term / (2 * n + 1)
                sum += add
            Loop While Math.Abs(add) > 0.0000000000000001 * Math.Abs(sum) AndAlso n < 300
            Return Math.Sign(x) * 2.0 / Math.Sqrt(Math.PI) * sum
        End If
        Dim t As Double = ax
        For k As Integer = 80 To 1 Step -1
            t = ax + (k / 2.0) / t
        Next
        Dim erfc As Double = Math.Exp(-ax * ax) / Math.Sqrt(Math.PI) / t
        Return Math.Sign(x) * (1.0 - erfc)
    End Function

    Public Function Erfi(ByVal x As Double) As Double
        If Double.IsNaN(x) Then Return x
        Dim x2 As Double = x * x
        Dim term As Double = x
        Dim sum As Double = x
        Dim n As Integer = 0
        Dim add As Double
        Do
            n += 1
            term = term * x2 / n
            add = term / (2 * n + 1)
            sum += add
        Loop While Math.Abs(add) > 0.0000000000000001 * Math.Abs(sum) AndAlso n < 2000
        Return 2.0 / Math.Sqrt(Math.PI) * sum
    End Function

    Private Sub FresnelAux(ByVal z As Double, ByRef f As Double, ByRef g As Double)
        Dim w As Double = Math.PI * z * z
        Dim w2 As Double = w * w
        Dim tf As Double = 1.0
        Dim tg As Double = 1.0
        Dim sf As Double = 1.0
        Dim sg As Double = 1.0
        Dim lastF As Double = 1.0E+300
        Dim lastG As Double = 1.0E+300
        For m As Integer = 1 To 30
            Dim nf As Double = -tf * (4.0 * m - 3.0) * (4.0 * m - 1.0) / w2
            Dim ng As Double = -tg * (4.0 * m - 1.0) * (4.0 * m + 1.0) / w2
            If Math.Abs(nf) > lastF OrElse Math.Abs(ng) > lastG Then Exit For
            tf = nf
            tg = ng
            lastF = Math.Abs(nf)
            lastG = Math.Abs(ng)
            sf += nf
            sg += ng
            If lastF < 0.000000000000001 AndAlso lastG < 0.000000000000001 Then Exit For
        Next
        f = sf / (Math.PI * z)
        g = sg / (Math.PI * Math.PI * z * z * z)
    End Sub

    Public Function FresnelS(ByVal x As Double) As Double
        If Double.IsNaN(x) Then Return x
        Dim z As Double = Math.Abs(x)
        Dim res As Double
        If z <= 3.3 Then
            Dim hp As Double = Math.PI / 2.0
            Dim z4 As Double = z * z * z * z
            Dim a As Double = hp * z * z * z
            Dim sum As Double = a / 3.0
            For n As Integer = 1 To 200
                a = -a * hp * hp * z4 / ((2.0 * n) * (2.0 * n + 1.0))
                Dim add As Double = a / (4.0 * n + 3.0)
                sum += add
                If Math.Abs(add) < 0.0000000000000001 AndAlso n > 5 Then Exit For
            Next
            res = sum
        Else
            Dim f As Double
            Dim g As Double
            FresnelAux(z, f, g)
            Dim arg As Double = Math.PI * z * z / 2.0
            res = 0.5 - f * Math.Cos(arg) - g * Math.Sin(arg)
        End If
        Return Math.Sign(x) * res
    End Function

    Public Function FresnelC(ByVal x As Double) As Double
        If Double.IsNaN(x) Then Return x
        Dim z As Double = Math.Abs(x)
        Dim res As Double
        If z <= 3.3 Then
            Dim hp As Double = Math.PI / 2.0
            Dim z4 As Double = z * z * z * z
            Dim b As Double = z
            Dim sum As Double = z
            For n As Integer = 1 To 200
                b = -b * hp * hp * z4 / ((2.0 * n - 1.0) * (2.0 * n))
                Dim add As Double = b / (4.0 * n + 1.0)
                sum += add
                If Math.Abs(add) < 0.0000000000000001 AndAlso n > 5 Then Exit For
            Next
            res = sum
        Else
            Dim f As Double
            Dim g As Double
            FresnelAux(z, f, g)
            Dim arg As Double = Math.PI * z * z / 2.0
            res = 0.5 + f * Math.Sin(arg) - g * Math.Cos(arg)
        End If
        Return Math.Sign(x) * res
    End Function

    Private Sub SiCiAux(ByVal x As Double, ByRef f As Double, ByRef g As Double)
        Dim x2 As Double = x * x
        Dim tf As Double = 1.0
        Dim tg As Double = 1.0
        Dim sf As Double = 1.0
        Dim sg As Double = 1.0
        Dim lastF As Double = 1.0E+300
        Dim lastG As Double = 1.0E+300
        For m As Integer = 1 To 40
            Dim nf As Double = -tf * (2 * m - 1) * (2 * m) / x2
            Dim ng As Double = -tg * (2 * m) * (2 * m + 1) / x2
            If Math.Abs(nf) > lastF OrElse Math.Abs(ng) > lastG Then Exit For
            tf = nf
            tg = ng
            lastF = Math.Abs(nf)
            lastG = Math.Abs(ng)
            sf += nf
            sg += ng
            If lastF < 0.000000000000001 AndAlso lastG < 0.000000000000001 Then Exit For
        Next
        f = sf / x
        g = sg / x2
    End Sub

    Public Function Si(ByVal x As Double) As Double
        If Double.IsNaN(x) Then Return x
        Dim ax As Double = Math.Abs(x)
        Dim res As Double
        If ax <= 20.0 Then
            Dim term As Double = ax
            Dim sum As Double = ax
            Dim x2 As Double = ax * ax
            For n As Integer = 1 To 300
                term = -term * x2 / ((2.0 * n) * (2.0 * n + 1.0))
                Dim add As Double = term / (2.0 * n + 1.0)
                sum += add
                If Math.Abs(add) < 0.0000000000000001 AndAlso n > 5 Then Exit For
            Next
            res = sum
        Else
            Dim f As Double
            Dim g As Double
            SiCiAux(ax, f, g)
            res = Math.PI / 2.0 - f * Math.Cos(ax) - g * Math.Sin(ax)
        End If
        Return Math.Sign(x) * res
    End Function

    Public Function Ci(ByVal x As Double) As Double
        If Double.IsNaN(x) OrElse x <= 0.0 Then Return Double.NaN
        If x <= 20.0 Then
            Dim term As Double = 1.0
            Dim sum As Double = 0.0
            Dim x2 As Double = x * x
            For n As Integer = 1 To 300
                term = -term * x2 / ((2.0 * n - 1.0) * (2.0 * n))
                Dim add As Double = term / (2.0 * n)
                sum += add
                If Math.Abs(add) < 0.0000000000000001 AndAlso n > 5 Then Exit For
            Next
            Return EulerG + Math.Log(x) + sum
        End If
        Dim f As Double
        Dim g As Double
        SiCiAux(x, f, g)
        Return f * Math.Sin(x) - g * Math.Cos(x)
    End Function

    Public Function Ei(ByVal x As Double) As Double
        If Double.IsNaN(x) OrElse x = 0.0 Then Return Double.NaN
        If x > 700.0 Then Return Double.PositiveInfinity
        If x > 0.0 OrElse x >= -1.0 Then
            Dim term As Double = 1.0
            Dim sum As Double = 0.0
            For n As Integer = 1 To 2000
                term = term * x / n
                Dim add As Double = term / n
                sum += add
                If Math.Abs(add) < 0.0000000000000001 * Math.Abs(sum) AndAlso n > 5 Then Exit For
            Next
            Return EulerG + Math.Log(Math.Abs(x)) + sum
        End If
        Dim y As Double = -x
        Dim b As Double = y + 1.0
        Dim c As Double = 1.0E+300
        Dim d As Double = 1.0 / b
        Dim h As Double = d
        For i As Integer = 1 To 300
            Dim a As Double = -1.0 * i * i
            b += 2.0
            d = 1.0 / (a * d + b)
            c = b + a / c
            Dim del As Double = c * d
            h *= del
            If Math.Abs(del - 1.0) < 0.000000000000001 Then Exit For
        Next
        Return -h * Math.Exp(-y)
    End Function

    Private ReadOnly GLx() As Double = {0.0, 0.53846931010568311, -0.53846931010568311, 0.906179845938664, -0.906179845938664}
    Private ReadOnly GLw() As Double = {0.56888888888888889, 0.47862867049936647, 0.47862867049936647, 0.23692688505618909, 0.23692688505618909}

    ' integral f pada [0,1] dengan Gauss-Legendre 5 titik per panel
    Private Function Quad01(ByVal f As Func(Of Double, Double), ByVal panels As Integer) As Double
        Dim h As Double = 1.0 / panels
        Dim sum As Double = 0
        For k As Integer = 0 To panels - 1
            Dim c As Double = (k + 0.5) * h
            For i As Integer = 0 To 4
                sum += GLw(i) * f(c + 0.5 * h * GLx(i))
            Next
        Next
        Return sum * 0.5 * h
    End Function

    ' cari q sehingga q*nn bilangan bulat (substitusi u = tau^(1/q) menghaluskan integran di 0)
    Private Sub Smooth(ByVal nn As Double, ByRef q As Integer, ByRef m As Double)
        For k As Integer = 1 To 36
            Dim mk As Double = k * nn
            If Math.Abs(mk - Math.Round(mk)) < 0.000000001 AndAlso Math.Round(mk) >= 1.0 Then
                q = k
                m = Math.Round(mk)
                Return
            End If
        Next
        q = 1
        m = nn
    End Sub

    ' pFq(a; b; z): deret langsung bila stabil, selain itu integral numerik untuk keluarga sin/cos/exp(x^n)
    Public Function HypPFQ(ByVal av() As Double, ByVal bv() As Double, ByVal z As Double) As Double
        For Each t As Double In av
            If Double.IsNaN(t) Then Return Double.NaN
        Next
        For Each t As Double In bv
            If Double.IsNaN(t) Then Return Double.NaN
        Next
        If Double.IsNaN(z) OrElse Double.IsInfinity(z) Then Return Double.NaN
        Dim term As Double = 1.0
        Dim sum As Double = 1.0
        Dim maxT As Double = 1.0
        For k As Integer = 0 To 1500
            Dim ratio As Double = z / (k + 1.0)
            For i As Integer = 0 To av.Length - 1
                ratio *= (av(i) + k)
            Next
            For j As Integer = 0 To bv.Length - 1
                ratio /= (bv(j) + k)
            Next
            term *= ratio
            sum += term
            If Double.IsInfinity(sum) OrElse Double.IsNaN(sum) Then Exit For
            maxT = Math.Max(maxT, Math.Abs(term))
            If k > 5 AndAlso Math.Abs(term) < 0.0000000000000001 * Math.Abs(sum) Then Exit For
        Next
        If Not Double.IsInfinity(sum) AndAlso Not Double.IsNaN(sum) AndAlso maxT * 0.0000000000000002 < 0.00000000001 * Math.Max(1.0, Math.Abs(sum)) Then Return sum

        Dim eps As Double = 0.000000000001
        If av.Length = 1 AndAlso bv.Length = 2 AndAlso z < 0 AndAlso Math.Abs(bv(1) - (av(0) + 1.0)) < eps AndAlso av(0) > 0.5 Then
            Dim s As Double = 2.0 * Math.Sqrt(-z)
            If Math.Abs(bv(0) - 1.5) < eps Then
                Dim nn As Double = 1.0 / (2.0 * av(0) - 1.0)
                Dim q As Integer = 1
                Dim m As Double = nn
                Smooth(nn, q, m)
                Dim pc As Integer = CInt(Math.Min(40000.0, 30.0 + 2.0 * s * m))
                Dim qd As Double = q
                Dim mm As Double = m
                Return (nn + 1.0) / s * Quad01(Function(u As Double) Math.Sin(s * Math.Pow(u, mm)) * qd * Math.Pow(u, qd - 1.0), pc)
            ElseIf Math.Abs(bv(0) - 0.5) < eps Then
                Dim nn2 As Double = 1.0 / (2.0 * av(0))
                Dim q2 As Integer = 1
                Dim m2 As Double = nn2
                Smooth(nn2, q2, m2)
                Dim pc2 As Integer = CInt(Math.Min(40000.0, 30.0 + 2.0 * s * m2))
                Dim qd2 As Double = q2
                Dim mm2 As Double = m2
                Return Quad01(Function(u As Double) Math.Cos(s * Math.Pow(u, mm2)) * qd2 * Math.Pow(u, qd2 - 1.0), pc2)
            End If
        End If
        If av.Length = 1 AndAlso bv.Length = 1 AndAlso z < 0 AndAlso Math.Abs(bv(0) - (av(0) + 1.0)) < eps AndAlso av(0) > 0 Then
            Dim nn3 As Double = 1.0 / av(0)
            Dim q3 As Integer = 1
            Dim m3 As Double = nn3
            Smooth(nn3, q3, m3)
            Dim pc3 As Integer = CInt(Math.Min(40000.0, 30.0 + 2.0 * Math.Abs(z) * m3))
            Dim qd3 As Double = q3
            Dim mm3 As Double = m3
            Return Quad01(Function(u As Double) Math.Exp(z * Math.Pow(u, mm3)) * qd3 * Math.Pow(u, qd3 - 1.0), pc3)
        End If
        Return Double.NaN
    End Function

    Public Function Li(ByVal x As Double) As Double
        If Double.IsNaN(x) OrElse x <= 0.0 OrElse x = 1.0 Then Return Double.NaN
        Return Ei(Math.Log(x))
    End Function
End Module


' ---------------------------------------------------------------------
'  Deret Maclaurin (koefisien rasional) dan kuadratur numerik adaptif
' ---------------------------------------------------------------------
Public Module SeriesEngine

    Public Function MaclaurinCoeffs(ByVal n As Node, ByVal v As String, ByVal nt As Integer) As Rat()
        Try
            Return Ser(n, v, nt)
        Catch ex As OverflowException
            Return Nothing
        Catch ex As DivideByZeroException
            Return Nothing
        End Try
    End Function

    Private Function Zeros(ByVal nt As Integer) As Rat()
        Dim a(nt - 1) As Rat
        For i As Integer = 0 To nt - 1
            a(i) = Rat.Zero
        Next
        Return a
    End Function

    Private Function SAdd(ByVal a() As Rat, ByVal b() As Rat) As Rat()
        Dim r() As Rat = Zeros(a.Length)
        For i As Integer = 0 To a.Length - 1
            r(i) = a(i) + b(i)
        Next
        Return r
    End Function

    Private Function SScale(ByVal a() As Rat, ByVal c As Rat) As Rat()
        Dim r() As Rat = Zeros(a.Length)
        For i As Integer = 0 To a.Length - 1
            r(i) = a(i) * c
        Next
        Return r
    End Function

    Private Function SMul(ByVal a() As Rat, ByVal b() As Rat) As Rat()
        Dim r() As Rat = Zeros(a.Length)
        For i As Integer = 0 To a.Length - 1
            If a(i).IsZero Then Continue For
            For j As Integer = 0 To a.Length - 1 - i
                If Not b(j).IsZero Then r(i + j) = r(i + j) + a(i) * b(j)
            Next
        Next
        Return r
    End Function

    Private Function SInv(ByVal a() As Rat) As Rat()
        If a(0).IsZero Then Return Nothing
        Dim r() As Rat = Zeros(a.Length)
        r(0) = Rat.One / a(0)
        For k As Integer = 1 To a.Length - 1
            Dim sum As Rat = Rat.Zero
            For j As Integer = 1 To k
                sum = sum + a(j) * r(k - j)
            Next
            r(k) = -(sum * r(0))
        Next
        Return r
    End Function

    Private Function Ser(ByVal n As Node, ByVal v As String, ByVal nt As Integer) As Rat()
        Select Case n.Kind
            Case NK.Num
                Dim a() As Rat = Zeros(nt)
                a(0) = n.Val
                Return a
            Case NK.Sym
                If n.Name <> v OrElse nt < 2 Then Return Nothing
                Dim a() As Rat = Zeros(nt)
                a(1) = Rat.One
                Return a
            Case NK.Add
                Dim acc() As Rat = Zeros(nt)
                For Each t As Node In n.Args
                    Dim s() As Rat = Ser(t, v, nt)
                    If s Is Nothing Then Return Nothing
                    acc = SAdd(acc, s)
                Next
                Return acc
            Case NK.Mul
                Dim one() As Rat = Zeros(nt)
                one(0) = Rat.One
                Dim acc() As Rat = one
                For Each t As Node In n.Args
                    Dim s() As Rat = Ser(t, v, nt)
                    If s Is Nothing Then Return Nothing
                    acc = SMul(acc, s)
                Next
                Return acc
            Case NK.Pow
                Return SerPow(n, v, nt)
            Case NK.Fn
                Return SerFn(n, v, nt)
        End Select
        Return Nothing
    End Function

    ' sum_k c_k * u^k  (u tanpa suku konstan)
    Private Function Compose(ByVal u() As Rat, ByVal coef As Func(Of Integer, Rat)) As Rat()
        Dim nt As Integer = u.Length
        Dim pk() As Rat = Zeros(nt)
        pk(0) = Rat.One
        Dim res() As Rat = Zeros(nt)
        For k As Integer = 0 To nt - 1
            Dim c As Rat = coef(k)
            If Not c.IsZero Then res = SAdd(res, SScale(pk, c))
            pk = SMul(pk, u)
        Next
        Return res
    End Function

    Private Function SerPow(ByVal n As Node, ByVal v As String, ByVal nt As Integer) As Rat()
        Dim b As Node = n.Args(0)
        Dim ex As Node = n.Args(1)
        If b.Kind = NK.Cst AndAlso b.Name = "e" Then
            Dim u() As Rat = Ser(ex, v, nt)
            If u Is Nothing OrElse Not u(0).IsZero Then Return Nothing
            Dim fact As Rat = Rat.One
            Dim facts(nt - 1) As Rat
            For k As Integer = 0 To nt - 1
                If k > 0 Then fact = fact * New Rat(k, 1)
                facts(k) = Rat.One / fact
            Next
            Return Compose(u, Function(k As Integer) facts(k))
        End If
        If ex.Kind <> NK.Num Then Return Nothing
        Dim sb() As Rat = Ser(b, v, nt)
        If sb Is Nothing Then Return Nothing
        Dim er As Rat = ex.Val
        If er.IsInt Then
            Dim k0 As Long = Math.Abs(er.N)
            If k0 > 60 Then Return Nothing
            Dim one() As Rat = Zeros(nt)
            one(0) = Rat.One
            Dim pw() As Rat = one
            For i As Long = 1 To k0
                pw = SMul(pw, sb)
            Next
            If er.N < 0 Then Return SInv(pw)
            Return pw
        End If
        ' pangkat rasional: (c + w)^a = c^a (1 + w/c)^a, perlu c^a rasional
        Dim c0 As Rat = sb(0)
        If c0.Sign <= 0 Then Return Nothing
        Dim ca As Rat = RatPow(c0, er)
        If ca Is Nothing Then Return Nothing
        Dim uu() As Rat = SScale(sb, Rat.One / c0)
        uu(0) = Rat.Zero
        Dim bin(nt - 1) As Rat
        Dim cur As Rat = Rat.One
        For k As Integer = 0 To nt - 1
            If k > 0 Then cur = cur * (er - New Rat(k - 1, 1)) / New Rat(k, 1)
            bin(k) = cur
        Next
        Return SScale(Compose(uu, Function(k As Integer) bin(k)), ca)
    End Function

    Private Function SerFn(ByVal n As Node, ByVal v As String, ByVal nt As Integer) As Rat()
        Dim u() As Rat = Ser(n.Args(0), v, nt)
        If u Is Nothing Then Return Nothing
        Dim name As String = n.Name
        If name = "ln" Then
            If Not u(0).IsOne Then Return Nothing
            Dim w() As Rat = SScale(u, Rat.One)
            w(0) = Rat.Zero
            Return Compose(w, Function(k As Integer) If(k = 0, Rat.Zero, New Rat(If(k Mod 2 = 1, 1, -1), k)))
        End If
        If Not u(0).IsZero Then Return Nothing
        Dim facts(nt) As Rat
        Dim f As Rat = Rat.One
        For k As Integer = 0 To nt
            If k > 0 Then f = f * New Rat(k, 1)
            facts(k) = Rat.One / f
        Next
        Select Case name
            Case "sin"
                Return Compose(u, Function(k As Integer) If(k Mod 2 = 1, facts(k) * New Rat(If((k \ 2) Mod 2 = 0, 1, -1), 1), Rat.Zero))
            Case "cos"
                Return Compose(u, Function(k As Integer) If(k Mod 2 = 0, facts(k) * New Rat(If((k \ 2) Mod 2 = 0, 1, -1), 1), Rat.Zero))
            Case "sinh"
                Return Compose(u, Function(k As Integer) If(k Mod 2 = 1, facts(k), Rat.Zero))
            Case "cosh"
                Return Compose(u, Function(k As Integer) If(k Mod 2 = 0, facts(k), Rat.Zero))
            Case "atan"
                Return Compose(u, Function(k As Integer) If(k Mod 2 = 1, New Rat(If((k \ 2) Mod 2 = 0, 1, -1), k), Rat.Zero))
        End Select
        Return Nothing
    End Function

    Public Function SeriesValue(ByVal c() As Rat, ByVal x As Double) As Double
        Dim s As Double = 0
        Dim p As Double = 1
        For k As Integer = 0 To c.Length - 1
            s += c(k).ToDouble() * p
            p *= x
        Next
        Return s
    End Function
End Module

Public Module Quadrature
    Private ReadOnly XGK() As Double = {0.99145537112081264, 0.94910791234275852, 0.86486442335976907, 0.74153118559939444, 0.58608723546769113, 0.40584515137739717, 0.20778495500789847, 0.0}
    Private ReadOnly WGK() As Double = {0.022935322010529225, 0.063092092629978553, 0.10479001032225018, 0.14065325971552592, 0.16900472663926790, 0.19035057806478541, 0.20443294007529889, 0.20948214108472783}
    Private ReadOnly WG() As Double = {0.12948496616886969, 0.27970539148927667, 0.38183005050511894, 0.41795918367346939}

    Private Sub GK15(ByVal f As Func(Of Double, Double), ByVal a As Double, ByVal b As Double, ByRef resK As Double, ByRef errE As Double, ByRef bad As Boolean)
        Dim c As Double = 0.5 * (a + b)
        Dim h As Double = 0.5 * (b - a)
        Dim fc As Double = f(c)
        If Double.IsNaN(fc) OrElse Double.IsInfinity(fc) Then bad = True
        Dim rk As Double = fc * WGK(7)
        Dim rg As Double = fc * WG(3)
        For j As Integer = 0 To 6
            Dim dx As Double = h * XGK(j)
            Dim f1 As Double = f(c - dx)
            Dim f2 As Double = f(c + dx)
            If Double.IsNaN(f1) OrElse Double.IsInfinity(f1) OrElse Double.IsNaN(f2) OrElse Double.IsInfinity(f2) Then bad = True
            rk += WGK(j) * (f1 + f2)
            If (j Mod 2) = 1 Then rg += WG((j - 1) \ 2) * (f1 + f2)
        Next
        resK = rk * h
        errE = Math.Abs((rk - rg) * h)
    End Sub

    ' integral f pada [a, b]; ok = False bila ada nilai tak terhingga/tak terdefinisi atau tidak konvergen
    Public Function Integrate(ByVal f As Func(Of Double, Double), ByVal a As Double, ByVal b As Double, ByRef errEst As Double, ByRef ok As Boolean) As Double
        ok = True
        errEst = 0
        If a = b Then Return 0
        Dim segA As New List(Of Double)
        Dim segB As New List(Of Double)
        Dim segI As New List(Of Double)
        Dim segE As New List(Of Double)
        Dim bad As Boolean = False
        Dim n0 As Integer = 8
        For i As Integer = 0 To n0 - 1
            Dim lo As Double = a + (b - a) * i / n0
            Dim hi As Double = a + (b - a) * (i + 1) / n0
            Dim r As Double
            Dim er As Double
            GK15(f, lo, hi, r, er, bad)
            segA.Add(lo)
            segB.Add(hi)
            segI.Add(r)
            segE.Add(er)
        Next
        If bad Then
            ok = False
            Return Double.NaN
        End If
        Dim iter As Integer = 0
        While iter < 3000
            Dim tot As Double = 0
            Dim terr As Double = 0
            Dim worst As Integer = 0
            For i As Integer = 0 To segI.Count - 1
                tot += segI(i)
                terr += segE(i)
                If segE(i) > segE(worst) Then worst = i
            Next
            errEst = terr
            If terr <= 0.0000000001 * Math.Max(1.0, Math.Abs(tot)) Then Return tot
            Dim lo2 As Double = segA(worst)
            Dim hi2 As Double = segB(worst)
            Dim mid As Double = 0.5 * (lo2 + hi2)
            If mid = lo2 OrElse mid = hi2 Then Exit While
            Dim r1 As Double
            Dim e1 As Double
            Dim r2 As Double
            Dim e2 As Double
            GK15(f, lo2, mid, r1, e1, bad)
            GK15(f, mid, hi2, r2, e2, bad)
            If bad Then
                ok = False
                Return Double.NaN
            End If
            segB(worst) = mid
            segI(worst) = r1
            segE(worst) = e1
            segA.Add(mid)
            segB.Add(hi2)
            segI.Add(r2)
            segE.Add(e2)
            iter += 1
        End While
        Dim total As Double = 0
        For i As Integer = 0 To segI.Count - 1
            total += segI(i)
        Next
        If errEst > 0.000001 * Math.Max(1.0, Math.Abs(total)) Then ok = False
        Return total
    End Function
End Module
