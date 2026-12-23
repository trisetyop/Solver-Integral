Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualBasic
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Text
Imports System.Text.RegularExpressions

' =====================================================================
'  Model laporan: baris-baris berisi potongan teks dan rumus (Node)
' =====================================================================

Public NotInheritable Class Seg
    Public ReadOnly Text As String
    Public ReadOnly Math As Node
    Public Sub New(ByVal t As String, ByVal m As Node)
        Text = t
        Math = m
    End Sub
    Public ReadOnly Property IsMath As Boolean
        Get
            Return Math IsNot Nothing
        End Get
    End Property
End Class

Public Enum LK
    Title
    Heading
    Stp
    Result
    Warn
    Plain
    Blank
End Enum

Public NotInheritable Class RLine
    Public ReadOnly Kind As LK
    Public ReadOnly Level As Integer
    Public Number As Integer
    Public ReadOnly Segs As List(Of Seg)

    Public Sub New(ByVal k As LK, ByVal lv As Integer, ByVal sg As List(Of Seg))
        Kind = k
        Level = lv
        Segs = sg
    End Sub

    Public Function PlainText() As String
        Dim sb As New StringBuilder()
        For Each s As Seg In Segs
            If s.IsMath Then sb.Append(Fmt(s.Math)) Else sb.Append(s.Text)
        Next
        Return sb.ToString()
    End Function
End Class

' Penampung node: teks berisi penanda khusus yang menunjuk ke sebuah rumus
Public NotInheritable Class TokenBag
    Private ReadOnly nodes As New List(Of Node)

    Public Function Add(ByVal n As Node) As String
        nodes.Add(n)
        Return ChrW(1) & (nodes.Count - 1).ToString(CultureInfo.InvariantCulture) & ChrW(2)
    End Function

    Public Function Split(ByVal text As String) As List(Of Seg)
        Dim res As New List(Of Seg)
        Dim sb As New StringBuilder()
        Dim i As Integer = 0
        While i < text.Length
            If text(i) = ChrW(1) Then
                Dim j As Integer = text.IndexOf(ChrW(2), i)
                If sb.Length > 0 Then
                    res.Add(New Seg(sb.ToString(), Nothing))
                    sb.Length = 0
                End If
                res.Add(New Seg(Nothing, nodes(Integer.Parse(text.Substring(i + 1, j - i - 1), CultureInfo.InvariantCulture))))
                i = j + 1
            Else
                sb.Append(text(i))
                i += 1
            End If
        End While
        If sb.Length > 0 Then res.Add(New Seg(sb.ToString(), Nothing))
        Return res
    End Function
End Class

Public NotInheritable Class Report
    Public ReadOnly Lines As New List(Of RLine)
    Public ResultLatex As String = ""
    Public ResultPlain As String = ""
    Public Solved As Boolean = False

    Public Function ToPlain() As String
        Dim sb As New StringBuilder()
        Dim nl As String = vbCrLf
        For Each ln As RLine In Lines
            Select Case ln.Kind
                Case LK.Blank
                    sb.Append(nl)
                Case LK.Stp
                    If ln.Level = 0 Then
                        sb.Append("Langkah " & ln.Number & ": " & ln.PlainText()).Append(nl)
                    Else
                        sb.Append(New String(" "c, 4 * ln.Level) & "- " & ln.PlainText()).Append(nl)
                    End If
                Case LK.Result, LK.Plain
                    sb.Append("   " & New String(" "c, 4 * ln.Level) & ln.PlainText()).Append(nl)
                Case Else
                    sb.Append(ln.PlainText()).Append(nl)
            End Select
        Next
        Return sb.ToString()
    End Function
End Class

' =====================================================================
'  Trik kreatif: akar bertingkat tak hingga, mis. sqrt(a sqrt(a sqrt(a...)))
' =====================================================================
Public Module Kreatif
    Private Const Pola As String = "sqrt\(?(?<a>\([^()]*\)|[^()+*=;\r\n-]+?)(?<op>[*+-]?)(?:sqrt\(?\k<a>\k<op>)+(?:sqrt\(?(?:\k<a>\k<op>)?)?\.{2,}\)*"

    ' mengganti pola di "input" dengan bentuk tertutupnya; mengembalikan baris penjelasan
    Public Function Ubah(ByRef input As String) As List(Of String)
        Dim info As New List(Of String)
        Dim t As String = input.Replace(ChrW(&H2026).ToString(), "...").Replace(ChrW(&H221A).ToString(), "sqrt").Replace("akar", "sqrt")
        t = t.Replace(" ", "").Replace(ChrW(9).ToString(), "")
        If Not Regex.IsMatch(t, Pola) Then Return info
        Dim lines As String() = t.Split(New Char() {";"c, ChrW(10), ChrW(13)}, StringSplitOptions.RemoveEmptyEntries)
        For i As Integer = 0 To lines.Length - 1
            Dim m As Match = Regex.Match(lines(i), Pola)
            While m.Success
                Dim a As String = m.Groups("a").Value
                Dim op As String = m.Groups("op").Value
                ' kurung tutup berlebih milik ekspresi di luar pola
                Dim lebih As Integer = Math.Max(0, m.Value.Split(")"c).Length - m.Value.Split("("c).Length)
                Dim kiri As String = lines(i).Substring(0, m.Index)
                Dim kanan As String = New String(")"c, lebih) & lines(i).Substring(m.Index + m.Length)
                Dim tanda As String = If(op = "+" OrElse op = "-", op, ChrW(&HB7).ToString())
                Dim persamaan As String = "y^2 = " & a & " " & tanda & " y"
                info.Add("Misalkan y = " & ChrW(&H221A) & "(" & a & " " & tanda & " " & ChrW(&H221A) & "(" & a & " " & tanda & " ...)). Karena tak hingga, bagian di dalam akar pertama sama dengan y lagi")
                info.Add("Jadi y = " & ChrW(&H221A) & "(" & a & " " & tanda & " y). Kuadratkan: " & persamaan)

                Dim k As String = Nothing
                If kiri = "" AndAlso Regex.IsMatch(kanan, "^=[0-9./]+$") Then k = kanan.Substring(1)
                If kanan = "" AndAlso Regex.IsMatch(kiri, "^[0-9./]+=$") Then k = kiri.TrimEnd("="c)
                If k IsNot Nothing Then
                    ' persamaan "akar tak hingga = k": langsung ganti y dengan k
                    lines(i) = "(" & k & ")^2=(" & a & ")" & If(tanda = "+" OrElse tanda = "-", tanda, "*") & "(" & k & ")"
                    info.Add("Diketahui y = " & k & ", sehingga persamaannya menjadi " & lines(i))
                    If tanda <> "+" AndAlso tanda <> "-" Then info.Add("Berlaku untuk y > 0")
                    Exit While
                End If

                Dim hasil As String
                If op = "+" OrElse op = "-" Then
                    Dim s As String = If(op = "+", "1", "-1")
                    hasil = "((" & s & "+sqrt(1+4*(" & a & ")))/2)"
                    info.Add("Susun: y^2 " & If(op = "+", "-", "+") & " y - " & a & " = 0, lalu rumus abc. Ambil akar positif karena y tidak negatif: y = " & hasil)
                    info.Add("Syarat: " & a & " > 0 dan barisannya konvergen")
                Else
                    hasil = "(" & a & ")"
                    info.Add("y^2 - " & a & ChrW(&HB7) & "y = 0, maka y(y - " & a & ") = 0. Untuk " & a & " > 0 dipilih y = " & a)
                    info.Add("Cek lewat pangkat: " & a & "^(1/2 + 1/4 + 1/8 + ...) = " & a & "^1, karena deret geometrinya berjumlah 1")
                End If

                Dim angka As Double
                If Double.TryParse(a, NumberStyles.Float, CultureInfo.InvariantCulture, angka) AndAlso angka > 0 Then
                    Dim y As Double = 0
                    Dim suku As New List(Of String)
                    For n As Integer = 1 To 5
                        Dim isi As Double = If(n = 1, angka, If(op = "+", angka + y, If(op = "-", angka - y, angka * y)))
                        y = Math.Sqrt(Math.Max(0.0, isi))
                        suku.Add(y.ToString("0.####", CultureInfo.InvariantCulture))
                    Next
                    info.Add("Cek iterasi 5 suku pertama: " & String.Join(", ", suku.ToArray()))
                End If
                lines(i) = kiri & hasil & kanan
                m = Regex.Match(lines(i), Pola)
            End While
        Next
        input = String.Join(";", lines)
        Return info
    End Function
End Module
