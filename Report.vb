Option Explicit On
Option Strict On
Option Infer On

Imports System
Imports Microsoft.VisualBasic
Imports System.Collections.Generic
Imports System.Globalization
Imports System.Text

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
                    sb.Append("   " & ln.PlainText()).Append(nl)
                Case Else
                    sb.Append(ln.PlainText()).Append(nl)
            End Select
        Next
        Return sb.ToString()
    End Function
End Class
