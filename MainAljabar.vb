Option Strict On
Option Infer On
Imports System
Imports System.Drawing
Imports System.Windows.Forms

Public NotInheritable Class AljabarForm
    Inherits Form

    Public Sub New()
        Text = "Solver Aljabar"
        ClientSize = New Size(900, 700)
        Font = New Font("Segoe UI", 10.0F)
        Dim top As New Panel() With {.Dock = DockStyle.Top, .Width = 900, .Height = 120}
        Dim inp As New TextBox() With {.Multiline = True, .AcceptsReturn = True, .Font = New Font("Consolas", 12.0F)}
        inp.Text = "x^2 - 5x + 6 = 0"
        inp.SetBounds(12, 30, 740, 80)
        inp.Anchor = AnchorStyles.Left Or AnchorStyles.Right Or AnchorStyles.Top
        Dim hint As New Label() With {.AutoSize = True, .Text = "Ekspresi, persamaan dalam x, atau sistem linear (satu persamaan per baris)"}
        hint.Location = New Point(12, 6)
        Dim btn As New Button() With {.Text = "Selesaikan"}
        btn.SetBounds(766, 30, 120, 36)
        btn.Anchor = AnchorStyles.Top Or AnchorStyles.Right
        Dim view As New MathView() With {.Dock = DockStyle.Fill}
        top.Controls.AddRange(New Control() {hint, inp, btn})
        Controls.Add(view)
        Controls.Add(top)
        AddHandler btn.Click, Sub(s, e) view.ShowReport(Aljabar.Solve(inp.Text))
    End Sub
End Class

Public Module ProgramAljabar
    <STAThread()> Public Sub Main()
        Application.EnableVisualStyles()
        Application.Run(New AljabarForm())
    End Sub
End Module
