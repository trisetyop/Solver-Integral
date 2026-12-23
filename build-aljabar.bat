@echo off
cd /d "%~dp0"
set "VBC=%windir%\Microsoft.NET\Framework64\v4.0.30319\vbc.exe"
if not exist "%VBC%" set "VBC=%windir%\Microsoft.NET\Framework\v4.0.30319\vbc.exe"
"%VBC%" /nologo /target:winexe /optimize+ /utf8output /win32icon:app.ico /out:SolverAljabar.exe /main:ProgramAljabar /reference:System.dll,System.Core.dll,System.Drawing.dll,System.Windows.Forms.dll Engine.vb Report.vb MathRender.vb Solver.vb UI.vb Aljabar.vb MainAljabar.vb
pause
