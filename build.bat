@echo off
rem ============================================================
rem  Kompilasi Solver Integral dengan vbc.exe bawaan Windows
rem  (tidak perlu Visual Studio / SDK apa pun)
rem ============================================================
setlocal
set "VBC=%windir%\Microsoft.NET\Framework64\v4.0.30319\vbc.exe"
if not exist "%VBC%" set "VBC=%windir%\Microsoft.NET\Framework\v4.0.30319\vbc.exe"
if not exist "%VBC%" (
    echo vbc.exe tidak ditemukan. Aktifkan fitur .NET Framework 4.x di Windows.
    exit /b 1
)
cd /d "%~dp0"
"%VBC%" /nologo /target:winexe /optimize+ /utf8output /win32icon:app.ico /out:SolverIntegral.exe /reference:System.dll,System.Core.dll,System.Drawing.dll,System.Windows.Forms.dll Engine.vb Report.vb MathRender.vb Solver.vb UI.vb
if errorlevel 1 (
    echo.
    echo Kompilasi GAGAL.
    exit /b 1
)
echo.
echo Berhasil: SolverIntegral.exe
endlocal
