@echo off
setlocal
set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" set "CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if not exist "%CSC%" (
  echo ERROR: .NET Framework C# compiler was not found.
  exit /b 1
)
if not defined CROSSHAIR_EXCEL_PIA (
  for /d %%V in ("%WINDIR%\assembly\GAC_MSIL\Microsoft.Office.Interop.Excel\*") do if exist "%%~fV\Microsoft.Office.Interop.Excel.dll" set "CROSSHAIR_EXCEL_PIA=%%~fV\Microsoft.Office.Interop.Excel.dll"
)
if not defined CROSSHAIR_EXCEL_PIA (
  for /d %%V in ("%WINDIR%\Microsoft.NET\assembly\GAC_MSIL\Microsoft.Office.Interop.Excel\*") do if exist "%%~fV\Microsoft.Office.Interop.Excel.dll" set "CROSSHAIR_EXCEL_PIA=%%~fV\Microsoft.Office.Interop.Excel.dll"
)
if not exist "%CROSSHAIR_EXCEL_PIA%" (
  echo ERROR: Set CROSSHAIR_EXCEL_PIA to the installed Microsoft.Office.Interop.Excel.dll path.
  exit /b 1
)
set "OUTPUT=%~dp0excel-crosshair-0.4.1.exe"
set "TARGET=winexe"
set "EXTRA="
set "SOURCES="
if /i "%~1"=="startup-unit" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-startup-unit-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="program-first" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-program-first-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="test" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-smoke-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="profile" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-profile-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="load" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-load-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="large" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-large-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="probe" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-probe-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="recovery" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-recovery-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="verify" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-verify-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="startup" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-startup-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="launch" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-launch-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="caret" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-caret-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="gui-scroll" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-guiscroll-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="large-gui" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-guilarge-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="workbook" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-workbook-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="panel" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-panel-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="release" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-release-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="scroll" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-scroll-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="minimize" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-minimize-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="focus" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-focus-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="focus-unit" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-focus-unit-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%~1"=="edges" (
  set "TARGET=exe"
  set "OUTPUT=%TEMP%\excel-crosshair-edges-%RANDOM%-%RANDOM%.exe"
  set "EXTRA=/main:ExcelCrosshair.SmokeTests"
  set SOURCES="%~dp0tests\SmokeTests.cs" "%~dp0tests\GuiTests.cs" "%~dp0tests\WindowFollowTests.cs" "%~dp0tests\DragRenderTests.cs" "%~dp0tests\PerformanceTests.cs" "%~dp0tests\ExcelDiagnostics.cs" "%~dp0tests\StartupTests.cs" "%~dp0tests\NativeSelectionTests.cs" "%~dp0tests\ReleaseGeometryTests.cs" "%~dp0tests\ScrollContinuityTests.cs"
)
if /i "%TARGET%"=="exe" set SOURCES=%SOURCES% "%~dp0tests\FocusFeatureTests.cs" "%~dp0tests\FocusOptionsTests.cs" "%~dp0tests\MultiWorkbookTests.cs" "%~dp0tests\ViewportEdgeTests.cs" "%~dp0tests\ColdScrollTests.cs" "%~dp0tests\LiveScrollTrace.cs" "%~dp0tests\InteractionLoadTests.cs" "%~dp0tests\StartupRecoveryTests.cs"
if exist "%OUTPUT%" (
  echo ERROR: Output already exists. Preserve it and increment the version before another build.
  exit /b 1
)
"%CSC%" /nologo /codepage:65001 /target:%TARGET% /out:"%OUTPUT%" /win32icon:"%~dp0assets\crosshair.ico" %EXTRA% /r:System.dll /r:System.Core.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Runtime.Serialization.dll /r:System.Xml.dll /link:"%CROSSHAIR_EXCEL_PIA%" "%~dp0CrosshairDriver.cs" "%~dp0DragPreview.cs" "%~dp0Appearance.cs" "%~dp0SettingsWindow.cs" "%~dp0AboutWindow.cs" "%~dp0GuiContext.cs" "%~dp0OverlayPresenter.cs" "%~dp0ExcelReadScheduler.cs" "%~dp0StartupEnvironment.cs" "%~dp0NativeSelection.cs" "%~dp0FocusOptionsWindow.cs" "%~dp0WorkbookManager.cs" %SOURCES%
if errorlevel 1 exit /b 1
if /i "%~1"=="startup-unit" goto runStartupUnit
if /i "%~1"=="program-first" goto runProgramFirst
if /i "%~1"=="test" goto runTests
if /i "%~1"=="profile" goto runProfile
if /i "%~1"=="load" goto runLoad
if /i "%~1"=="large" goto runLarge
if /i "%~1"=="probe" goto runProbe
if /i "%~1"=="edges" goto runEdges
if /i "%~1"=="recovery" goto runRecovery
if /i "%~1"=="verify" goto runVerify
if /i "%~1"=="startup" goto runStartup
if /i "%~1"=="launch" goto runLaunch
if /i "%~1"=="caret" goto runCaret
if /i "%~1"=="gui-scroll" goto runGuiScroll
if /i "%~1"=="large-gui" goto runGuiLarge
if /i "%~1"=="workbook" goto runWorkbook
if /i "%~1"=="panel" goto runPanel
if /i "%~1"=="release" goto runRelease
if /i "%~1"=="scroll" goto runScroll
if /i "%~1"=="minimize" goto runMinimize
if /i "%~1"=="focus" goto runFocus
if /i "%~1"=="focus-unit" goto runFocusUnit
icacls "%OUTPUT%" /setintegritylevel M >nul
if errorlevel 1 exit /b 1
echo OK: %OUTPUT%
exit /b 0
:runTests
"%OUTPUT%"
goto finishCheck
:runProgramFirst
"%OUTPUT%" --program-first "%~2"
goto finishCheck
:runStartupUnit
"%OUTPUT%" --startup-recovery
goto finishCheck
:runProfile
"%OUTPUT%" --profile
goto finishCheck
:runLoad
if /i "%~2"=="pixels" (
  set "CROSSHAIR_TEST_SCROLL_CONTROLS=1"
  set "CROSSHAIR_TEST_PIXEL_INTERACTIVE=1"
  set "CROSSHAIR_TEST_SCROLL_WORKBOOK=%~3"
  goto runLoadCompare
)
if /i "%~2"=="controls" (
  set "CROSSHAIR_TEST_SCROLL_CONTROLS=1"
  set "CROSSHAIR_TEST_SCROLL_WORKBOOK=%~3"
  goto runLoadCompare
)
if /i "%~2"=="compare" goto runLoadCompare
"%OUTPUT%" --load-check
goto finishCheck
:runLoadCompare
"%OUTPUT%" --interaction-load-check
goto finishCheck
:runLarge
"%OUTPUT%" --large-workbook-check
goto finishCheck
:runGuiLarge
"%OUTPUT%" --gui-large-check
goto finishCheck
:runWorkbook
"%OUTPUT%" --gui-workbook-check "%~2"
goto finishCheck
:runProbe
if /i "%~2"=="bars" goto runScrollBars
if /i "%~2"=="trace" goto runScrollTrace
if /i "%~2"=="scroll" goto runScrollSnapshot
"%OUTPUT%" --excel-probe
goto finishCheck
:runScrollBars
"%OUTPUT%" --scroll-bars
goto finishCheck
:runScrollTrace
"%OUTPUT%" --scroll-trace
goto finishCheck
:runScrollSnapshot
"%OUTPUT%" --scroll-snapshot
goto finishCheck
:runEdges
"%OUTPUT%" --viewport-edges
goto finishCheck
:runRecovery
"%OUTPUT%" --recovery-check
goto finishCheck
:runVerify
"%OUTPUT%" --verify-running
goto finishCheck
:runStartup
"%OUTPUT%" --startup-check
goto finishCheck
:runLaunch
"%OUTPUT%" --launch-gui
goto finishCheck
:runCaret
"%OUTPUT%" --caret-probe
goto finishCheck
:runGuiScroll
"%OUTPUT%" --gui-scroll-check
goto finishCheck
:runPanel
"%OUTPUT%" --verify-panel
goto finishCheck
:runRelease
"%OUTPUT%" --release-geometry
goto finishCheck
:runScroll
"%OUTPUT%" --scroll-continuity
goto finishCheck
:runMinimize
"%OUTPUT%" --gui-minimize-check
goto finishCheck
:runFocus
"%OUTPUT%" --focus-workbooks
goto finishCheck
:runFocusUnit
"%OUTPUT%" --focus-features
goto finishCheck
:finishCheck
set "TEST_RESULT=%ERRORLEVEL%"
del /q "%OUTPUT%"
exit /b %TEST_RESULT%
