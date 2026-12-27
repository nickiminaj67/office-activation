@echo off
setlocal EnableExtensions DisableDelayedExpansion
title Office Activation Kit
pushd "%~dp0" >nul 2>&1
set "KIT=%~dp0"
set "PS1=%KIT%scripts"

if not exist "%PS1%\Install-OfficeHook.ps1" goto :missing_files

set "ACTION=%~1"
if "%ACTION%"=="" goto :menu

if /i "%ACTION%"=="/?" goto :usage
if /i "%ACTION%"=="/help" goto :usage
if /i "%ACTION%"=="-h" goto :usage
if /i "%ACTION%"=="/status" goto :arg_status
if /i "%ACTION%"=="/installoffice" goto :arg_admin
if /i "%ACTION%"=="/setedition" goto :arg_admin
if /i "%ACTION%"=="/ohook" goto :arg_admin
if /i "%ACTION%"=="/uninstallhook" goto :arg_admin
goto :usage

:: ============================================================ modo com argumento

:arg_status
call :act_status
goto :quit

:arg_admin
call :elevate_if_needed %*
if errorlevel 2 goto :elev_cancel_arg
if errorlevel 1 goto :quit
if /i "%ACTION%"=="/installoffice" call :act_installoffice
if /i "%ACTION%"=="/setedition" call :act_setedition
if /i "%ACTION%"=="/ohook" call :act_ohook
if /i "%ACTION%"=="/uninstallhook" call :act_uninstallhook
goto :arg_end

:arg_end
echo.
echo   Pressione qualquer tecla para sair...
pause >nul
goto :quit

:elev_cancel_arg
echo.
echo   Elevacao cancelada pelo usuario.
echo.
goto :quit

:: ============================================================ menu interativo

:menu
title Office Activation Kit
cls
call :banner
fltmc >nul 2>&1
if errorlevel 1 goto :menu_nonadmin
echo    Modo: Administrador
goto :menu_list

:menu_nonadmin
echo    Modo: usuario comum  ^(acoes administrativas vao pedir UAC^)

:menu_list
echo.
echo    Activation / Setup Methods:
echo.
echo      [1] Install Office        - Home2024Retail ^(ODT oficial / Office CDN^)
echo      [2] Set Office Edition    - troca a edicao instalada para Home2024Retail
echo      [3] Activate Office       - Ohook ^(licenca + hook sppc.dll^)
echo      [4] Uninstall Ohook       - remove os arquivos do hook
echo      [5] Check Status          - diagnostico: Office, hook, licenca
echo.
echo      [0] Exit
echo.
echo   __________________________________________________________________________
echo.
echo    Choose a menu option using your keyboard [1,2,3,4,5,0] :
echo.
choice /C 123450 /N
set "SEL=%errorlevel%"
if "%SEL%"=="1" goto :menu_installoffice
if "%SEL%"=="2" goto :menu_setedition
if "%SEL%"=="3" goto :menu_ohook
if "%SEL%"=="4" goto :menu_uninstallhook
if "%SEL%"=="5" goto :menu_status
goto :quit

:menu_installoffice
title Office Activation Kit - Install Office
call :elevate_if_needed /InstallOffice
if errorlevel 2 goto :elev_cancel_menu
if errorlevel 1 goto :quit
cls
call :act_installoffice
goto :after_menu

:menu_setedition
title Office Activation Kit - Set Office Edition
call :elevate_if_needed /SetEdition
if errorlevel 2 goto :elev_cancel_menu
if errorlevel 1 goto :quit
cls
call :act_setedition
goto :after_menu

:menu_ohook
title Office Activation Kit - Activate Office (Ohook)
call :elevate_if_needed /Ohook
if errorlevel 2 goto :elev_cancel_menu
if errorlevel 1 goto :quit
cls
call :act_ohook
goto :after_menu

:menu_uninstallhook
title Office Activation Kit - Uninstall Ohook
call :elevate_if_needed /UninstallHook
if errorlevel 2 goto :elev_cancel_menu
if errorlevel 1 goto :quit
cls
call :act_uninstallhook
goto :after_menu

:menu_status
title Office Activation Kit - Status
cls
call :act_status
goto :after_menu

:after_menu
echo.
echo   Pressione qualquer tecla para voltar ao menu...
pause >nul
goto :menu

:elev_cancel_menu
echo.
echo   Elevacao cancelada pelo usuario.
echo.
pause
goto :menu

:: ============================================================ acoes

:act_installoffice
echo.
echo   ============================================================
echo    [Install Office] ODT oficial - Home2024Retail
echo   ============================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%\Install-Office.ps1"
exit /b 0

:act_setedition
echo.
echo   ============================================================
echo    [Set Office Edition] alvo: Home2024Retail
echo   ============================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%\Set-OfficeEdition.ps1"
exit /b 0

:act_ohook
echo.
echo   ============================================================
echo    [Activate Office] Ohook - licenca + chave + hook sppc.dll
echo   ============================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%\Install-OfficeHook.ps1"
exit /b 0

:act_uninstallhook
echo.
echo   ============================================================
echo    [Uninstall Ohook] remove sppc*.dll de vfs\System*
echo   ============================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%\Uninstall-OfficeHook.ps1"
exit /b 0

:act_status
powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%\Test-OfficeStatus.ps1"
exit /b 0

:: ============================================================ auxiliares

goto :eof

:elevate_if_needed
fltmc >nul 2>&1
if not errorlevel 1 exit /b 0
echo.
echo   Solicitando privilegios de administrador ^(UAC^)...
set "OFFICEKIT_SELF=%~f0"
set "OFFICEKIT_ARGS=%*"
powershell -NoProfile -ExecutionPolicy Bypass -Command "try { if ($env:OFFICEKIT_ARGS) { Start-Process -FilePath $env:OFFICEKIT_SELF -ArgumentList $env:OFFICEKIT_ARGS -Verb RunAs } else { Start-Process -FilePath $env:OFFICEKIT_SELF -Verb RunAs } } catch { exit 2 }"
if errorlevel 2 exit /b 2
exit /b 1

:banner
echo.
echo   __________________________________________________________________________
echo.
echo                     Office Activation Kit   [Windows 10/11 - Office C2R]
echo                      https://github.com/nickiminaj67/office-activation
echo   __________________________________________________________________________
goto :eof

:usage
echo.
echo   Office Activation Kit - uso:
echo.
echo     Activate.cmd                 Menu interativo ^(recomendado^)
echo     Activate.cmd /InstallOffice Instala o Office Home2024Retail via ODT
echo     Activate.cmd /SetEdition    Define a edicao para Home2024Retail
echo     Activate.cmd /Ohook         Instala a ativacao Ohook
echo     Activate.cmd /UninstallHook Remove a ativacao Ohook
echo     Activate.cmd /Status        Diagnostico ^(nao precisa admin^)
echo     Activate.cmd /Help          Esta ajuda
echo.
goto :quit

:missing_files
echo.
echo   [ERRO] Kit incompleto: nao achei "%PS1%\Install-OfficeHook.ps1".
echo   Extraia o repositorio inteiro ^(Activate.cmd + scripts\^) e rode novamente.
echo.
pause
goto :quit

:quit
popd >nul 2>&1
endlocal
exit /b 0
