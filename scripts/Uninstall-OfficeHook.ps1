<#
.SYNOPSIS
    Remove a ativacao Ohook (arquivos do hook) de todas as instalacoes Office Click-to-Run 16.

.DESCRIPTION
    Apaga sppc*.dll de <Office>\root\vfs\System e <Office>\root\vfs\SystemX86 (DLL do hook e o
    symlink sppcs.dll), restaurando o estado original do Office. Nao desinstala o Office nem
    mexe em Windows. Compativel com Windows 10/11 e Office x86/x64.

.EXAMPLE
    .\Uninstall-OfficeHook.ps1
#>
[CmdletBinding()]
param()

Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'

function Test-IsAdmin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-OfficeRoots {
    $roots = @()
    foreach ($key in 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun') {
        if (-not (Test-Path -LiteralPath $key)) { continue }
        $ip = (Get-ItemProperty -LiteralPath $key -Name 'InstallPath' -ErrorAction SilentlyContinue).InstallPath
        if ($ip) { $roots += (Join-Path $ip 'root') }
    }
    return @($roots | Select-Object -Unique)
}

function Invoke-Main {
    if (-not (Test-IsAdmin)) { throw 'Execute este script como Administrador.' }

    $roots = Get-OfficeRoots
    if ($roots.Count -eq 0) { Write-Host 'Office Click-to-Run 16 nao encontrado.'; return }

    $removed = 0; $failed = $false
    foreach ($root in $roots) {
        foreach ($vfs in 'System', 'SystemX86') {
            $dir = Join-Path $root "vfs\$vfs"
            if (-not (Test-Path -LiteralPath $dir)) { continue }
            $files = @(Get-ChildItem -LiteralPath $dir -Filter 'sppc*.dll' -Force -ErrorAction SilentlyContinue)
            foreach ($f in $files) {
                # so mexe em arquivos nossos: sppc.dll (hook) e sppcs.dll (symlink). Qualquer sppcXXX.dll do Office original nao existe nessa pasta.
                if ($f.Name -in 'sppc.dll', 'sppcs.dll') {
                    try {
                        Remove-Item -LiteralPath $f.FullName -Force -ErrorAction Stop
                        $removed++
                        Write-Host ("Removido: {0}" -f $f.FullName)
                    } catch {
                        $failed = $true
                        Write-Warning ("Falha ao remover '{0}'. Feche os aplicativos do Office e tente de novo. ({1})" -f $f.FullName, $_.Exception.Message)
                    }
                }
            }
        }
    }

    if ($removed -eq 0 -and -not $failed) {
        Write-Host 'Ohook nao esta instalado (nenhum sppc.dll/sppcs.dll encontrado em vfs\System ou vfs\SystemX86).'
    } elseif ($failed) {
        throw 'Desinstalacao incompleta: alguns arquivos nao puderam ser removidos. Feche os apps do Office e rode novamente.'
    } else {
        Write-Host ("Desinstalacao concluida: {0} arquivo(s) removido(s). O Office voltara ao estado de licenca original." -f $removed)
    }
}

if ($MyInvocation.InvocationName -ne '.') { Invoke-Main }
