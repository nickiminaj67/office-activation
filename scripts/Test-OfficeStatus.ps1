<#
.SYNOPSIS
    Diagnostico somente-leitura do Office Click-to-Run: instalacao, hook Ohook e licenca.

.DESCRIPTION
    Nao altera nada e nao precisa de administrador. Mostra:
      - versao do Windows (build/UBR), PowerShell e se a sessao e admin
      - Office C2R: pasta, plataforma (x86/x64), versao, produtos, canal, servico
      - presenca de Office UWP/MSIX da Microsoft Store (nao suportado pelo kit)
      - estado do hook Ohook (sppc.dll / symlink sppcs.dll) em vfs\System e vfs\SystemX86
      - licencas de Office no SoftwareLicensingProduct (LicenseStatus)

.EXAMPLE
    .\Test-OfficeStatus.ps1
#>
[CmdletBinding()]
param()

Set-StrictMode -Version 2
$ErrorActionPreference = 'Continue'

$OfficeAppId = '0ff1ce15-a989-479d-af46-f275c6370663'

function Get-PropVal {
    param($Obj, [string]$Name)
    if ($null -eq $Obj) { return $null }
    $p = $Obj.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $null
}

function Test-IsAdmin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-Sha256Hex {
    param([Parameter(Mandatory)] [byte[]]$Bytes)
    return ([BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($Bytes)) -replace '-')
}

# ------------------------------------------------------------------ Sistema
Write-Host ''
Write-Host '=== Sistema ===' -ForegroundColor White
$cv = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue
$prod = [string](Get-PropVal $cv 'ProductName')
$disp = [string](Get-PropVal $cv 'DisplayVersion')
$build = [string](Get-PropVal $cv 'CurrentBuildNumber')
$ubr = Get-PropVal $cv 'UBR'
if (-not $build) { $build = [string][Environment]::OSVersion.Version.Build }
Write-Host ("  Windows      : {0} {1} (build {2}.{3})  | SO {4} bits  | Admin: {5}" -f $prod, $disp, $build, $ubr, $(if ([Environment]::Is64BitOperatingSystem) { '64' } else { '32' }), $(if (Test-IsAdmin) { 'sim' } else { 'nao' }))
Write-Host ("  PowerShell   : {0} ({1})" -f $PSVersionTable.PSVersion, $PSVersionTable.PSEdition)

# ------------------------------------------------------------------ Office C2R
Write-Host ''
Write-Host '=== Office Click-to-Run ===' -ForegroundColor White
$infos = @()
foreach ($key in 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun') {
    if (-not (Test-Path -LiteralPath $key)) { continue }
    $cfg = Get-ItemProperty -LiteralPath (Join-Path $key 'Configuration') -ErrorAction SilentlyContinue
    if (-not $cfg) { continue }
    $ip = [string](Get-PropVal (Get-ItemProperty -LiteralPath $key -ErrorAction SilentlyContinue) 'InstallPath')
    $infos += [pscustomobject]@{
        RegKey      = $key
        InstallPath = $ip
        InstallRoot = $(if ($ip) { Join-Path $ip 'root' } else { '' })
        Platform    = [string](Get-PropVal $cfg 'Platform')
        Version     = [string](Get-PropVal $cfg 'VersionToReport')
        Culture     = [string](Get-PropVal $cfg 'ClientCulture')
        AudienceId  = [string](Get-PropVal $cfg 'AudienceId')
        AudienceData = [string](Get-PropVal $cfg 'AudienceData')
        ProductIds  = [string](Get-PropVal $cfg 'ProductReleaseIds')
    }
}

if ($infos.Count -eq 0) {
    Write-Host '  NAO ENCONTRADO: nenhuma instalacao Office Click-to-Run 16 no registro.' -ForegroundColor Yellow
} else {
    foreach ($i in $infos) {
        Write-Host ("  Instalacao   : {0}" -f $i.InstallPath)
        Write-Host ("  Plataforma   : {0}  |  Versao: {1}  |  Idioma: {2}" -f $i.Platform, $i.Version, $i.Culture)
        Write-Host ("  Produtos     : {0}" -f $i.ProductIds)
        Write-Host ("  Canal        : {0}  ({1})" -f $i.AudienceId, $i.AudienceData)
        Write-Host ("  Chave reg.   : {0}" -f $i.RegKey)
    }
}

$svc = Get-Service -Name 'ClickToRunSvc' -ErrorAction SilentlyContinue
if ($svc) { Write-Host ("  ClickToRunSvc: {0} ({1})" -f $svc.Status, $svc.StartType) } else { Write-Host '  ClickToRunSvc: nao encontrado' }

$uwp = @(Get-AppxPackage -Name 'Microsoft.Office.Desktop' -ErrorAction SilentlyContinue)
if ($uwp.Count -gt 0) {
    Write-Host '  Office UWP (Microsoft Store): ENCONTRADO -> NAO suportado por este kit (use Office Click-to-Run).' -ForegroundColor Yellow
} else {
    Write-Host '  Office UWP (Microsoft Store): nao encontrado'
}
$hub = @(Get-AppxPackage -Name 'Microsoft.MicrosoftOfficeHub' -ErrorAction SilentlyContinue)
if ($hub.Count -gt 0) { Write-Host '  Obs.: app "Microsoft 365 (Office)" (hub) presente - e apenas um painel, nao e o Office completo.' }

# ------------------------------------------------------------------ Hook Ohook
Write-Host ''
Write-Host '=== Hook (Ohook) ===' -ForegroundColor White
if ($infos.Count -eq 0) {
    Write-Host '  (sem Office C2R para verificar)'
} else {
    $anyHook = $false
    foreach ($i in $infos) {
        foreach ($vfs in 'System', 'SystemX86') {
            $dir = Join-Path $i.InstallRoot ("vfs\{0}" -f $vfs)
            $dll = Join-Path $dir 'sppc.dll'
            $lnk = Join-Path $dir 'sppcs.dll'
            $hasDll = Test-Path -LiteralPath $dll
            $hasLnk = Test-Path -LiteralPath $lnk
            if (-not $hasDll -and -not $hasLnk) { continue }
            $anyHook = $true
            Write-Host ("  {0}:" -f $dir)
            if ($hasDll) {
                try {
                    $bytes = [IO.File]::ReadAllBytes($dll)
                    Write-Host ("    sppc.dll  : {0} bytes  sha256={1}" -f $bytes.Length, (Get-Sha256Hex -Bytes $bytes))
                } catch { Write-Host ("    sppc.dll  : presente ({0})" -f $_.Exception.Message) }
            } else { Write-Host '    sppc.dll  : ausente' }
            if ($hasLnk) {
                $fi = Get-Item -LiteralPath $lnk -Force -ErrorAction SilentlyContinue
                $lt = [string](Get-PropVal $fi 'LinkType')
                $tg = ((Get-PropVal $fi 'Target') -join '')
                if ($lt) { Write-Host ("    sppcs.dll : {0} -> {1}" -f $lt, $tg) }
                else { Write-Host ("    sppcs.dll : arquivo comum ({0} bytes)" -f (Get-PropVal $fi 'Length')) }
            } else { Write-Host '    sppcs.dll : ausente' }
        }
    }
    if ($anyHook) { Write-Host '  Situacao     : HOOK PRESENTE (verifique acima se sppc.dll tem 9216 bytes)' }
    else { Write-Host '  Situacao     : hook NAO instalado (Office no estado original)' }
}

# ------------------------------------------------------------------ Licencas
Write-Host ''
Write-Host '=== Licencas de Office (SoftwareLicensingProduct) ===' -ForegroundColor White
$map = @{ 0 = 'Unlicensed'; 1 = 'Licensed'; 2 = 'OOB Grace'; 3 = 'OutOfTolerance Grace'; 4 = 'NonGenuine Grace'; 5 = 'Notification'; 6 = 'Extended Grace' }
try {
    $q = "ApplicationID='$OfficeAppId' AND PartialProductKey IS NOT NULL"
    $prods = @(Get-CimInstance -ClassName SoftwareLicensingProduct -Filter $q -ErrorAction Stop)
    if ($prods.Count -eq 0) { Write-Host '  nenhum produto Office com chave instalada.' }
    foreach ($p in $prods) {
        $st = [int]$p.LicenseStatus
        $stn = if ($map.ContainsKey($st)) { $map[$st] } else { "Status $st" }
        Write-Host ("  [{0}] {1}" -f $stn, $p.Name)
        Write-Host ("        {0}" -f $p.Description)
        Write-Host ("        chave: ...{0}  |  graca restante: {1} min  |  KMS: {2} ({3})" -f $p.PartialProductKey, $p.GracePeriodRemaining, $p.KeyManagementServiceName, $p.KeyManagementServicePort)
    }
} catch {
    Write-Host ("  Falha ao consultar SoftwareLicensingProduct: {0}" -f $_.Exception.Message) -ForegroundColor Yellow
}
Write-Host ''
