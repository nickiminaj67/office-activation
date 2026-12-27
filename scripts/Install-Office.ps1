<#
.SYNOPSIS
    Instala o Microsoft Office Click-to-Run (ex.: Home2024Retail) do zero via Office Deployment
    Tool oficial da Microsoft. Para Windows 10/11 recem-formatados.

.DESCRIPTION
    Baixa o Office Deployment Tool (ODT) do Microsoft Download Center (ou usa um arquivo local),
    gera o configuration.xml e executa "setup.exe /configure". Nada vem de terceiros: ODT e
    payloads sao da Microsoft (officecdn.microsoft.com).

    Se o Office C2R ja estiver instalado, use Set-OfficeEdition.ps1 para trocar a edicao.

.PARAMETER Edition
    ProductReleaseId a instalar. Default: Home2024Retail. (Ex.: HomeBusiness2024Retail, ProPlus2024Retail)

.PARAMETER Language
    Idioma. Default: pt-BR.

.PARAMETER Architecture
    x86 ou x64. Default: x64 em Windows 64 bits, x86 em Windows 32 bits.

.PARAMETER ExcludedApps
    Apps a excluir (IDs ODT), separados por virgula. Default: Groove,OneNote,OneDrive,Teams.

.PARAMETER WorkDir
    Pasta de trabalho para ODT/config/logs. Default: %ProgramData%\OfficeSetupKit

.PARAMETER OdtExe
    Caminho de um officedeploymenttool_*.exe ja baixado (pula o download do ODT).

.PARAMETER DryRun
    Mostra URL/configuracao e nao instala nada.

.EXAMPLE
    .\Install-Office.ps1 -DryRun
    .\Install-Office.ps1
    .\Install-Office.ps1 -Edition Home2024Retail -Language pt-BR -Architecture x86
#>
[CmdletBinding()]
param(
    [string]$Edition = 'Home2024Retail',
    [string]$Language = 'pt-BR',
    [ValidateSet('x86', 'x64')]
    [string]$Architecture = 'x64',
    [string]$ExcludedApps = 'Groove,OneNote,OneDrive,Teams',
    [string]$WorkDir = (Join-Path $env:ProgramData 'OfficeSetupKit'),
    [string]$OdtExe = '',
    [string]$OdtUrl = '',
    [switch]$DryRun
)

Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'

$script:OdtPage = 'https://www.microsoft.com/en-us/download/details.aspx?id=49117'

function Test-IsAdmin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-InstalledC2RProducts {
    $out = @()
    foreach ($key in 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun') {
        if (-not (Test-Path -LiteralPath $key)) { continue }
        $cfg = Get-ItemProperty -LiteralPath (Join-Path $key 'Configuration') -ErrorAction SilentlyContinue
        if ($cfg -and $cfg.ProductReleaseIds) {
            $out += @(([string]$cfg.ProductReleaseIds) -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        }
    }
    return $out
}

function Resolve-OdtUrl {
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $page = Invoke-WebRequest -Uri $script:OdtPage -UseBasicParsing -TimeoutSec 60
        $m = [regex]::Match([string]$page.Content, 'https://download\.microsoft\.com/download/[0-9a-fA-F\-]+/officedeploymenttool_\d+-\d+\.exe')
        if ($m.Success) { return $m.Value }
    } catch {
        Write-Warning ("Falha ao consultar a pagina do ODT: {0}" -f $_.Exception.Message)
    }
    throw "Nao foi possivel resolver a URL atual do ODT. Baixe manualmente em $($script:OdtPage) e passe -OdtExe <arquivo>."
}

function New-ConfigurationXml {
    param([string]$Edition, [string]$Language, [string]$Architecture, [string]$ExcludedApps)
    $excl = @($ExcludedApps -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
    $nl = "`r`n"
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<Configuration>')
    [void]$sb.AppendLine(("  <Add OfficeClientEdition=`"{0}`" Channel=`"Current`">" -f $Architecture))
    if ($excl.Count -gt 0) {
        [void]$sb.AppendLine(("    <Product ID=`"{0}`" Language=`"{1}`">" -f $Edition, $Language))
        foreach ($e in $excl) { [void]$sb.AppendLine(("      <ExcludeApp ID=`"{0}`" />" -f $e)) }
        [void]$sb.AppendLine('    </Product>')
    } else {
        [void]$sb.AppendLine(("    <Product ID=`"{0}`" Language=`"{1}`" />" -f $Edition, $Language))
    }
    [void]$sb.AppendLine('  </Add>')
    [void]$sb.AppendLine('  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />')
    [void]$sb.AppendLine('  <Property Name="SharedComputerLicensing" Value="0" />')
    [void]$sb.AppendLine('  <Property Name="PinIconsToTaskbar" Value="TRUE" />')
    [void]$sb.AppendLine('  <Display Level="Full" AcceptEULA="TRUE" />')
    [void]$sb.AppendLine('  <Logging Level="Standard" Path="%temp%" />')
    [void]$sb.AppendLine('</Configuration>')
    return $sb.ToString()
}

function Invoke-Main {
    if (-not [Environment]::Is64BitOperatingSystem -and $Architecture -eq 'x64') {
        throw 'Sistema operacional 32 bits: use -Architecture x86.'
    }
    if (-not $DryRun -and -not (Test-IsAdmin)) { throw 'Execute este script como Administrador.' }

    $installed = @(Get-InstalledC2RProducts)
    if ($installed.Count -gt 0) {
        throw ("Office Click-to-Run ja instalado ({0}). Use Set-OfficeEdition.ps1 para trocar a edicao." -f ($installed -join ', '))
    }

    $configPath = Join-Path $WorkDir 'configuration.xml'
    $xml = New-ConfigurationXml -Edition $Edition -Language $Language -Architecture $Architecture -ExcludedApps $ExcludedApps

    Write-Host ("Edicao       : {0}  |  Idioma: {1}  |  Arquitetura: {2}" -f $Edition, $Language, $Architecture)
    Write-Host ("Excluir apps : {0}" -f $ExcludedApps)
    Write-Host ("Pasta trab.  : {0}" -f $WorkDir)
    Write-Host '--- configuration.xml ---'
    Write-Host $xml.TrimEnd()

    $odt = ''
    if ($OdtExe) {
        if (-not (Test-Path -LiteralPath $OdtExe)) { throw "OdtExe nao encontrado: $OdtExe" }
        $odt = $OdtExe
    } else {
        $url = if ($OdtUrl) { $OdtUrl } else { Resolve-OdtUrl }
        Write-Host ("ODT URL      : {0}" -f $url)
    }

    if ($DryRun) { Write-Host 'DryRun: nada foi baixado/instalado.'; return }

    if (-not (Test-Path -LiteralPath $WorkDir)) { [void](New-Item -ItemType Directory -Path $WorkDir -Force) }
    $odtDir = Join-Path $WorkDir 'odt'
    if (-not (Test-Path -LiteralPath $odtDir)) { [void](New-Item -ItemType Directory -Path $odtDir -Force) }

    if (-not $odt) {
        $odt = Join-Path $WorkDir 'officedeploymenttool.exe'
        if (-not (Test-Path -LiteralPath $odt)) {
            Write-Host 'Baixando ODT...'
            [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
            Invoke-WebRequest -Uri $url -OutFile $odt -UseBasicParsing -TimeoutSec 300
        }
    }

    $setupExe = Join-Path $odtDir 'setup.exe'
    if (-not (Test-Path -LiteralPath $setupExe)) {
        Write-Host 'Extraindo ODT...'
        $p = Start-Process -FilePath $odt -ArgumentList ("/extract:`"{0}`"" -f $odtDir), '/quiet' -Wait -PassThru
        if ($p.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $setupExe)) {
            throw "Falha ao extrair o ODT (exit $($p.ExitCode))."
        }
    }

    [IO.File]::WriteAllText($configPath, $xml, (New-Object System.Text.UTF8Encoding($false)))
    Write-Host 'Iniciando instalacao (setup.exe /configure). Pode levar de 5 a 20 minutos...'
    $p2 = Start-Process -FilePath $setupExe -ArgumentList ("/configure `"{0}`"" -f $configPath) -Wait -PassThru
    Write-Host ("setup.exe terminou com exit code {0}" -f $p2.ExitCode)

    $now = @(Get-InstalledC2RProducts)
    if ($now -contains $Edition) {
        Write-Host ("OK: Office {0} instalado. Proximo passo: .\Install-OfficeHook.ps1" -f $Edition)
    } else {
        Write-Warning ("Instalacao nao confirmada no registro (produtos vistos: {0}). Veja os logs em %TEMP% e o Event Viewer." -f (($now -join ', ') -replace '^$', 'nenhum'))
    }
}

if ($MyInvocation.InvocationName -ne '.') { Invoke-Main }
