<#
.SYNOPSIS
    Altera a edicao do Microsoft Office Click-to-Run instalado, de forma nao interativa.

.DESCRIPTION
    Reimplementacao propria (baseada na auditoria do MAS AIO 3.8, secao "Change Office Edition")
    do fluxo que usa o proprio OfficeClickToRun.exe local + CDN oficial da Microsoft.
    Nao baixa executaveis de terceiros; todos os parametros (plataforma, idioma, canal, versao)
    sao lidos do registro local.

    Modos:
      -ListAvailable   lista as edicoes disponiveis (lidas dos XMLs locais do Office) e sai.
      (padrao)         troca todas as edicoes instaladas pela edicao alvo (-Edition).
      -AddOnly         adiciona a edicao alvo sem remover as existentes.
      -DryRun          apenas mostra o comando que seria executado.

.EXAMPLE
    .\Set-OfficeEdition.ps1 -ListAvailable
    .\Set-OfficeEdition.ps1 -Edition Home2024Retail -ExcludedApps 'onenote,onedrive,teams'
    .\Set-OfficeEdition.ps1 -Edition Home2024Retail -DryRun
#>
[CmdletBinding()]
param(
    [string]$Edition = 'Home2024Retail',
    [string]$ExcludedApps = 'onenote,onedrive,teams',
    [string[]]$Languages = @(),
    [switch]$AddOnly,
    [switch]$ListAvailable,
    [switch]$DryRun
)

Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# Registro: localizar instalacao Click-to-Run e ler configuracao
# ---------------------------------------------------------------------------
function Get-PropVal {
    param($Obj, [string]$Name)
    if ($null -eq $Obj) { return $null }
    $p = $Obj.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $null
}

function Get-C2RInfo {
    $candidates = @(
        'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun',
        'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun'
    )
    foreach ($key in $candidates) {
        if (-not (Test-Path -LiteralPath $key)) { continue }
        $cfg = Get-ItemProperty -LiteralPath (Join-Path $key 'Configuration') -ErrorAction SilentlyContinue
        $clientFolder = [string](Get-PropVal $cfg 'ClientFolder')
        if (-not $clientFolder) { continue }
        $c2rExe = Join-Path $clientFolder 'OfficeClickToRun.exe'
        if (-not (Test-Path -LiteralPath $c2rExe)) { continue }

        $installPath = [string](Get-PropVal (Get-ItemProperty -LiteralPath $key -ErrorAction SilentlyContinue) 'InstallPath')
        $actCfg = [string](Get-PropVal (Get-ItemProperty -LiteralPath (Join-Path $key 'ProductReleaseIDs') -ErrorAction SilentlyContinue) 'ActiveConfiguration')

        return [pscustomobject]@{
            RegKey       = $key
            Key64        = ($key -notmatch 'WOW6432Node')
            ClientFolder = $clientFolder
            C2RExe       = $c2rExe
            Platform     = [string](Get-PropVal $cfg 'Platform')
            Culture      = [string](Get-PropVal $cfg 'ClientCulture')
            AudienceId   = [string](Get-PropVal $cfg 'AudienceId')
            Version      = [string](Get-PropVal $cfg 'VersionToReport')
            ProductIds   = [string](Get-PropVal $cfg 'ProductReleaseIds')
            InstallRoot  = (Join-Path $installPath 'root')
            ActiveConfig = $actCfg
        }
    }
    throw 'Office Click-to-Run nao encontrado (HKLM\SOFTWARE\Microsoft\Office\ClickToRun) ou OfficeClickToRun.exe ausente.'
}

# ---------------------------------------------------------------------------
# XMLs locais do Office: lista de ProductReleaseIds + classificacao por SKU
# (mesma logica do bloco :getlist: do MAS AIO)
# ---------------------------------------------------------------------------
function Get-OfficeEditionList {
    param(
        [Parameter(Mandatory)] [string]$ConfigXml,   # ...\root\Licenses16\c2rpridslicensefiles_auto.xml
        [Parameter(Mandatory)] [string]$MasterXml    # %ProgramData%\Microsoft\ClickToRun\ProductReleases\<cfg>\x-none.16\MasterDescriptor.x-none.xml
    )

    $ids = @()
    if (Test-Path -LiteralPath $ConfigXml) {
        $x1 = New-Object System.Xml.XmlDocument
        $x1.Load($ConfigXml)
        foreach ($node in $x1.SelectNodes('//ProductReleaseId')) {
            $id = $node.GetAttribute('id')
            if ($id -and $id -ne 'CommonLicenseFiles') { $ids += $id }
        }
    }

    $cats = @{
        'Suites_Retail'     = New-Object System.Collections.ArrayList
        'Suites_Volume'     = New-Object System.Collections.ArrayList
        'SingleApps_Retail' = New-Object System.Collections.ArrayList
        'SingleApps_Volume' = New-Object System.Collections.ArrayList
    }

    foreach ($id in $ids) {
        $cat = if ($id -match 'Retail') { 'Retail' } else { 'Volume' }
        [void]$cats["SingleApps_$cat"].Add($id)
    }

    if (Test-Path -LiteralPath $MasterXml) {
        $x2 = New-Object System.Xml.XmlDocument
        $x2.Load($MasterXml)
        foreach ($sku in $x2.SelectNodes('//SKU')) {
            $skuId = $sku.GetAttribute('ID')
            if ($ids -notcontains $skuId) { continue }
            $appIds = @($sku.SelectNodes('Apps/App') | ForEach-Object { $_.GetAttribute('id') })
            if (($appIds -contains 'Excel') -and ($appIds -contains 'Word')) {
                $cat = if ($skuId -match 'Retail') { 'Retail' } else { 'Volume' }
                [void]$cats["Suites_$cat"].Add($skuId)
                [void]$cats["SingleApps_$cat"].Remove($skuId)
            }
        }
    }

    [pscustomobject]@{
        Suites_Retail     = @($cats['Suites_Retail'])
        Suites_Volume     = @($cats['Suites_Volume'])
        SingleApps_Retail = @($cats['SingleApps_Retail'])
        SingleApps_Volume = @($cats['SingleApps_Volume'])
    }
}

function Resolve-EditionName {
    param(
        [Parameter(Mandatory)] $List,
        [Parameter(Mandatory)] [string]$Name
    )
    $all = @($List.Suites_Retail) + @($List.Suites_Volume) + @($List.SingleApps_Retail) + @($List.SingleApps_Volume)
    $m = $all | Where-Object { $_ -ieq $Name } | Select-Object -First 1
    if (-not $m) {
        $near = @($all | Where-Object { $_ -like "*$Name*" } | Select-Object -First 8)
        throw ("Edicao '{0}' nao esta disponivel neste Office.{1}" -f $Name, $(if ($near) { ' Similares: ' + ($near -join ', ') } else { '' }))
    }
    return $m
}

# ---------------------------------------------------------------------------
# Idiomas instalados: subchaves de ProductReleaseIDs\<cfg>\culture (ou culture.16)
# Vira o sufixo de idiomas do productstoadd, ex.: pt-br_x-none
# ---------------------------------------------------------------------------
function Get-InstalledLanguages {
    param([Parameter(Mandatory)] $Info)
    $cfgKey = ($Info.RegKey -replace '^HKLM:\\', 'HKEY_LOCAL_MACHINE\') + '\ProductReleaseIDs\' + $Info.ActiveConfig
    $cands = @("Registry::$cfgKey\culture", "Registry::$cfgKey\culture.16")
    foreach ($c in $cands) {
        if (Test-Path -LiteralPath $c) {
            $names = @(Get-ChildItem -LiteralPath $c -ErrorAction Stop | ForEach-Object { $_.PSChildName })
            $langs = @($names | Where-Object { $_ -match '-' } | ForEach-Object { $_ -replace '\.16$', '' })
            if ($langs.Count -gt 0) { return $langs }
        }
    }
    # fallback: idioma do cliente
    return @($Info.Culture)
}

# ---------------------------------------------------------------------------
# Montagem da linha de comando (equivalente ao :oe_editionchangefinal do MAS)
# ---------------------------------------------------------------------------
function Build-C2RArgumentString {
    param(
        [Parameter(Mandatory)] $Info,
        [Parameter(Mandatory)] [string]$TargetEdition,
        [Parameter(Mandatory)] [string[]]$LangList,
        [string]$Excluded = 'groove',
        [switch]$AddOnly
    )
    $cdn = "http://officecdn.microsoft.com/pr/$($Info.AudienceId)"
    $langs = $LangList -join '_'
    $args = @(
        "platform=$($Info.Platform)"
        "culture=$($Info.Culture)"
        "productstoadd=${TargetEdition}.16_$langs"
        "cdnbaseurl.16=$cdn"
        "baseurl.16=$cdn"
        "version.16=$($Info.Version)"
        "mediatype.16=CDN"
        "sourcetype.16=CDN"
        "deliverymechanism=$($Info.AudienceId)"
        "${TargetEdition}.excludedapps.16=$Excluded"
        'flt.useteamsaddon=disabled'
        'flt.usebingaddononinstall=disabled'
        'flt.usebingaddononupdate=disabled'
    )
    if (-not $AddOnly) { $args += 'productstoremove=AllProducts' }
    return ($args -join ' ')
}

function Test-IsAdmin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
function Invoke-Main {
    $info = Get-C2RInfo
    $configXml = Join-Path $info.InstallRoot 'Licenses16\c2rpridslicensefiles_auto.xml'
    $masterXml = Join-Path $env:ProgramData ("Microsoft\ClickToRun\ProductReleases\{0}\x-none.16\MasterDescriptor.x-none.xml" -f $info.ActiveConfig)
    $list = Get-OfficeEditionList -ConfigXml $configXml -MasterXml $masterXml

    if ($ListAvailable) {
        Write-Host ("Instalado agora : {0}  |  Platform={1}  Culture={2}  Version={3}" -f $info.ProductIds, $info.Platform, $info.Culture, $info.Version)
        Write-Host ("Canal/Audience  : {0}" -f $info.AudienceId)
        Write-Host ("Idiomas (cfg)   : {0}" -f ((Get-InstalledLanguages -Info $info) -join '_'))
        foreach ($n in 'Suites_Retail', 'Suites_Volume', 'SingleApps_Retail', 'SingleApps_Volume') {
            Write-Host ("`n[{0}] ({1})" -f $n, @($list.$n).Count)
            @($list.$n | Sort-Object) | ForEach-Object { Write-Host ("   {0}" -f $_) }
        }
        return
    }

    if (-not (Test-IsAdmin)) { throw 'Execute este script como Administrador.' }
    if (-not $info.Version) { throw 'VersionToReport nao encontrado no registro do ClickToRun.' }

    $target = Resolve-EditionName -List $list -Name $Edition
    $langs = if ($Languages.Count -gt 0) { $Languages } else { Get-InstalledLanguages -Info $info }

    $excl = @('groove') + @($ExcludedApps -split ',' | ForEach-Object { $_.Trim().ToLowerInvariant() } | Where-Object { $_ })
    $excl = ($excl | Select-Object -Unique) -join ','

    $argStr = Build-C2RArgumentString -Info $info -TargetEdition $target -LangList $langs -Excluded $excl -AddOnly:$AddOnly

    Write-Host ("Edicao alvo : {0}" -f $target)
    Write-Host ("Instalado   : {0}" -f $info.ProductIds)
    Write-Host ("Comando     : `"{0}`" {1}" -f $info.C2RExe, $argStr)
    if ($DryRun) { Write-Host 'DryRun: nada foi executado.'; return }

    $p = Start-Process -FilePath $info.C2RExe -ArgumentList $argStr -PassThru -Wait
    Write-Host ("OfficeClickToRun.exe terminou com exit code {0}" -f $p.ExitCode)

    # Conferencia final no registro
    $cfg = Get-ItemProperty -LiteralPath (Join-Path $info.RegKey 'Configuration')
    Write-Host ("ProductReleaseIds agora : {0}" -f $cfg.ProductReleaseIds)
    $exclNew = Get-ItemProperty -LiteralPath (Join-Path $info.RegKey 'Configuration') -Name "${target}.ExcludedApps" -ErrorAction SilentlyContinue
    if ($exclNew) { Write-Host ("ExcludedApps           : {0}" -f $exclNew."${target}.ExcludedApps") }
    if (([string]$cfg.ProductReleaseIds) -match [regex]::Escape($target)) {
        Write-Host 'OK: edicao aplicada. Se for usar Ohook, rode a etapa de ativacao (Ohook) em seguida.'
    } else {
        Write-Warning 'A edicao alvo ainda nao aparece em ProductReleaseIds. Verifique os logs em C:\Windows\Temp\DESKTOP-*.log ou aguarde o C2R concluir.'
    }
}

# Guard: permite dot-source para testes sem executar o main
if ($MyInvocation.InvocationName -ne '.') { Invoke-Main }
