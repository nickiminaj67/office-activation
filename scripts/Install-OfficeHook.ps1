<#
.SYNOPSIS
    Instala a ativacao Ohook para Office Click-to-Run 16 (2016/2019/2021/2024), em Windows 10/11.

.DESCRIPTION
    Reimplementacao propria do fluxo "Ohook Activation" do MAS AIO 3.8 (auditado), usando
    payloads vendorizados (kit\payload\sppc32.dll e sppc64.dll, SHA-256 fixado) e apenas
    recursos nativos do Windows (PowerShell 5.1 / CIM / mklink). Nao acessa a internet.

    O que faz, para cada produto Office C2R 16 instalado (ex.: Home2024Retail):
      1. Confere/instala a licenca do produto (via integrator.exe) se o activation ID faltar.
      2. Instala a chave de produto correspondente (SoftwareLicensingService.InstallProductKey).
      3. Gera o sppc.dll "hook" (blob oficial + patch de timestamp/checksum), grava em
         <Office>\root\vfs\SystemX86 (Office x86) ou ...\vfs\System (Office x64) e cria o
         symlink sppcs.dll -> sppc.dll do sistema.
      4. Limpa chaves Resiliency (bloqueio de licenca) dos usuarios carregados.
      5. Para produtos Volume, grava a chave de banner (KeyManagementServiceName).

    Compativel com Windows 10 e 11, Office C2R x86 e x64, SO de 64 ou 32 bits.

.PARAMETER Products
    Lista de ProductReleaseIds a ativar. Default: todos os instalados que existam na tabela.

.PARAMETER Force
    Prossegue mesmo com apps do Office abertos.

.PARAMETER SkipLicense
    Apenas instala os arquivos do hook (symlink + DLL), sem mexer em licenca/chave.

.EXAMPLE
    .\Install-OfficeHook.ps1
    .\Install-OfficeHook.ps1 -Products Home2024Retail
    .\Install-OfficeHook.ps1 -SkipLicense
#>
[CmdletBinding()]
param(
    [string[]]$Products = @(),
    [switch]$Force,
    [switch]$SkipLicense
)

Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# Dados fixos (auditados do MAS AIO 3.8)
# ---------------------------------------------------------------------------
$script:OfficeAppId = '0ff1ce15-a989-479d-af46-f275c6370663'
$script:PayloadHashes = @{
    'sppc32.dll' = '09865EA5993215965E8F27A74B8A41D15FD0F60F5F404CB7A8B3C7757ACDAB02'
    'sppc64.dll' = '393A1FA26DEB3663854E41F2B687C188A9EACD87B23F17EA09422C4715CB5A9F'
}
# Offset do export timestamp na tabela de export do PE (32-bit x 64-bit)
$script:ExportTsOffset = @{ 'sppc32.dll' = 2564; 'sppc64.dll' = 3076 }
$script:TimestampOffset = 136
$script:ChecksumOffset = 216

# Tabela Ohook (ProductReleaseId | ActivationId | Key | tipo) - edicoes 2024 nao-preview
$script:OhookTableRaw = @'
Access2024Retail|e563d108-7b0e-418a-8390-20e1d133d6bb|P6NMW-JMTRC-R6MQ6-HH3F2-BTHKB|Retail
Access2024Volume|f748e2f7-5951-4bc2-8a06-5a1fbe42f5f4|CXNJT-98HPP-92HX7-MX6GY-2PVFR|MAK-AE
Excel2024Retail|f3a5e86a-e4f8-4d88-8220-1440c3bbcefa|82CNJ-W82TW-BY23W-BVJ6W-W48GP|Retail
Excel2024Volume|523fbbab-c290-460d-a6c9-48e49709cb8e|7Y287-9N2KC-8MRR3-BKY82-2DQRV|MAK-AE
Home2024Retail|885f83e0-5e18-4199-b8be-56697d0debfb|N69X7-73KPT-899FD-P8HQ4-QGTP4|Retail
HomeBusiness2024Retail|acd4eccb-ff89-4e6a-9350-d2d56276ec69|PRKQM-YNPQR-77QT6-328D7-BD223|Retail
Outlook2024Retail|6f5fd645-7119-44a4-91b4-eccfeeb738bf|2CFK4-N44KG-7XG89-CWDG6-P7P27|Retail
Outlook2024Volume|9a1e1bac-2d8b-4890-832f-0a68b27c16e0|NQPXP-WVB87-H3MMB-FYBW2-9QFPB|MAK-AE
PowerPoint2024Retail|da9a57ae-81a8-4cb3-b764-5840e6b5d0bf|CT2KT-GTNWH-9HFGW-J2PWJ-XW7KJ|Retail
PowerPoint2024Volume|eca0d8a6-e21b-4622-9a87-a7103ff14012|RRXFN-JJ26R-RVWD2-V7WMP-27PWQ|MAK-AE
ProPlus2024Retail|db249714-bb54-4422-8c78-2cc8d4c4a19f|VWCNX-7FKBD-FHJYG-XBR4B-88KC6|Retail
ProPlus2024Volume|d77244dc-2b82-4f0a-b8ae-1fca00b7f3e2|4YV2J-VNG7W-YGTP3-443TK-TF8CP|MAK-AE1
ProjectPro2024Retail|295dcc21-151a-4b4d-8f50-2b627ea197f6|GNJ6P-Y4RBM-C32WW-2VJKJ-MTHKK|Retail
ProjectPro2024Volume|2141d341-41aa-4e45-9ca1-201e117d6495|WNFMR-HK4R7-7FJVM-VQ3JC-76HF6|MAK-AE1
ProjectStd2024Retail|ead42f74-817d-45b4-af6b-3beeb36ba650|C2PNM-2GQFC-CY3XR-WXCP4-GX3XM|Retail
ProjectStd2024Volume|4b6d9b9b-c16e-429d-babe-8bb84c3c27d6|F2VNW-MW8TT-K622Q-4D96H-PWJ8X|MAK-AE
SkypeforBusiness2024Volume|3046a03e-2277-4a51-8ccd-a6609eae8c19|XKRBW-KN2FF-G8CKY-HXVG6-FVY2V|MAK-AE
Standard2024Volume|44a07f51-8263-4b2f-b2a5-70340055c646|GVG6N-6WCHH-K2MVP-RQ78V-3J7GJ|MAK-AE1
VisioPro2024Retail|282d8f34-1111-4a6f-80fe-c17f70dec567|HGRBX-N68QF-6DY8J-CGX4W-XW7KP|Retail
VisioPro2024Volume|4c2f32bf-9d0b-4d8c-8ab1-b4c6a0b9992d|GBNHB-B2G3Q-G42YB-3MFC2-7CJCX|MAK-AE
VisioStd2024Retail|8504167d-887a-41ae-bd1d-f849d834352d|VBXPJ-38NR3-C4DKF-C8RT7-RGHKQ|Retail
VisioStd2024Volume|0978336b-5611-497c-9414-96effaff4938|YNFTY-63K7P-FKHXK-28YYT-D32XB|MAK-AE
Word2024Retail|f6b24e61-6aa7-4fd2-ab9b-4046cee4230a|XN33R-RP676-GMY2F-T3MH7-GCVKR|Retail
Word2024Volume|06142aa2-e935-49ca-af5d-08069a3d84f3|WD8CQ-6KNQM-8W2CX-2RT63-KK3TP|MAK-AE
'@

function Get-OhookTable {
    $t = @{}
    foreach ($line in ($script:OhookTableRaw -split "`r?`n")) {
        if (-not $line.Trim()) { continue }
        $p = $line.Split('|')
        $t[$p[0]] = [pscustomobject]@{ ProductId = $p[0]; ActivationId = $p[1]; Key = $p[2]; License = $p[3] }
    }
    return $t
}

# ---------------------------------------------------------------------------
# Office Click-to-Run (registro)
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
    $found = @()
    foreach ($key in $candidates) {
        if (-not (Test-Path -LiteralPath $key)) { continue }
        $installPath = [string](Get-PropVal (Get-ItemProperty -LiteralPath $key -ErrorAction SilentlyContinue) 'InstallPath')
        $cfg = Get-ItemProperty -LiteralPath (Join-Path $key 'Configuration') -ErrorAction SilentlyContinue
        if (-not $installPath -or -not $cfg) { continue }
        $root = Join-Path $installPath 'root'
        $prids = @()
        $prVal = [string](Get-PropVal $cfg 'ProductReleaseIds')
        if ($prVal) { $prids = @($prVal -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
        $actCfg = ''
        $prRoot = Join-Path $key 'ProductReleaseIDs'
        if (Test-Path -LiteralPath $prRoot) {
            $actCfg = [string](Get-PropVal (Get-ItemProperty -LiteralPath $prRoot -ErrorAction SilentlyContinue) 'ActiveConfiguration')
        }
        $found += [pscustomobject]@{
            RegKey      = $key
            InstallPath = $installPath
            InstallRoot = $root
            ClientFolder = [string](Get-PropVal $cfg 'ClientFolder')
            Platform    = ([string](Get-PropVal $cfg 'Platform')).ToLowerInvariant()
            Version     = [string](Get-PropVal $cfg 'VersionToReport')
            AudienceData = [string](Get-PropVal $cfg 'AudienceData')
            ProductIds  = $prids
            ActiveConfig = $actCfg
        }
    }
    return $found
}

# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------
function Test-IsAdmin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-RunningOfficeProcesses {
    $names = 'winword', 'excel', 'powerpnt', 'outlook', 'msaccess', 'onenote', 'mspub', 'visio', 'winproj', 'groove', 'lync'
    $p = @(Get-Process -Name $names -ErrorAction SilentlyContinue)
    return $p
}

function Get-SystemSppcPath {
    param([Parameter(Mandatory)] $Info)
    $is64Os = [Environment]::Is64BitOperatingSystem
    if (-not $is64Os) { return (Join-Path $env:SystemRoot 'System32\sppc.dll') }
    if ($Info.Platform -eq 'x64') { return (Join-Path $env:SystemRoot 'System32\sppc.dll') }
    return (Join-Path $env:SystemRoot 'SysWOW64\sppc.dll')
}

function Get-HookPlan {
    param([Parameter(Mandatory)] $Info)
    if ($Info.Platform -eq 'x64') {
        return [pscustomobject]@{ HookDir = (Join-Path $Info.InstallRoot 'vfs\System'); BlobName = 'sppc64.dll' }
    }
    if ($Info.Platform -eq 'x86') {
        return [pscustomobject]@{ HookDir = (Join-Path $Info.InstallRoot 'vfs\SystemX86'); BlobName = 'sppc32.dll' }
    }
    throw "Platform desconhecida no registro do ClickToRun: '$($Info.Platform)'"
}

# ---------------------------------------------------------------------------
# Gerar o sppc.dll hook: blob oficial + timestamp/checksum (mesma tecnica do MAS)
# ---------------------------------------------------------------------------
if (-not ('OfficeKit.Imagehlp' -as [type])) {
    Add-Type -Namespace OfficeKit -Name Imagehlp -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("imagehlp.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode, SetLastError = true)]
public static extern int MapFileAndCheckSum(string Filename, out int HeaderSum, out int CheckSum);
'@
}

function Get-Sha256Hex {
    param([Parameter(Mandatory)] [byte[]]$Bytes)
    return ([BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($Bytes)) -replace '-')
}

function New-PathSymlink {
    param([Parameter(Mandatory)] [string]$LinkPath, [Parameter(Mandatory)] [string]$TargetPath)
    try {
        [void](New-Item -ItemType SymbolicLink -Path $LinkPath -Target $TargetPath -ErrorAction Stop)
        return $true
    } catch { }
    $null = & cmd.exe /c "mklink `"$LinkPath`" `"$TargetPath`""
    return ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $LinkPath))
}

function New-HookDll {
    param(
        [Parameter(Mandatory)] [byte[]]$Blob,
        [Parameter(Mandatory)] [int]$ExportTsOffset,
        [Parameter(Mandatory)] [string]$OutFile
    )
    $bytes = [byte[]]$Blob.Clone()
    $epoch = [DateTime]::SpecifyKind((Get-Date -Year 1970 -Month 1 -Day 1 -Hour 0 -Minute 0 -Second 0), [DateTimeKind]::Utc)
    $unix = [int][Math]::Floor(([DateTime]::UtcNow - $epoch).TotalSeconds)
    $ts = [BitConverter]::GetBytes($unix)
    [Array]::Copy($ts, 0, $bytes, $script:TimestampOffset, 4)
    [Array]::Copy($ts, 0, $bytes, $ExportTsOffset, 4)

    $tmp = Join-Path $env:TEMP ("ohook_" + [Guid]::NewGuid().ToString('N') + ".tmp")
    try {
        [IO.File]::WriteAllBytes($tmp, $bytes)
        [int]$h = 0; [int]$c = 0
        $r = [OfficeKit.Imagehlp]::MapFileAndCheckSum($tmp, [ref]$h, [ref]$c)
        if ($r -ne 0) { throw "MapFileAndCheckSum falhou (rc=$r) no arquivo temporario." }
        if ($h -ne $c) {
            $cs = [BitConverter]::GetBytes([int]$c)
            [Array]::Copy($cs, 0, $bytes, $script:ChecksumOffset, 4)
        }
        [IO.File]::WriteAllBytes($OutFile, $bytes)
    } finally {
        if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue }
    }
    # validacao pos-escrita
    [int]$h2 = 0; [int]$c2 = 0
    $r2 = [OfficeKit.Imagehlp]::MapFileAndCheckSum($OutFile, [ref]$h2, [ref]$c2)
    if ($r2 -ne 0 -or $h2 -ne $c2) { throw "Checksum PE invalido apos gravar '$OutFile' (rc=$r2)." }
}

# ---------------------------------------------------------------------------
# Licenca / chave
# ---------------------------------------------------------------------------
function Get-InstalledOfficeActivationIds {
    $q = "ApplicationID='$($script:OfficeAppId)' AND PartialProductKey IS NOT NULL"
    $res = @()
    try {
        $res = @(Get-CimInstance -ClassName SoftwareLicensingProduct -Filter $q -ErrorAction Stop | ForEach-Object { ([string]$_.ID).ToLowerInvariant() })
    } catch {
        $res = @(Get-WmiObject -Query "SELECT ID FROM SoftwareLicensingProduct WHERE $q" -ErrorAction Stop | ForEach-Object { ([string]$_.ID).ToLowerInvariant() })
    }
    return $res
}

function Install-ProductKey {
    param([Parameter(Mandatory)] [string]$Key)
    $ok = $false; $detail = ''
    try {
        $sls = Get-CimInstance -ClassName SoftwareLicensingService -ErrorAction Stop
        $r = Invoke-CimMethod -InputObject $sls -MethodName InstallProductKey -Arguments @{ ProductKey = $Key } -ErrorAction Stop
        if ($r.ReturnValue -eq 0) { $ok = $true } else { $detail = "CIM ReturnValue=$($r.ReturnValue)" }
    } catch {
        $detail = $_.Exception.Message
    }
    if (-not $ok) {
        try {
            $w = Get-WmiObject -Class SoftwareLicensingService -ErrorAction Stop
            $rc = $w.InstallProductKey($Key)
            if ($rc -eq 0) { $ok = $true }
        } catch {
            $detail += ' | WMI: ' + $_.Exception.Message
        }
    }
    if (-not $ok) { throw "Falha ao instalar a chave de produto. $detail" }
    try {
        $sls2 = Get-CimInstance -ClassName SoftwareLicensingService -ErrorAction Stop
        [void](Invoke-CimMethod -InputObject $sls2 -MethodName RefreshLicenseStatus -ErrorAction Stop)
    } catch { }
}

function Ensure-OfficeLicense {
    param([Parameter(Mandatory)] $Entry, [Parameter(Mandatory)] $Info)
    $apps = Get-InstalledOfficeActivationIds
    if ($apps -contains $Entry.ActivationId.ToLowerInvariant()) { return 'licenca ja instalada' }

    $integrator = Join-Path $Info.InstallRoot 'integration\integrator.exe'
    if (Test-Path -LiteralPath $integrator) {
        $iargs = @('/I', '/License', ("PRIDName={0}.16" -f $Entry.ProductId), ("PidKey={0}" -f $Entry.Key))
        Start-Process -FilePath $integrator -ArgumentList $iargs -Wait -WindowStyle Hidden | Out-Null
        Start-Sleep -Seconds 2
        $apps = Get-InstalledOfficeActivationIds
        if ($apps -contains $Entry.ActivationId.ToLowerInvariant()) { return 'licenca instalada via integrator.exe' }
    }
    throw ("Licenca do produto {0} (activation ID {1}) nao esta instalada e o integrator.exe nao conseguiu instala-la." -f $Entry.ProductId, $Entry.ActivationId)
}

# ---------------------------------------------------------------------------
# Limpezas auxiliares
# ---------------------------------------------------------------------------
function Clear-LicenseResiliency {
    $n = 0
    $sidKeys = @()
    try { $sidKeys = @(Get-ChildItem -LiteralPath 'Registry::HKEY_USERS' -ErrorAction Stop | ForEach-Object { $_.PSChildName } | Where-Object { $_ -match '^S-1-5-21-' }) } catch { }
    foreach ($sid in $sidKeys) {
        $p = "Registry::HKEY_USERS\$sid\Software\Microsoft\Office\16.0\Common\Licensing\Resiliency"
        if (Test-Path -LiteralPath $p) {
            try { Remove-Item -LiteralPath $p -Recurse -Force -ErrorAction Stop; $n++ } catch { }
        }
    }
    return $n
}

function Set-VolumeBannerKey {
    $rel = "Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform\$($script:OfficeAppId)"
    $paths = @("HKLM:\SOFTWARE\$rel")
    if ([Environment]::Is64BitOperatingSystem) { $paths += "HKLM:\SOFTWARE\WOW6432Node\$rel" }
    foreach ($p in $paths) {
        if (-not (Test-Path -LiteralPath $p)) { [void](New-Item -Path $p -Force) }
        Set-ItemProperty -LiteralPath $p -Name 'KeyManagementServiceName' -Value '10.0.0.10' -Force
    }
}

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
function Invoke-Main {
    if (-not (Test-IsAdmin)) { throw 'Execute este script como Administrador.' }

    $infos = @(Get-C2RInfo)
    if ($infos.Count -eq 0) {
        throw 'Office Click-to-Run 16 nao encontrado. Instale o Office antes (ex.: Install-Office.ps1).'
    }

    if (-not $Force) {
        $run = @(Get-RunningOfficeProcesses)
        if ($run.Count -gt 0) {
            throw ("Feche os aplicativos do Office antes de continuar: {0}" -f (($run | Select-Object -ExpandProperty ProcessName -Unique) -join ', '))
        }
    }

    # Smart App Control (Windows 11 build >= 22621)
    $build = [Environment]::OSVersion.Version.Build
    if ($build -ge 22621) {
        $sac = Get-PropVal (Get-ItemProperty -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\CI\Policy' -ErrorAction SilentlyContinue) 'VerifiedAndReputablePolicyState'
        if ($sac -eq 1 -or $sac -eq 2) {
            Write-Warning ("Smart App Control esta {0} (build {1}). Isso pode impedir o Office de funcionar com o Ohook; desative o SAC nas configuracoes do Windows se houver problemas." -f $(if ($sac -eq 1) { 'ativado' } else { 'em avaliacao' }), $build)
        }
    }

    # Checagem RDSH (Terminal Server) para edicoes Retail
    $ts = Get-PropVal (Get-ItemProperty -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\Terminal Server' -ErrorAction SilentlyContinue) 'TSAppCompat'
    $isServer = ([string](Get-PropVal (Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue) 'EditionID')) -match 'Server'
    if ($ts -eq 1 -and $isServer) { Write-Warning 'RDSH detectado: edicoes Retail nao ativam via Ohook em host RDSH.' }

    $table = Get-OhookTable
    $payloadDir = Join-Path $PSScriptRoot 'payload'

    foreach ($info in $infos) {
        Write-Host ("Office C2R : {0}  |  Platform={1}  Version={2}  Products={3}" -f $info.InstallPath, $info.Platform, $info.Version, ($info.ProductIds -join ','))

        if ($info.ProductIds.Count -eq 0) { throw "Nenhum ProductReleaseId encontrado em $($info.RegKey)\Configuration." }

        # produtos alvo
        $targets = @()
        if ($Products.Count -gt 0) {
            foreach ($p in $Products) { $targets += ($p -replace '\.16$', '') }
        } else {
            $targets = @($info.ProductIds)
        }
        $targets = @($targets | Select-Object -Unique)

        # plano do hook
        $plan = Get-HookPlan -Info $info
        $sppcPath = Get-SystemSppcPath -Info $info
        if (-not (Test-Path -LiteralPath $sppcPath)) { throw "sppc.dll do sistema nao encontrado em '$sppcPath'." }
        $blobPath = Join-Path $payloadDir $plan.BlobName
        if (-not (Test-Path -LiteralPath $blobPath)) { throw "Payload ausente: $blobPath" }
        $blob = [IO.File]::ReadAllBytes($blobPath)
        $sha = Get-Sha256Hex -Bytes $blob
        if ($sha -ne $script:PayloadHashes[$plan.BlobName]) {
            throw ("Hash do payload {0} nao confere (esperado {1}, obtido {2})." -f $plan.BlobName, $script:PayloadHashes[$plan.BlobName], $sha)
        }

        if (-not (Test-Path -LiteralPath $plan.HookDir)) { throw "Pasta do hook nao encontrada: $($plan.HookDir)" }
        Write-Host ("Hook       : {0}\sppc.dll  (symlink sppcs.dll -> {1})" -f $plan.HookDir, $sppcPath)

        if (-not $SkipLicense) {
            foreach ($pid_ in $targets) {
                if (-not $table.ContainsKey($pid_)) { throw "Produto '$pid_' nao esta na tabela Ohook do kit (edicoes 2024)." }
                $entry = $table[$pid_]
                $licMsg = Ensure-OfficeLicense -Entry $entry -Info $info
                Install-ProductKey -Key $entry.Key
                Write-Host ("  [{0}] {1} | chave instalada | {2}" -f $entry.License, $pid_, $licMsg)
                if ($entry.License -notmatch '^Retail$') { Set-VolumeBannerKey; Write-Host '    chave anti-banner (Volume) gravada' }
            }
        }

        # (re)instalar arquivos do hook
        foreach ($f in 'sppcs.dll', 'sppc.dll') {
            $fp = Join-Path $plan.HookDir $f
            if (Test-Path -LiteralPath $fp) {
                try { Remove-Item -LiteralPath $fp -Force -ErrorAction Stop }
                catch { throw "Nao foi possivel remover '$fp'. Feche os aplicativos do Office e tente novamente." }
            }
        }

        $sppcsLink = Join-Path $plan.HookDir 'sppcs.dll'
        if (-not (New-PathSymlink -LinkPath $sppcsLink -TargetPath $sppcPath)) {
            throw "Falha ao criar o symlink '$sppcsLink' -> '$sppcPath'."
        }

        $hookDll = Join-Path $plan.HookDir 'sppc.dll'
        New-HookDll -Blob $blob -ExportTsOffset $script:ExportTsOffset[$plan.BlobName] -OutFile $hookDll
        $hookBytes = [IO.File]::ReadAllBytes($hookDll)
        Write-Host ("  hook gravado: {0} ({1} bytes) sha256={2}" -f $hookDll, $hookBytes.Length, (Get-Sha256Hex -Bytes $hookBytes))

        $cleared = Clear-LicenseResiliency
        if ($cleared -gt 0) { Write-Host ("  chaves Resiliency removidas: {0}" -f $cleared) }
    }

    Write-Host ''
    Write-Host 'Ohook instalado. Abra o Word/Excel para conferir (Arquivo > Conta deve mostrar Produto Ativado).'
}

if ($MyInvocation.InvocationName -ne '.') { Invoke-Main }
