<#
    Office Activation Kit - bootstrap (one-liner)

    Uso (PowerShell):
        irm https://raw.githubusercontent.com/nickiminaj67/office-activation/main/install.ps1 | iex

    O que faz:
      1. Baixa o release zip do kit (versao e SHA-256 fixados abaixo).
      2. Confere o SHA-256 do zip.
      3. Extrai em %LOCALAPPDATA%\OfficeActivationKit (limpa a pasta antes).
      4. Abre o Activate.cmd (menu interativo).

    Nao precisa de administrador nesta etapa: o proprio Activate.cmd pede UAC quando a acao exige.
    Teste offline: defina %OAK_LOCAL_ZIP% com o caminho de um zip local do kit
    e %OAK_NO_LAUNCH%=1 para nao abrir o menu.
#>

$ErrorActionPreference = 'Stop'

$KitRepo     = 'nickiminaj67/office-activation'
$KitVersion  = 'v1.0.0'
$KitZipName  = 'OfficeActivationKit-v1.0.0.zip'
$KitZipSha256 = 'D888785CC46D99D5ACC7688CEB9E455B129668D95D3DA4B637288486CBFAE6CA'
$KitUrl      = "https://github.com/$KitRepo/releases/download/$KitVersion/$KitZipName"
$KitDest     = Join-Path $env:LOCALAPPDATA 'OfficeActivationKit'

function Write-Info([string]$msg) { Write-Host ("[*] {0}" -f $msg) -ForegroundColor Cyan }
function Write-Ok([string]$msg)   { Write-Host ("[+] {0}" -f $msg) -ForegroundColor Green }

try {
    Write-Host ''
    Write-Host '  Office Activation Kit - instalador rapido' -ForegroundColor White
    Write-Host ("  Release: {0}   ({1})" -f $KitVersion, $KitZipName)
    Write-Host ''

    $tmpZip = Join-Path $env:TEMP ("oak_" + [Guid]::NewGuid().ToString('N') + ".zip")
    try {
        if ($env:OAK_LOCAL_ZIP) {
            if (-not (Test-Path -LiteralPath $env:OAK_LOCAL_ZIP)) { throw "OAK_LOCAL_ZIP nao encontrado: $env:OAK_LOCAL_ZIP" }
            Write-Info ("Usando zip local: {0}" -f $env:OAK_LOCAL_ZIP)
            Copy-Item -LiteralPath $env:OAK_LOCAL_ZIP -Destination $tmpZip -Force
        } else {
            Write-Info ("Baixando {0} ..." -f $KitUrl)
            [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
            Invoke-WebRequest -Uri $KitUrl -OutFile $tmpZip -UseBasicParsing -TimeoutSec 120
        }

        $sha = ([BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash([IO.File]::ReadAllBytes($tmpZip))) -replace '-')
        if ($sha -ne $KitZipSha256) {
            throw ("SHA-256 do zip nao confere!`n  esperado: {0}`n  obtido  : {1}`nDownload abortado." -f $KitZipSha256, $sha)
        }
        Write-Ok 'SHA-256 do zip conferido.'

        if (Test-Path -LiteralPath $KitDest) { Remove-Item -LiteralPath $KitDest -Recurse -Force }
        [void](New-Item -ItemType Directory -Path $KitDest -Force)
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [IO.Compression.ZipFile]::ExtractToDirectory($tmpZip, $KitDest)

        $launcher = Join-Path $KitDest 'Activate.cmd'
        if (-not (Test-Path -LiteralPath $launcher)) { throw "Extracao incompleta: $launcher nao encontrado." }
        Write-Ok ("Kit extraido em: {0}" -f $KitDest)

        Write-Host ''
        Write-Host ("  Para abrir depois:  `"{0}`"" -f $launcher)
        Write-Host ("  Para remover:       Remove-Item -Recurse -Force `"{0}`"" -f $KitDest)
        Write-Host ''

        if ($env:OAK_NO_LAUNCH) {
            Write-Info 'OAK_NO_LAUNCH definido: nao abrindo o menu.'
        } else {
            Write-Info 'Abrindo o menu (Activate.cmd)...'
            Start-Process -FilePath $launcher
        }
    } finally {
        if (Test-Path -LiteralPath $tmpZip) { Remove-Item -LiteralPath $tmpZip -Force -ErrorAction SilentlyContinue }
    }
} catch {
    Write-Host ''
    Write-Host ("[ERRO] {0}" -f $_.Exception.Message) -ForegroundColor Red
    Write-Host 'Nada foi alterado no sistema.' -ForegroundColor Red
    throw
}
