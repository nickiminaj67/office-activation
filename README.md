# Office Activation Kit

Menu interativo em `cmd` + scripts PowerShell proprios para **Windows 10/11** que instalam o
**Office Home 2024 (Click-to-Run)** e aplicam a ativacao **Ohook**.

Implementacao propria derivada da auditoria do **MAS AIO 3.8** oficial
(`MAS_AIO.cmd` SHA-256 `FDB7D70AE8A9577C5C6B0B2947ED93E664AC4E2C7A58BBF3DB9ABE9D2F6B9F01`).

- Sem `irm | iex` e sem baixar scripts de terceiros em runtime.
- Unico download em runtime: **ODT** e **payloads do Office**, ambos da Microsoft
  (`download.microsoft.com` / `officecdn.microsoft.com`).
- Payloads do Ohook vendorizados, com SHA-256 fixado nos scripts.

## Instalacao rapida (sem clonar o repo)

### Opcao 1 - One-liner PowerShell (`irm ... | iex`)

```powershell
irm https://raw.githubusercontent.com/nickiminaj67/office-activation/main/install.ps1 | iex
```

O `install.ps1` baixa o release zip do kit, confere o **SHA-256 fixado** do arquivo, extrai em
`%LOCALAPPDATA%\OfficeActivationKit` e abre o `Activate.cmd`. Nao precisa de admin nessa etapa.

### Opcao 2 - winget (pacote portable)

Pacote: `Nickiminaj67.OfficeActivationKit` (ainda **nao** submetido ao repositorio comunitario
`microsoft/winget-pkgs`). Os manifests ja estao prontos em `winget\`
(`Nickiminaj67.OfficeActivationKit.yaml`, `.installer.yaml`, `.locale.pt-BR.yaml`) e passam em
`winget validate --manifest winget`.

- Depois de publicado no `winget-pkgs`:

```powershell
winget install Nickiminaj67.OfficeActivationKit
```

- A partir destes manifests locais (precisa habilitar uma vez, como administrador):

```powershell
winget settings --enable LocalManifestFiles
winget install --manifest .\winget
```

O pacote e um `zip` com `NestedInstallerType: portable` apontando para `oak-launcher.exe`
(launcher de 15.872 bytes, x64, compilado de `launcher\oak_launcher.c`, que abre o
`Activate.cmd` ao lado). O winget extrai o kit para
`%LOCALAPPDATA%\Microsoft\WinGet\Packages\...`, cria o alias `office-activation.exe` em
`%LOCALAPPDATA%\Microsoft\WinGet\Links` (que ja esta no PATH do usuario). Depois de instalar:

```powershell
office-activation        # abre o menu (Activate.cmd)
winget uninstall Nickiminaj67.OfficeActivationKit
```

Para submeter ao `winget-pkgs`: fork de `microsoft/winget-pkgs`, copiar os 3 YAMLs para
`manifests/n/Nickiminaj67/OfficeActivationKit/1.0.0/` e abrir o PR (o pipeline `winget validate`
do repo roda o mesmo validador usado aqui).

### Opcao 3 - git clone

```bat
git clone https://github.com/nickiminaj67/office-activation.git
cd office-activation
Activate.cmd
```

O `Activate.cmd` mostra o menu (estilo MAS) e pede UAC sozinho quando a acao escolhida precisa
de administrador. Tambem aceita opcoes por linha de comando:

| Comando | Funcao |
|---|---|
| `Activate.cmd` | Menu interativo |
| `Activate.cmd /InstallOffice` | Instala o Office Home2024Retail (ODT oficial) |
| `Activate.cmd /SetEdition` | Troca a edicao instalada para Home2024Retail |
| `Activate.cmd /Ohook` | Instala a ativacao Ohook |
| `Activate.cmd /UninstallHook` | Remove o Ohook |
| `Activate.cmd /Status` | Diagnostico (nao precisa admin) |
| `Activate.cmd /Help` | Ajuda |

Menu:

```
[1] Install Office        - Home2024Retail (ODT oficial / Office CDN)
[2] Set Office Edition    - troca a edicao instalada para Home2024Retail
[3] Activate Office       - Ohook (licenca + hook sppc.dll)
[4] Uninstall Ohook       - remove os arquivos do hook
[5] Check Status          - diagnostico: Office, hook, licenca
[0] Exit
```

## Arquivos

| Arquivo | Funcao |
|---|---|
| `Activate.cmd` | Menu interativo + atalhos por argumento + auto-elevacao UAC. |
| `install.ps1` | Bootstrap do one-liner `irm \| iex`: baixa o release zip (SHA-256 fixado), extrai e abre o menu. |
| `launcher/oak_launcher.c` | Fonte do `oak-launcher.exe` (portable nested installer do winget) que abre o `Activate.cmd`. |
| `winget/*.yaml` | Manifest winget (multi-file) do pacote `Nickiminaj67.OfficeActivationKit`. |
| `scripts/Install-Office.ps1` | Instala o Office C2R do zero via ODT. Default: `Home2024Retail`, `pt-BR`, `x64` em Windows 64-bit (`x86` em 32-bit), excluindo Groove/OneNote/OneDrive/Teams. `-DryRun`, `-OdtExe`, `-Architecture`, `-Edition`, `-Language`. |
| `scripts/Set-OfficeEdition.ps1` | Troca a edicao do Office instalado (non-interativo). Default: `Home2024Retail`. `-ListAvailable`, `-DryRun`, `-AddOnly`, `-Languages`. |
| `scripts/Install-OfficeHook.ps1` | Ativa o Office via Ohook: licenca (se faltar), chave do produto, hook `sppc.dll` + symlink `sppcs.dll`. `-Products`, `-Force`, `-SkipLicense`. |
| `scripts/Uninstall-OfficeHook.ps1` | Remove os arquivos do hook (`sppc*.dll` de `root\vfs\System` e `root\vfs\SystemX86`). |
| `scripts/Test-OfficeStatus.ps1` | Diagnostico somente-leitura: Windows, Office C2R, hook, licencas. |
| `scripts/payload/sppc32.dll` | Blob oficial Ohook para Office x86 (9.216 bytes). SHA-256 `09865EA5993215965E8F27A74B8A41D15FD0F60F5F404CB7A8B3C7757ACDAB02` |
| `scripts/payload/sppc64.dll` | Blob oficial Ohook para Office x64 (9.216 bytes). SHA-256 `393A1FA26DEB3663854E41F2B687C188A9EACD87B23F17EA09422C4715CB5A9F` |

## Requisitos

- Windows 10 (1809+) ou Windows 11, Windows PowerShell 5.1 (nativo), `cmd`.
- Administrador (o `Activate.cmd` solicita UAC quando necessario).
- Internet apenas para `Install-Office.ps1` (ODT + CDN Office).
- Office **Click-to-Run 16** (x86 ou x64). O pacote UWP/MSIX da Microsoft Store
  (`Microsoft.Office.Desktop`) **nao** e suportado (nem pelo Ohook do MAS).

## Compatibilidade Windows 10 / 11

| Tema | Como o kit trata |
|---|---|
| PowerShell | 5.1 puro (sem `::new`, sem `??`, sem `ForEach-Object -Parallel`). |
| `wmic` (removido no Win11 24H2+) | Nao usado; tudo via `Get-CimInstance` / `Invoke-CimMethod` (fallback `Get-WmiObject`). |
| `Get-FileHash` | Nao dependemos dele; SHA-256 via .NET. |
| Office x86 | `root\vfs\SystemX86`, blob `sppc32.dll`, export-ts offset `2564`, symlink p/ `SysWOW64\sppc.dll`. |
| Office x64 (padrao Win11) | `root\vfs\System`, blob `sppc64.dll`, export-ts offset `3076`, symlink p/ `System32\sppc.dll`. |
| Windows 32-bit | `System32\sppc.dll`; `Install-Office.ps1` usa `x86`. |
| Smart App Control (Win11 22H2+, build >= 22621) | `Install-OfficeHook.ps1` le `VerifiedAndReputablePolicyState` e avisa se o SAC estiver ativo/avaliacao. |
| RDSH / Terminal Server | Aviso (edicoes Retail nao ativam via Ohook em host RDSH). |

## Roadmap em Windows recem-formatado

Execute `Activate.cmd`.

1. `[1] Install Office` — instala `Home2024Retail` (ODT oficial) e verifica `ProductReleaseIds`.
2. `[3] Activate Office` — Ohook.
3. `[5] Check Status` — confira: `LicenseStatus = Licensed (1)` e hook presente.
4. Abra o Word > Arquivo > Conta (deve mostrar "Produto Ativado").

Notas:
- Se o ODT recusar `Home2024Retail` no canal `Current` na sua build, instale outra edicao base
  (`scripts\Install-Office.ps1 -Edition O365HomePremRetail`) e rode `[2] Set Office Edition`.
- Se o Office ja estiver instalado (C2R) em outra edicao, pule para `[2]` e depois `[3]`.
- Atualizacoes do Office (Click-to-Run) podem restaurar o `sppc.dll` original: rode `[3]` de novo.

## O que cada etapa faz

**Install-Office.ps1** — resolve a URL atual do ODT na pagina oficial do Download Center (id 49117),
baixa, extrai (`/extract ... /quiet`), gera `configuration.xml`
(`<Add OfficeClientEdition="x64" Channel="Current"><Product ID="Home2024Retail" Language="pt-BR">`)
e roda `setup.exe /configure`. Verifica `ProductReleaseIds` no registro ao final.

**Set-OfficeEdition.ps1** — le `Platform`, `ClientCulture`, `AudienceId`, `VersionToReport`,
`ActiveConfiguration` do ClickToRun; valida a edicao nos XMLs locais
(`root\Licenses16\c2rpridslicensefiles_auto.xml` + `MasterDescriptor.x-none.xml`, mesma logica
do `:getlist:` do MAS); monta o comando `OfficeClickToRun.exe ... productstoadd=<Ed>.16_<langs>
... productstoremove=AllProducts`.

**Install-OfficeHook.ps1** — para cada produto instalado (tabela 2024: 24 ProductReleaseIds):
1. `integrator.exe /I /License PRIDName=<Prod>.16 PidKey=<chave>` se o activation ID faltar.
2. `SoftwareLicensingService.InstallProductKey(<chave>)` + `RefreshLicenseStatus`.
3. Remove `sppcs.dll`/`sppc.dll` antigos de `vfs\System*`; cria symlink `sppcs.dll` -> `sppc.dll` do sistema.
4. Gera `sppc.dll`: blob oficial + timestamp (offset 136 e 2564/3076) + PE checksum (offset 216)
   via `imagehlp!MapFileAndCheckSum` (mesma tecnica do MAS; o hash muda a cada instalacao).
5. Limpa `Resiliency` de licenca nos hives de usuario carregados; para produtos Volume grava
   `KeyManagementServiceName=10.0.0.10`.

## Proveniencia e auditoria

- `sppc.dll` do Ohook: 9.216 bytes, 67 exports (66 forwarders para `sppcs.dll` + hook
  `SLGetLicensingStatusInformation`). O hook chama a funcao real, percorre os
  `SL_LICENSING_STATUS` e, para os SKUs cujo `Name` nao contem `Grace`, forca
  `eStatus = LICENSED (1)` e zera grace/validade. Imports: `sppcs.dll`, `kernel32!LocalFree`,
  `shlwapi!StrStrNIW`. Sem rede/registro/arquivos.
- Hashes dos blobs (x86/x64) sao os mesmos listados no `MAS_AIO.cmd` oficial e sao
  conferidos pelo `Install-OfficeHook.ps1` antes de usar.
- Tabela Ohook 2024 (ProductReleaseId -> activation ID / chave) extraida do `MAS_AIO.cmd`.

## Testes ja executados (host, offline)

- Parser PowerShell 5.1: 0 erros nos 5 scripts.
- `Set-OfficeEdition`: listas geradas dos XMLs reais de uma instalacao (32 Suites Retail com
  `Home2024Retail`); comando identico ao do MAS.
- `Install-OfficeHook`: `New-HookDll` testado p/ x86 (2564) e x64 (3076) — diffs somente em
  136-139, 216-219 e 2564-2567/3076-3079; `MapFileAndCheckSum` valida header == checksum.
- `Install-Office -DryRun`: resolveu a URL atual do ODT e gerou o `configuration.xml`.
- `Activate.cmd /Help`, `/Status` e render do menu testados.
- `install.ps1`: extracao + verificacao SHA-256 (zip local via `OAK_LOCAL_ZIP=<zip>` / `OAK_NO_LAUNCH=1`) e
  rejeicao de hash invalido testadas no host.
- `oak-launcher.exe` (x64, 15.872 bytes): compilado com mingw-w64 e testado abrindo um `Activate.cmd`
  em pasta com espacos no nome.
- `winget validate --manifest winget` -> `Manifest validation succeeded.`
- One-liner real (`irm <raw>/install.ps1 | iex`): baixou o asset do release v1.0.0, conferiu o
  SHA-256 e extraiu em `%LOCALAPPDATA%\OfficeActivationKit`.
- `winget install --manifest .\winget` nao foi executado no host (exige
  `winget settings --enable LocalManifestFiles`, que precisa de administrador).
- Release `v1.0.0`: zip `OfficeActivationKit-v1.0.0.zip` (36792 bytes, SHA-256
  `D888785CC46D99D5ACC7688CEB9E455B129668D95D3DA4B637288486CBFAE6CA`) com `Activate.cmd`, `README.md`,
  `oak-launcher.exe` e `scripts\`.

## Ainda nao testado em maquina real

- Execucao completa numa VM limpa (Win10 e depois Win11): `Install-Office` real, `Install-OfficeHook`
  real e abertura do Word.
- AV/EDR de terceiros podem sinalizar a DLL sem assinatura em pasta do Office (o Defender nao
  sinalizou na VM auditada).
