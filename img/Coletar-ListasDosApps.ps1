<#
.SYNOPSIS
  BrCadastros - Levantamento das listas do SharePoint conectadas aos apps do Power Apps.

.DESCRIPTION
  1. Lista os apps de tela (canvas) do ambiente que voce consegue acessar.
  2. Mantem apenas os apps cujo proprietario corresponde a -FiltroProprietario.
  3. Baixa o pacote (.msapp) de cada app e le References/DataSources.json.
  4. Grava as listas do SharePoint usadas por cada app e separa as listas usadas
     por 2 ou mais apps (cadastros compartilhados).

  Somente leitura: nao altera apps, listas nem permissoes.

.REQUISITOS
  - Windows PowerShell 5.1 (o modulo do Power Apps funciona melhor nele).
  - Modulo Microsoft.PowerApps.PowerShell (o script instala para o usuario atual se faltar).
  - Ser proprietario ou coproprietario dos apps (o pacote so e baixado por quem pode editar).

.EXAMPLE
  powershell.exe -ExecutionPolicy Bypass -File .\Coletar-ListasDosApps.ps1
#>
[CmdletBinding()]
param(
    # Nome do ambiente. Vazio = ambiente padrao do tenant.
    [string]$NomeAmbiente = '',

    # Padroes (com curinga) comparados com o nome e o e-mail do proprietario do app.
    [string[]]$FiltroProprietario = @('*Caceres*Lucas*', '*Lucas*Caceres*', '*Pereira*Fernando*', '*Fernando*Pereira*'),

    # Pasta de saida.
    [string]$PastaSaida = (Join-Path -Path (Get-Location) -ChildPath 'levantamento-apps')
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0
$ProgressPreference = 'SilentlyContinue'

function Write-Etapa([string]$texto) { Write-Host ('==> ' + $texto) -ForegroundColor Cyan }

function Get-Prop($obj, [string[]]$caminho) {
    # Le uma propriedade aninhada sem falhar quando algum nivel nao existe.
    $atual = $obj
    foreach ($p in $caminho) {
        if ($null -eq $atual) { return $null }
        if ($atual -is [System.Collections.IDictionary]) {
            if (@($atual.Keys) -contains $p) { $atual = $atual[$p] } else { return $null }
        } else {
            $prop = $atual.PSObject.Properties[$p]
            if ($null -eq $prop) { return $null }
            $atual = $prop.Value
        }
    }
    return $atual
}

function ConvertFrom-JsonGrande([string]$texto) {
    # O ConvertFrom-Json do Windows PowerShell 5.1 falha com arquivos acima de ~2 MB.
    if ($PSVersionTable.PSEdition -eq 'Core') {
        return ($texto | ConvertFrom-Json -AsHashtable -Depth 100)
    }
    Add-Type -AssemblyName System.Web.Extensions
    $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
    $ser.MaxJsonLength = [int]::MaxValue
    $ser.RecursionLimit = 1000
    return $ser.DeserializeObject($texto)
}

function Read-DataSourcesFromMsapp([string]$caminhoMsapp) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($caminhoMsapp)
    try {
        $entrada = $zip.Entries | Where-Object { ($_.FullName -replace '\\', '/') -ieq 'References/DataSources.json' } | Select-Object -First 1
        if ($null -eq $entrada) { return $null }
        $leitor = New-Object System.IO.StreamReader($entrada.Open(), [System.Text.Encoding]::UTF8)
        try { $texto = $leitor.ReadToEnd() } finally { $leitor.Dispose() }
        return (ConvertFrom-JsonGrande $texto)
    } finally {
        $zip.Dispose()
    }
}

function Test-Proprietario([string]$nome, [string]$email) {
    foreach ($padrao in $FiltroProprietario) {
        if (($nome -and ($nome -like $padrao)) -or ($email -and ($email -like $padrao))) { return $true }
    }
    return $false
}

# ---------------------------------------------------------------------------
Write-Etapa 'Verificando o modulo Microsoft.PowerApps.PowerShell'
if (-not (Get-Module -ListAvailable -Name Microsoft.PowerApps.PowerShell)) {
    Write-Host 'Instalando o modulo para o usuario atual...'
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    Install-Module -Name Microsoft.PowerApps.PowerShell -Scope CurrentUser -AllowClobber -Force
}
Import-Module Microsoft.PowerApps.PowerShell -DisableNameChecking

Write-Etapa 'Entrando no Power Apps (uma janela de login vai abrir)'
Add-PowerAppsAccount | Out-Null

if (-not $NomeAmbiente) {
    $ambiente = Get-PowerAppEnvironment -Default
    $NomeAmbiente = $ambiente.EnvironmentName
    Write-Host ('Ambiente padrao: ' + $ambiente.DisplayName + ' (' + $NomeAmbiente + ')')
}

New-Item -ItemType Directory -Path $PastaSaida -Force | Out-Null
$pastaPacotes = Join-Path $PastaSaida 'pacotes'
New-Item -ItemType Directory -Path $pastaPacotes -Force | Out-Null

Write-Etapa 'Listando os apps do ambiente'
$todos = @(Get-PowerApp -EnvironmentName $NomeAmbiente)
Write-Host ('Apps acessiveis no ambiente: ' + $todos.Count)

$inventario = New-Object System.Collections.Generic.List[object]
$fontes     = New-Object System.Collections.Generic.List[object]
$avisos     = New-Object System.Collections.Generic.List[object]

foreach ($app in $todos) {
    $nomeDono  = [string](Get-Prop $app @('Owner', 'displayName'))
    $emailDono = [string](Get-Prop $app @('Owner', 'email'))
    if (-not $nomeDono)  { $nomeDono  = [string](Get-Prop $app @('Internal', 'properties', 'owner', 'displayName')) }
    if (-not $emailDono) { $emailDono = [string](Get-Prop $app @('Internal', 'properties', 'owner', 'email')) }
    $tipo = [string](Get-Prop $app @('Internal', 'properties', 'appType'))
    $incluido = Test-Proprietario $nomeDono $emailDono

    $inventario.Add([pscustomobject]@{
        AppId            = $app.AppName
        App              = $app.DisplayName
        Proprietario     = $nomeDono
        EmailProprietario= $emailDono
        Tipo             = $tipo
        Criado           = (Get-Prop $app @('CreatedTime'))
        UltimaAlteracao  = (Get-Prop $app @('LastModifiedTime'))
        IncluidoNoLevantamento = $incluido
    })
    if (-not $incluido) { continue }

    Write-Host ('- ' + $app.DisplayName + '  [' + $nomeDono + ']')

    $uri = [string](Get-Prop $app @('Internal', 'properties', 'appUris', 'documentUri', 'value'))
    if (-not $uri) {
        try {
            $detalhe = Get-PowerApp -AppName $app.AppName -EnvironmentName $NomeAmbiente
            $uri = [string](Get-Prop $detalhe @('Internal', 'properties', 'appUris', 'documentUri', 'value'))
            if (-not $uri) { $uri = [string](Get-Prop $detalhe @('Internal', 'properties', 'appUris', 'documentUri', 'readonlyValue')) }
        } catch { $uri = '' }
    }
    if (-not $uri) {
        $avisos.Add([pscustomobject]@{ App = $app.DisplayName; AppId = $app.AppName; Aviso = 'Pacote (.msapp) indisponivel: app sem permissao de edicao ou de outro tipo (ex.: model-driven).' })
        continue
    }

    $arquivo = Join-Path $pastaPacotes ($app.AppName + '.msapp')
    try {
        Invoke-WebRequest -Uri $uri -OutFile $arquivo -UseBasicParsing
        $ds = Read-DataSourcesFromMsapp $arquivo
    } catch {
        $avisos.Add([pscustomobject]@{ App = $app.DisplayName; AppId = $app.AppName; Aviso = ('Falha ao baixar ou ler o pacote: ' + $_.Exception.Message) })
        continue
    }
    if ($null -eq $ds) {
        $avisos.Add([pscustomobject]@{ App = $app.DisplayName; AppId = $app.AppName; Aviso = 'Pacote sem References/DataSources.json.' })
        continue
    }

    $qtd = 0
    foreach ($fonte in @(Get-Prop $ds @('DataSources'))) {
        $apiId = [string](Get-Prop $fonte @('ApiId'))
        if ($apiId -notlike '*shared_sharepointonline*') { continue }
        $site = [string](Get-Prop $fonte @('DatasetName'))
        $lista = [string](Get-Prop $fonte @('TableName'))
        if (-not $site -or -not $lista) { continue }
        $qtd++
        $fontes.Add([pscustomobject]@{
            AppId          = $app.AppName
            App            = $app.DisplayName
            Proprietario   = $nomeDono
            NomeNoApp      = [string](Get-Prop $fonte @('Name'))
            SiteUrl        = $site.TrimEnd('/')
            ListaId        = $lista.Trim('{}').ToLowerInvariant()
        })
    }
    if ($qtd -eq 0) {
        $avisos.Add([pscustomobject]@{ App = $app.DisplayName; AppId = $app.AppName; Aviso = 'Nenhuma lista do SharePoint conectada.' })
    }
}

Write-Etapa 'Cruzando listas entre apps'
$compartilhadas = $fontes |
    Group-Object -Property { ($_.SiteUrl.ToLowerInvariant() + '|' + $_.ListaId) } |
    ForEach-Object {
        $apps = @($_.Group | Select-Object -ExpandProperty App -Unique | Sort-Object)
        [pscustomobject]@{
            SiteUrl     = $_.Group[0].SiteUrl
            ListaId     = $_.Group[0].ListaId
            NomesNoApp  = (@($_.Group | Select-Object -ExpandProperty NomeNoApp -Unique) -join '; ')
            QtdApps     = $apps.Count
            Apps        = ($apps -join '; ')
        }
    } |
    Where-Object { $_.QtdApps -ge 2 } |
    Sort-Object -Property @{ Expression = 'QtdApps'; Descending = $true }, NomesNoApp

$enc = 'UTF8'
$inventario    | Export-Csv -Path (Join-Path $PastaSaida '1-apps.csv') -NoTypeInformation -Encoding $enc -Delimiter ';'
$fontes        | Export-Csv -Path (Join-Path $PastaSaida '2-listas-por-app.csv') -NoTypeInformation -Encoding $enc -Delimiter ';'
@($compartilhadas) | Export-Csv -Path (Join-Path $PastaSaida '3-listas-compartilhadas.csv') -NoTypeInformation -Encoding $enc -Delimiter ';'
$avisos        | Export-Csv -Path (Join-Path $PastaSaida '4-avisos.csv') -NoTypeInformation -Encoding $enc -Delimiter ';'

$nApps = @($inventario | Where-Object { $_.IncluidoNoLevantamento }).Count
Write-Host ''
Write-Host ('Apps no levantamento: ' + $nApps) -ForegroundColor Green
Write-Host ('Conexoes com listas:  ' + $fontes.Count) -ForegroundColor Green
Write-Host ('Listas compartilhadas (2+ apps): ' + @($compartilhadas).Count) -ForegroundColor Green
Write-Host ('Avisos: ' + $avisos.Count) -ForegroundColor Yellow
Write-Host ('Resultados em: ' + $PastaSaida)
