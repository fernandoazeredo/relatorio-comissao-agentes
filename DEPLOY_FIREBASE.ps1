param(
    [string]$FirebaseProjectId = "relatorio-comissao-agentes"
)

$ErrorActionPreference = "Stop"
$ProjectIdOficial = "relatorio-comissao-agentes"
$HostingUrl = "https://relatorio-comissao-agentes.web.app"

if ($FirebaseProjectId -ne $ProjectIdOficial) {
    throw "Project ID inválido. Este projeto deve usar exclusivamente '$ProjectIdOficial'."
}

if (-not (Test-Path -LiteralPath (Join-Path $PSScriptRoot "firebase.json"))) {
    throw "firebase.json não encontrado na pasta do projeto."
}

if (-not (Test-Path -LiteralPath (Join-Path $PSScriptRoot "public\index.html"))) {
    throw "public\index.html não encontrado."
}

if (-not (Get-Command firebase -ErrorAction SilentlyContinue)) {
    throw "Firebase CLI não encontrado. Instale-o com: npm install -g firebase-tools"
}

Push-Location $PSScriptRoot
try {
    Write-Host "Validando acesso ao Firebase..." -ForegroundColor Cyan
    $ProjectsJson = & firebase projects:list --json
    if ($LASTEXITCODE -ne 0) {
        throw "Não foi possível validar o acesso ao Firebase. Execute: firebase login"
    }

    $Projects = $ProjectsJson | ConvertFrom-Json
    $ProjectFound = @($Projects.result) | Where-Object { $_.projectId -eq $ProjectIdOficial }
    if (-not $ProjectFound) {
        throw "O projeto Firebase '$ProjectIdOficial' não está acessível na conta conectada."
    }

    Write-Host "Publicando somente o Firebase Hosting em '$ProjectIdOficial'..." -ForegroundColor Cyan
    & firebase deploy --only hosting --project $ProjectIdOficial
    if ($LASTEXITCODE -ne 0) {
        throw "O deploy do Firebase Hosting falhou."
    }

    Write-Host "Release complete!" -ForegroundColor Green
    Write-Host "URL final: $HostingUrl" -ForegroundColor Green
}
finally {
    Pop-Location
}
