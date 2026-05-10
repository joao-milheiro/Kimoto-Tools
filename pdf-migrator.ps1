$path_csv = $args[0]
$pasta_origem = $args[1]
$pasta_destino = $args[2]

# --- Validação de argumentos ---
if ([string]::IsNullOrEmpty($path_csv) -or !(Test-Path $path_csv) -or ($path_csv -notlike "*.csv")) {
    Write-Host ""
    Write-Host "    Uso: pdf-migrator.ps1 <ficheiro.csv> <pasta_origem> <pasta_destino>"
    Write-Host ""
    Write-Host "    Exemplo: pdf-migrator.ps1 .\dados.csv .\originais .\destino"
    Write-Host ""
    Write-Host "    CSV deve ter colunas: ID, SP-ID"
    Write-Host ""
    exit
}

if ([string]::IsNullOrEmpty($pasta_origem) -or !(Test-Path $pasta_origem)) {
    Write-Host ""
    Write-Host "    ERRO: Pasta de origem nao encontrada: '$pasta_origem'"
    Write-Host ""
    exit
}

if ([string]::IsNullOrEmpty($pasta_destino)) {
    Write-Host ""
    Write-Host "    ERRO: Pasta de destino nao especificada."
    Write-Host ""
    exit
}

Clear-Host

$P = Import-Csv -Path $path_csv

# --- Listas de resultados ---
$encontrados     = @()
$nao_encontrados = @()
$nao_pdf         = @()
$multiplos       = @()

Write-Host ""
Write-Host "  A verificar ficheiros..." -ForegroundColor Cyan
Write-Host ""

foreach ($linha in $P) {
    $id   = $linha.ID
    $spid = $linha.'SP-ID'

    # Procurar ficheiros cujo nome comece por ID
    $ficheiros = Get-ChildItem -Path $pasta_origem -File | Where-Object { $_.BaseName -like "$id*" }

    if ($ficheiros.Count -eq 0) {
        $nao_encontrados += $linha
        Write-Host "  [NAO ENCONTRADO]  ID: $id" -ForegroundColor Red

    } elseif ($ficheiros.Count -gt 1) {
        $multiplos += $linha
        Write-Host "  [MULTIPLOS]       ID: $id  ->  $($ficheiros.Count) ficheiros encontrados:" -ForegroundColor Magenta
        foreach ($f in $ficheiros) {
            Write-Host "                    - $($f.Name)" -ForegroundColor Magenta
        }

    } else {
        $ficheiro = $ficheiros[0]

        if ($ficheiro.Extension -ne ".pdf") {
            $nao_pdf += [PSCustomObject]@{ Linha = $linha; Ficheiro = $ficheiro }
            Write-Host "  [NAO E PDF]       ID: $id  ->  encontrado como '$($ficheiro.Name)'" -ForegroundColor Yellow

        } else {
            $encontrados += [PSCustomObject]@{ Linha = $linha; Ficheiro = $ficheiro }
            Write-Host "  [OK]              ID: $id  ->  '$($ficheiro.Name)'" -ForegroundColor Green
        }
    }
}

# --- Resumo ---
Write-Host ""
Write-Host "  -----------------------------------------------"
Write-Host "  Resumo:" -ForegroundColor Cyan
Write-Host "    OK (PDF encontrado):    $($encontrados.Count)"     -ForegroundColor Green
Write-Host "    Nao encontrados:        $($nao_encontrados.Count)"  -ForegroundColor Red
Write-Host "    Encontrados (nao PDF):  $($nao_pdf.Count)"         -ForegroundColor Yellow
Write-Host "    Multiplos ficheiros:    $($multiplos.Count)"        -ForegroundColor Magenta
Write-Host "  -----------------------------------------------"
Write-Host ""

# --- Só avança se houver ficheiros válidos ---
if ($encontrados.Count -eq 0) {
    Write-Host "  Nenhum ficheiro PDF valido encontrado. Nada a fazer." -ForegroundColor Red
    Write-Host ""
    exit
}

# --- Pergunta se quer copiar ou mover ---
Write-Host "  O que pretende fazer com os $($encontrados.Count) ficheiro(s) PDF?" -ForegroundColor Cyan
Write-Host "    [c] Copiar"
Write-Host "    [m] Mover"
Write-Host "    [n] Nao fazer nada"
Write-Host ""
$opcao = Read-Host "  Opcao"

if ($opcao -ne "c" -and $opcao -ne "C" -and $opcao -ne "m" -and $opcao -ne "M") {
    Write-Host ""
    Write-Host "  OK. Nada feito."
    Write-Host ""
    exit
}

# Criar pasta de destino se não existir
if (!(Test-Path -Path $pasta_destino)) {
    New-Item $pasta_destino -ItemType Directory | Out-Null
    Write-Host ""
    Write-Host "  Pasta de destino criada: $pasta_destino" -ForegroundColor Cyan
}

Write-Host ""
$executados = 0
$erros      = 0

foreach ($item in $encontrados) {
    $spid         = $item.Linha.'SP-ID'
    $origem_path  = $item.Ficheiro.FullName
    $destino_path = Join-Path $pasta_destino "$spid.pdf"

    try {
        if ($opcao -eq "c" -or $opcao -eq "C") {
            Copy-Item -Path $origem_path -Destination $destino_path -ErrorAction Stop
            Write-Host "  [COPIADO]  '$($item.Ficheiro.Name)'  ->  '$spid.pdf'" -ForegroundColor Green
        } else {
            Move-Item -Path $origem_path -Destination $destino_path -ErrorAction Stop
            Write-Host "  [MOVIDO]   '$($item.Ficheiro.Name)'  ->  '$spid.pdf'" -ForegroundColor Green
        }
        $executados++
    } catch {
        Write-Host "  [ERRO]     Nao foi possivel processar '$($item.Ficheiro.Name)': $_" -ForegroundColor Red
        $erros++
    }
}

$acao = if ($opcao -eq "c" -or $opcao -eq "C") { "Copiados" } else { "Movidos" }

Write-Host ""
Write-Host "  -----------------------------------------------"
Write-Host "  $acao com sucesso:  $executados" -ForegroundColor Green
if ($erros -gt 0) {
    Write-Host "  Erros:              $erros" -ForegroundColor Red
}
Write-Host "  -----------------------------------------------"
Write-Host ""
