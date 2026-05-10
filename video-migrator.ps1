$path_csv = $args[0]
$pasta_origem = $args[1]

# --- Validação de argumentos ---
if ([string]::IsNullOrEmpty($path_csv) -or !(Test-Path $path_csv) -or ($path_csv -notlike "*.csv")) {
    Write-Host ""
    Write-Host "    Uso: video-migrator.ps1 <ficheiro.csv> <pasta_origem>"
    Write-Host ""
    Write-Host "    Exemplo: video-migrator.ps1 .\dados.csv .\videos"
    Write-Host ""
    Write-Host "    CSV deve ter colunas: Sessao, Ordem, Nome, ID"
    Write-Host ""
    exit
}

if ([string]::IsNullOrEmpty($pasta_origem) -or !(Test-Path $pasta_origem)) {
    Write-Host ""
    Write-Host "    ERRO: Pasta de origem nao encontrada: '$pasta_origem'"
    Write-Host ""
    exit
}

Clear-Host

$P = Import-Csv -Path $path_csv

# --- Listas de resultados ---
$encontrados     = @()
$nao_encontrados = @()
$nao_mp4         = @()
$multiplos       = @()

Write-Host ""
Write-Host "  A verificar ficheiros..." -ForegroundColor Cyan
Write-Host ""

foreach ($linha in $P) {
    $id     = $linha.ID
    $ordem  = $linha.Ordem
    $sessao = $linha.Sessao
    $nome   = $linha.Nome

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

        if ($ficheiro.Extension -ne ".mp4") {
            $nao_mp4 += [PSCustomObject]@{ Linha = $linha; Ficheiro = $ficheiro }
            Write-Host "  [NAO E MP4]       ID: $id  ->  encontrado como '$($ficheiro.Name)'" -ForegroundColor Yellow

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
Write-Host "    OK (MP4 encontrado):    $($encontrados.Count)"     -ForegroundColor Green
Write-Host "    Nao encontrados:        $($nao_encontrados.Count)"  -ForegroundColor Red
Write-Host "    Encontrados (nao MP4):  $($nao_mp4.Count)"         -ForegroundColor Yellow
Write-Host "    Multiplos ficheiros:    $($multiplos.Count)"        -ForegroundColor Magenta
Write-Host "  -----------------------------------------------"
Write-Host ""

# --- Só avança se houver ficheiros válidos ---
if ($encontrados.Count -eq 0) {
    Write-Host "  Nenhum ficheiro MP4 valido encontrado. Nada a copiar." -ForegroundColor Red
    Write-Host ""
    exit
}

# --- Pré-visualização ---
Write-Host "  Ficheiros a copiar:" -ForegroundColor Cyan
Write-Host ""
foreach ($item in $encontrados) {
    $id            = $item.Linha.ID
    $ordem         = $item.Linha.Ordem.PadLeft(2, '0')
    $sessao        = $item.Linha.Sessao
    $nome          = $item.Linha.Nome
    $nome_subpasta = "$ordem - $nome"
    Write-Host "    '$($item.Ficheiro.Name)'  ->  '$sessao\$nome_subpasta\$($item.Ficheiro.Name)'" -ForegroundColor Gray
}
Write-Host ""

$sn = Read-Host "  Copiar os $($encontrados.Count) ficheiro(s) MP4? s/n"

if ($sn -eq "s" -or $sn -eq "S") {

    Write-Host ""
    $copiados = 0
    $erros    = 0

    foreach ($item in $encontrados) {
        $id     = $item.Linha.ID
        $ordem  = $item.Linha.Ordem.PadLeft(2, '0')
        $sessao = $item.Linha.Sessao
        $nome   = $item.Linha.Nome

        # Criar pasta da sessão se não existir
        $pasta_sessao = Join-Path $pasta_origem $sessao
        if (!(Test-Path -Path $pasta_sessao)) {
            New-Item $pasta_sessao -ItemType Directory | Out-Null
            Write-Host "  Pasta criada: $pasta_sessao" -ForegroundColor Cyan
        }

        # Criar subpasta "$ordem - $nome" dentro da sessão
        $nome_subpasta = "$ordem - $nome"
        $pasta_destino = Join-Path $pasta_sessao $nome_subpasta
        if (!(Test-Path -Path $pasta_destino)) {
            New-Item $pasta_destino -ItemType Directory | Out-Null
            Write-Host "  Pasta criada: $pasta_destino" -ForegroundColor Cyan
        }

        $origem_path  = $item.Ficheiro.FullName
        $destino_path = Join-Path $pasta_destino $item.Ficheiro.Name

        try {
            Copy-Item -Path $origem_path -Destination $destino_path -ErrorAction Stop
            Write-Host "  [COPIADO]  '$($item.Ficheiro.Name)'  ->  '$sessao\$nome_subpasta\'" -ForegroundColor Green
            $copiados++
        } catch {
            Write-Host "  [ERRO]     Nao foi possivel copiar '$($item.Ficheiro.Name)': $_" -ForegroundColor Red
            $erros++
        }
    }

    Write-Host ""
    Write-Host "  -----------------------------------------------"
    Write-Host "  Copiados com sucesso:  $copiados" -ForegroundColor Green
    if ($erros -gt 0) {
        Write-Host "  Erros ao copiar:       $erros" -ForegroundColor Red
    }
    Write-Host "  -----------------------------------------------"
    Write-Host ""

} else {
    Write-Host ""
    Write-Host "  OK. Nada copiado."
    Write-Host ""
}
