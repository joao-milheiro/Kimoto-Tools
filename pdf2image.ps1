$path_pdf   = $args[0]
$densidade  = if ($args[1]) { $args[1] } else { 200 }
$qualidade  = if ($args[2]) { $args[2] } else { 90 }
$formato    = if ($args[3]) { $args[3].ToLower() } else { "jpg" }

# --- Validação de argumentos ---
if ([string]::IsNullOrEmpty($path_pdf) -or !(Test-Path $path_pdf) -or ($path_pdf -notlike "*.pdf")) {
    Write-Host ""
    Write-Host "    Uso: script.ps1 <ficheiro.pdf> [densidade] [qualidade] [jpg|png]"
    Write-Host ""
    Write-Host "    Exemplo: script.ps1 .\documento.pdf 300 90 png"
    Write-Host ""
    Write-Host "    Valores por omissao:"
    Write-Host "      densidade : 200"
    Write-Host "      qualidade : 90"
    Write-Host "      formato   : jpg"
    Write-Host ""
    exit
}

if ($formato -ne "jpg" -and $formato -ne "png") {
    Write-Host ""
    Write-Host "    ERRO: Formato invalido '$formato'. Use 'jpg' ou 'png'." -ForegroundColor Red
    Write-Host ""
    exit
}

# --- Verificar se o ImageMagick está disponível ---
if (!(Get-Command magick -ErrorAction SilentlyContinue)) {
    Write-Host ""
    Write-Host "    ERRO: 'magick' nao encontrado. Verifique se o ImageMagick esta instalado e no PATH." -ForegroundColor Red
    Write-Host ""
    exit
}

Clear-Host

# --- Preparar nomes ---
$nome_base   = [System.IO.Path]::GetFileNameWithoutExtension($path_pdf)
$pasta_output = Join-Path (Split-Path $path_pdf) "$nome_base`_imagens"
$prefixo     = Join-Path $pasta_output "$nome_base`_"

# Criar pasta de output
if (!(Test-Path $pasta_output)) {
    New-Item $pasta_output -ItemType Directory | Out-Null
}

# --- Resumo antes de executar ---
Write-Host ""
Write-Host "  -----------------------------------------------"
Write-Host "  Ficheiro  : $path_pdf"                          -ForegroundColor Cyan
Write-Host "  Densidade : $densidade dpi"
Write-Host "  Qualidade : $qualidade"
Write-Host "  Formato   : $formato"
Write-Host "  Output    : $pasta_output"
Write-Host "  -----------------------------------------------"
Write-Host ""

$sn = Read-Host "  Converter? s/n"
if ($sn -ne "s" -and $sn -ne "S") {
    Write-Host ""
    Write-Host "  OK. Nada feito."
    Write-Host ""
    exit
}

# --- Executar conversão ---
Write-Host ""
Write-Host "  A converter..." -ForegroundColor Cyan
Write-Host ""

$args_magick = @(
    "-density", $densidade,
    $path_pdf,
    "-background", "white",
    "-alpha", "background",
    "-alpha", "off",
    "-quality", $qualidade,
    "$prefixo%04d.$formato"
)

try {
    & magick @args_magick
    if ($LASTEXITCODE -ne 0) {
        Write-Host "  [ERRO]  O ImageMagick terminou com erro (codigo $LASTEXITCODE)." -ForegroundColor Red
        exit
    }
} catch {
    Write-Host "  [ERRO]  Falha ao executar o ImageMagick: $_" -ForegroundColor Red
    exit
}

# --- Resultado ---
$ficheiros_gerados = Get-ChildItem -Path $pasta_output -Filter "*.$formato"
Write-Host ""
Write-Host "  -----------------------------------------------"
Write-Host "  Conversao concluida!" -ForegroundColor Green
Write-Host "  Imagens geradas: $($ficheiros_gerados.Count)" -ForegroundColor Green
Write-Host "  Pasta: $pasta_output"
Write-Host "  -----------------------------------------------"
Write-Host ""
# --- Pergunta se quer criar PowerPoint ---
Write-Host ""
$sn_pptx = Read-Host "  Criar PowerPoint com as imagens geradas? [S/n]"
if ($sn_pptx -ne "n" -and $sn_pptx -ne "N") {

    Write-Host ""
    Write-Host "  A criar PowerPoint..." -ForegroundColor Cyan

    # Verificar se o PowerPoint está disponível
    try {
        $pptx_app = New-Object -ComObject PowerPoint.Application
    } catch {
        Write-Host "  ERRO: Nao foi possivel iniciar o PowerPoint. Verifique se esta instalado." -ForegroundColor Red
        exit
    }

    $imagens = Get-ChildItem -Path $pasta_output -Filter "*.$formato" | Sort-Object Name

    if ($imagens.Count -eq 0) {
        Write-Host "  ERRO: Nenhuma imagem encontrada em '$pasta_output'." -ForegroundColor Red
        exit
    }

    $pptx_app.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
    $apresentacao = $pptx_app.Presentations.Add()

	# Dimensões baseadas na primeira imagem via ImageMagick
    $identify = & magick identify -format "%w %h" $imagens[0].FullName
    $dims     = $identify.Trim().Split(" ")
    $img_w    = [int]$dims[0]
    $img_h    = [int]$dims[1]

    $slide_w = [math]::Round($img_w * 72 / 96, 2)
    $slide_h = [math]::Round($img_h * 72 / 96, 2)

    $apresentacao.PageSetup.SlideWidth  = $slide_w
    $apresentacao.PageSetup.SlideHeight = $slide_h

    $count = 0
    foreach ($imagem in $imagens) {
        $slide = $apresentacao.Slides.Add($apresentacao.Slides.Count + 1, 12) # 12 = ppLayoutBlank
        $slide.Background.Fill.ForeColor.RGB = 0x000000
        $slide.Background.Fill.Solid()

        $slide.Shapes.AddPicture(
            $imagem.FullName,
            [Microsoft.Office.Core.MsoTriState]::msoFalse,
            [Microsoft.Office.Core.MsoTriState]::msoTrue,
            0, 0, $slide_w, $slide_h
        ) | Out-Null

        $count++
        Write-Host "  [$count/$($imagens.Count)]  $($imagem.Name)" -ForegroundColor Gray
    }

    Write-Host ""
    Write-Host "  -----------------------------------------------"
    Write-Host "  PowerPoint criado com $count slide(s)!" -ForegroundColor Green
    Write-Host "  Use 'Guardar Como' no PowerPoint para gravar." -ForegroundColor Green
    Write-Host "  -----------------------------------------------"
    Write-Host ""
}