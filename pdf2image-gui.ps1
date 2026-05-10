Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# --- Janela principal ---
$form = New-Object System.Windows.Forms.Form
$form.Text = "PDF para Imagem - ImageMagick"
$form.Size = New-Object System.Drawing.Size(540, 520)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false
$form.BackColor = [System.Drawing.Color]::FromArgb(245, 245, 245)

# --- Função auxiliar para labels ---
function New-Label($texto, $x, $y, $largura = 120) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $texto
    $l.Location = New-Object System.Drawing.Point($x, $y)
    $l.Size = New-Object System.Drawing.Size($largura, 22)
    $l.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    return $l
}

# ==============================
#  SECÇÃO: Ficheiro PDF
# ==============================
$form.Controls.Add((New-Label "Ficheiro PDF:" 20 20))

$txt_pdf = New-Object System.Windows.Forms.TextBox
$txt_pdf.Location = New-Object System.Drawing.Point(20, 44)
$txt_pdf.Size = New-Object System.Drawing.Size(390, 24)
$txt_pdf.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$txt_pdf.ReadOnly = $true
$form.Controls.Add($txt_pdf)

$btn_procurar = New-Object System.Windows.Forms.Button
$btn_procurar.Text = "Procurar..."
$btn_procurar.Location = New-Object System.Drawing.Point(420, 42)
$btn_procurar.Size = New-Object System.Drawing.Size(90, 26)
$btn_procurar.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$btn_procurar.Add_Click({
    $dialogo = New-Object System.Windows.Forms.OpenFileDialog
    $dialogo.Filter = "Ficheiros PDF (*.pdf)|*.pdf"
    $dialogo.Title  = "Seleccionar ficheiro PDF"
    if ($dialogo.ShowDialog() -eq "OK") {
        $txt_pdf.Text = $dialogo.FileName
    }
})
$form.Controls.Add($btn_procurar)

# ==============================
#  SECÇÃO: Densidade e Qualidade
# ==============================
$form.Controls.Add((New-Label "Densidade (dpi):" 20 90))

$txt_densidade = New-Object System.Windows.Forms.NumericUpDown
$txt_densidade.Location = New-Object System.Drawing.Point(20, 114)
$txt_densidade.Size = New-Object System.Drawing.Size(100, 24)
$txt_densidade.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$txt_densidade.Minimum = 72
$txt_densidade.Maximum = 1200
$txt_densidade.Value = 200
$form.Controls.Add($txt_densidade)

$form.Controls.Add((New-Label "Qualidade:" 160 90))

$txt_qualidade = New-Object System.Windows.Forms.NumericUpDown
$txt_qualidade.Location = New-Object System.Drawing.Point(160, 114)
$txt_qualidade.Size = New-Object System.Drawing.Size(100, 24)
$txt_qualidade.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$txt_qualidade.Minimum = 1
$txt_qualidade.Maximum = 100
$txt_qualidade.Value = 90
$form.Controls.Add($txt_qualidade)

# ==============================
#  SECÇÃO: Formato de output
# ==============================
$form.Controls.Add((New-Label "Formato:" 300 90))

$radio_jpg = New-Object System.Windows.Forms.RadioButton
$radio_jpg.Text = "JPG"
$radio_jpg.Location = New-Object System.Drawing.Point(300, 112)
$radio_jpg.Size = New-Object System.Drawing.Size(60, 24)
$radio_jpg.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$radio_jpg.Checked = $true
$form.Controls.Add($radio_jpg)

$radio_png = New-Object System.Windows.Forms.RadioButton
$radio_png.Text = "PNG"
$radio_png.Location = New-Object System.Drawing.Point(365, 112)
$radio_png.Size = New-Object System.Drawing.Size(60, 24)
$radio_png.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$form.Controls.Add($radio_png)

# ==============================
#  SECÇÃO: Pasta de output
# ==============================
$form.Controls.Add((New-Label "Pasta de output:" 20 155))

$txt_output = New-Object System.Windows.Forms.TextBox
$txt_output.Location = New-Object System.Drawing.Point(20, 178)
$txt_output.Size = New-Object System.Drawing.Size(390, 24)
$txt_output.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$txt_output.ReadOnly = $true
$txt_output.ForeColor = [System.Drawing.Color]::Gray
$txt_output.Text = "(gerada automaticamente junto ao PDF)"
$form.Controls.Add($txt_output)

$btn_output = New-Object System.Windows.Forms.Button
$btn_output.Text = "Alterar..."
$btn_output.Location = New-Object System.Drawing.Point(420, 176)
$btn_output.Size = New-Object System.Drawing.Size(90, 26)
$btn_output.Font = New-Object System.Drawing.Font("Segoe UI", 9)
$btn_output.Add_Click({
    $dialogo = New-Object System.Windows.Forms.FolderBrowserDialog
    $dialogo.Description = "Seleccionar pasta de output"
    if ($dialogo.ShowDialog() -eq "OK") {
        $txt_output.Text = $dialogo.SelectedPath
        $txt_output.ForeColor = [System.Drawing.Color]::Black
    }
})
$form.Controls.Add($btn_output)

# ==============================
#  BOTÃO: Converter
# ==============================
$btn_converter = New-Object System.Windows.Forms.Button
$btn_converter.Text = "Converter"
$btn_converter.Location = New-Object System.Drawing.Point(20, 220)
$btn_converter.Size = New-Object System.Drawing.Size(490, 34)
$btn_converter.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$btn_converter.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 212)
$btn_converter.ForeColor = [System.Drawing.Color]::White
$btn_converter.FlatStyle = "Flat"
$form.Controls.Add($btn_converter)

#===============================
#BOTÃO: PowerPoint
#===============================
$btn_pptx = New-Object System.Windows.Forms.Button
$btn_pptx.Text = "Criar PowerPoint"
$btn_pptx.Location = New-Object System.Drawing.Point(20, 258)
$btn_pptx.Size = New-Object System.Drawing.Size(490, 34)
$btn_pptx.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$btn_pptx.BackColor = [System.Drawing.Color]::FromArgb(210, 83, 28)
$btn_pptx.ForeColor = [System.Drawing.Color]::White
$btn_pptx.FlatStyle = "Flat"
$btn_pptx.Enabled = $false
$form.Controls.Add($btn_pptx)

# ==============================
#  ÁREA DE LOG
# ==============================
$form.Controls.Add((New-Label "Log:" 20 268))

$txt_log = New-Object System.Windows.Forms.RichTextBox
$txt_log.Location = New-Object System.Drawing.Point(20, 288)
$txt_log.Size = New-Object System.Drawing.Size(490, 180)
$txt_log.Font = New-Object System.Drawing.Font("Consolas", 8.5)
$txt_log.BackColor = [System.Drawing.Color]::FromArgb(30, 30, 30)
$txt_log.ForeColor = [System.Drawing.Color]::White
$txt_log.ReadOnly = $true
$txt_log.ScrollBars = "Vertical"
$form.Controls.Add($txt_log)

# --- Função para escrever no log com cores ---
function Write-Log($mensagem, $cor = [System.Drawing.Color]::White) {
    $txt_log.SelectionStart = $txt_log.TextLength
    $txt_log.SelectionLength = 0
    $txt_log.SelectionColor = $cor
    $txt_log.AppendText("$mensagem`n")
    $txt_log.ScrollToCaret()
    $form.Refresh()
}

# ==============================
#  LÓGICA DO BOTÃO CONVERTER
# ==============================
$btn_converter.Add_Click({

    $txt_log.Clear()

    # Validações
    if ([string]::IsNullOrEmpty($txt_pdf.Text) -or !(Test-Path $txt_pdf.Text)) {
        Write-Log "  ERRO: Seleccione um ficheiro PDF valido." ([System.Drawing.Color]::Salmon)
        return
    }

    if (!(Get-Command magick -ErrorAction SilentlyContinue)) {
        Write-Log "  ERRO: 'magick' nao encontrado. Verifique se o ImageMagick esta no PATH." ([System.Drawing.Color]::Salmon)
        return
    }

    $path_pdf  = $txt_pdf.Text
    $densidade = [int]$txt_densidade.Value
    $qualidade = [int]$txt_qualidade.Value
    $script:formato   = if ($radio_jpg.Checked) { "jpg" } else { "png" }

    # Pasta de output
    $nome_base = [System.IO.Path]::GetFileNameWithoutExtension($path_pdf)
    if ($txt_output.ForeColor -eq [System.Drawing.Color]::Gray -or [string]::IsNullOrEmpty($txt_output.Text)) {
        $script:pasta_output = Join-Path (Split-Path $path_pdf) "$nome_base`_imagens"
    } else {
        $script:pasta_output = $txt_output.Text
    }

    if (!(Test-Path $pasta_output)) {
        New-Item $pasta_output -ItemType Directory | Out-Null
    }

    $prefixo = Join-Path $pasta_output "$nome_base`_"

    Write-Log "  Ficheiro  : $path_pdf"      ([System.Drawing.Color]::Cyan)
    Write-Log "  Densidade : $densidade dpi"  ([System.Drawing.Color]::Cyan)
    Write-Log "  Qualidade : $qualidade"      ([System.Drawing.Color]::Cyan)
    Write-Log "  Formato   : $formato"        ([System.Drawing.Color]::Cyan)
    Write-Log "  Output    : $pasta_output"   ([System.Drawing.Color]::Cyan)
    Write-Log ""

    $btn_converter.Enabled = $false
    $btn_converter.Text = "A converter..."

    $args_magick = "-density $densidade " +
       "`"$path_pdf`" " +
       "-background white " +
       "-alpha background " +
       "-alpha off " +
       "-quality $qualidade " +
       "`"$prefixo%04d.$formato`""

    Write-Log "  A executar conversao..." ([System.Drawing.Color]::Yellow)

    $job = Start-Job -ScriptBlock {
        param($cmd)
        Invoke-Expression $cmd 2>&1
    } -ArgumentList "magick $args_magick"

    # Aguarda sem bloquear a UI
    while ($job.State -eq "Running") {
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 100
    }

    $output = Receive-Job -Job $job
    Remove-Job -Job $job

    if ($output) {
        Write-Log "  ERRO: $output" ([System.Drawing.Color]::Salmon)
    } else {
        $gerados = (Get-ChildItem -Path $pasta_output -Filter "*.$formato").Count
        Write-Log "  Conversao concluida!" ([System.Drawing.Color]::LightGreen)
        Write-Log "  $gerados imagem(ns) gerada(s) em:" ([System.Drawing.Color]::LightGreen)
        Write-Log "  $pasta_output" ([System.Drawing.Color]::LightGreen)
		$btn_pptx.Enabled = $true
        }
    catch {
        Write-Log "  ERRO: $_" ([System.Drawing.Color]::Salmon)
    }

    $btn_converter.Enabled = $true
    $btn_converter.Text = "Converter"
	
})

#=========================
# Logica Botão PowerPoint
#=========================
$btn_pptx.Add_Click({

    if ([string]::IsNullOrEmpty($script:pasta_output) -or !(Test-Path $script:pasta_output)) {
        Write-Log "  ERRO: Pasta de imagens nao encontrada." ([System.Drawing.Color]::Salmon)
        return
    }

    $imagens = Get-ChildItem -Path $script:pasta_output -Filter "*.$script:formato" |
               Sort-Object Name

    if ($imagens.Count -eq 0) {
        Write-Log "  ERRO: Nenhuma imagem encontrada em '$pasta_output'." ([System.Drawing.Color]::Salmon)
        return
    }

    Write-Log "" 
    Write-Log "  A criar PowerPoint com $($imagens.Count) slide(s)..." ([System.Drawing.Color]::Yellow)

    try {
        $pptx_app = New-Object -ComObject PowerPoint.Application
        $pptx_app.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue

        $apresentacao = $pptx_app.Presentations.Add()

        # Dimensões do slide em pontos (1 cm = 28.35 pt)
        # Usar dimensões da primeira imagem para definir o tamanho dos slides
        $img_ref = [System.Drawing.Image]::FromFile($imagens[0].FullName)
        $img_w   = $img_ref.Width
        $img_h   = $img_ref.Height
        $img_ref.Dispose()

        # Converter píxeis para pontos (assumindo 96 dpi do PowerPoint)
        $slide_w = [math]::Round($img_w * 72 / 96, 2)
        $slide_h = [math]::Round($img_h * 72 / 96, 2)

        $apresentacao.PageSetup.SlideWidth  = $slide_w
        $apresentacao.PageSetup.SlideHeight = $slide_h

        foreach ($imagem in $imagens) {
            $slide = $apresentacao.Slides.Add($apresentacao.Slides.Count + 1, 12) # 12 = ppLayoutBlank
            $slide.Background.Fill.ForeColor.RGB = 0x000000
            $slide.Background.Fill.Solid()

            $pic = $slide.Shapes.AddPicture(
                $imagem.FullName,
                [Microsoft.Office.Core.MsoTriState]::msoFalse,
                [Microsoft.Office.Core.MsoTriState]::msoTrue,
                0, 0, $slide_w, $slide_h
            )

            Write-Log "  Slide adicionado: $($imagem.Name)" ([System.Drawing.Color]::Gray)
            [System.Windows.Forms.Application]::DoEvents()
        }

        Write-Log "" 
        Write-Log "  PowerPoint criado com $($imagens.Count) slide(s)!" ([System.Drawing.Color]::LightGreen)
        Write-Log "  Use 'Guardar Como' no PowerPoint para gravar o ficheiro." ([System.Drawing.Color]::LightGreen)

    } catch {
        Write-Log "  ERRO ao criar PowerPoint: $_" ([System.Drawing.Color]::Salmon)
    }
})




# --- Mostrar janela ---
$form.Add_Shown({ $form.Activate() })
[void]$form.ShowDialog()