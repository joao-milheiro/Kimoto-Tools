$path_csv = $args[0]
$apres_pptx = $args[1]

If ( [string]::IsNullOrEmpty($path_csv) -or !(Test-Path $path_csv) -or ($path_csv -notlike "*.csv") ){
    Write-Host ""
    Write-Host "    Qual o ficheiro CSV a importar?"
    Write-Host ""
    Write-Host "    Exemplo: folder-creator.ps1 .\data.csv"
    Write-Host ""
    Write-Host "    Se desejar copiar um ficheiro para dentro das novas pastas:"
    Write-Host "    folder-creator.ps1 .\data.csv .\apres.pptx"
    Write-Host ""
    Write-Host "    As pastas vao ser criadas na pasta atual."
    Write-Host ""
}
Else {
    Clear-Host
    $P = Import-Csv -Path $path_csv
    $P | Format-Table Sessao, Ordem, Tema, Dia, Hora, Titulo, Nome, Ficheiro
    $sn = Read-Host " Criar Pastas? s/n:"

    if ($sn -eq "s" -or $sn -eq "S") {
        for ( $i = 0; $i -lt $P.count; $i++ ) {

            # Pasta da sessão
            $pasta_sessao = ".\$($P[$i].Sessao)"
            if (!(Test-Path -Path $pasta_sessao)) {
                New-Item $pasta_sessao -ItemType Directory | Out-Null
                Write-Host "Criada sessao: $pasta_sessao"
            }

            # Formatar ordem com dois dígitos: 1 -> 01, 2 -> 02, etc.
            $ordem = $P[$i].Ordem.PadLeft(2, '0')
            $nome  = $P[$i].Nome

            # Subpasta dentro da sessão: "03 - Maria Alves"
            $pasta = "$pasta_sessao\$ordem - $nome"
            if (!(Test-Path -Path $pasta)) {
                New-Item $pasta -ItemType Directory | Out-Null
                Write-Host "Criada pasta: $pasta"
            }

            # Copiar ficheiro para a subpasta, se fornecido
            if (-not [string]::IsNullOrEmpty($apres_pptx) -and (Test-Path $apres_pptx)) {
                Copy-Item $apres_pptx -Destination $pasta
                Write-Host "Copiado '$apres_pptx' para '$pasta'"
            }
        }
    }
    Else {
        Write-Host "OK. Nada Feito..."
    }
}
