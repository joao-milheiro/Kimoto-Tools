# PowerShell Scripts — Utilitários de Ficheiros

Colecção de scripts PowerShell para organização de ficheiros e conversão de PDFs em imagens.

---

## Índice

- [Pré-requisitos](#pré-requisitos)
- [Configuração do PowerShell](#configuração-do-powershell)
- [Scripts disponíveis](#scripts-disponíveis)
  - [pdf2image.ps1 — Converter PDF em imagens](#pdf2imageps1--converter-pdf-em-imagens)
  - [pdf2image-gui.ps1 — Converter PDF em imagens (interface gráfica)](#pdf2image-guips1--converter-pdf-em-imagens-interface-gráfica)
  - [folder-creator.ps1 — Criar pastas a partir de CSV](#folder-migratorps1--criar-pastas-a-partir-de-csv)
  - [pdf-migrator.ps1 — Copiar/mover PDFs com renomeação](#pdf-migratorps1--copiarmover-pdfs-com-renomeação)
  - [video-migrator.ps1 — Organizar vídeos MP4 a partir de CSV](#video-migratorps1--organizar-vídeos-mp4-a-partir-de-csv)

---

## Pré-requisitos

### 1. ImageMagick

O ImageMagick é utilizado pelos scripts de conversão de PDF em imagens.

1. Aceder a [https://imagemagick.org/script/download.php#windows](https://imagemagick.org/script/download.php#windows)
2. Descarregar o instalador Windows (versão `x64`, dinâmica)
3. Durante a instalação, certificar que a opção **"Add application directory to your system path"** está seleccionada
4. Verificar a instalação abrindo o PowerShell e correndo:
   ```
   magick --version
   ```

### 2. Ghostscript

O ImageMagick depende do Ghostscript para processar ficheiros PDF. **Sem o Ghostscript, a conversão de PDFs falha.**

1. Aceder a [https://www.ghostscript.com/releases/gsdnld.html](https://www.ghostscript.com/releases/gsdnld.html)
2. Descarregar o instalador Windows (`gs_X.XX_windows_x86_64.exe`)
3. Instalar com as opções por omissão
4. Verificar a instalação:
   ```
   gswin64c --version
   ```

> **Nota:** O ImageMagick detecta o Ghostscript automaticamente após a instalação, desde que ambos estejam no PATH do sistema. Pode ser necessário reiniciar após instalar o ImageMagick

---

## Configuração do PowerShell

Por omissão, o Windows impede a execução de scripts PowerShell por razões de segurança. Para permitir a execução dos scripts desta colecção, abrir o PowerShell **como Administrador** e correr:

```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

Isto permite correr scripts locais sem assinatura digital, mantendo a protecção contra scripts descarregados da internet.

Para verificar a política actual:
```powershell
Get-ExecutionPolicy
```

---

## Scripts disponíveis

---

### pdf2image.ps1 — Converter PDF em imagens

Converte um ficheiro PDF em imagens (JPG ou PNG), uma por página, usando o ImageMagick. No final pergunta se pretende criar uma apresentação PowerPoint com as imagens geradas.

#### Utilização

```powershell
.\pdf2image.ps1 <ficheiro.pdf> [densidade] [qualidade] [jpg|png]
```

#### Argumentos

| Argumento | Descrição | Valor por omissão |
|-----------|-----------|-------------------|
| `ficheiro.pdf` | Caminho para o ficheiro PDF | *(obrigatório)* |
| `densidade` | Resolução em DPI | `200` |
| `qualidade` | Qualidade de compressão (1–100) | `90` |
| `jpg\|png` | Formato de output | `jpg` |

#### Exemplos

```powershell
# Com valores por omissão
.\pdf2image.ps1 .\documento.pdf

# Alta resolução em PNG
.\pdf2image.ps1 .\documento.pdf 300 95 png

# JPG com qualidade reduzida
.\pdf2image.ps1 .\documento.pdf 150 70 jpg
```

#### Output

As imagens são guardadas numa subpasta criada automaticamente junto ao PDF:
```
documento.pdf
documento_imagens/
  documento_0001.jpg
  documento_0002.jpg
  ...
```

---

### pdf2image-gui.ps1 — Converter PDF em imagens (interface gráfica)

Versão com interface gráfica do script anterior. Todas as opções são configuráveis através de campos e botões, sem necessidade de linha de comandos.

#### Utilização

```powershell
.\pdf2image-gui.ps1
```

Ou fazer duplo clique no ficheiro (requer ExecutionPolicy configurada).

#### Funcionalidades

- Selecção do PDF por diálogo gráfico
- Campos numéricos para densidade (72–1200 dpi) e qualidade (1–100)
- Selector de formato JPG / PNG
- Pasta de output configurável (ou gerada automaticamente)
- Log em tempo real com código de cores
- Botão **"Criar PowerPoint"** disponível após conversão concluída — abre o PowerPoint directamente para o utilizador guardar onde quiser

---

### folder-creator.ps1 — Criar pastas a partir de CSV

Lê um ficheiro CSV e cria uma estrutura de pastas com base nas colunas `Sessao`, `Ordem` e `Nome`. Opcionalmente copia um ficheiro para dentro de cada pasta criada.

#### CSV esperado

```
Sessao,Ordem,Tema,Dia,Hora,Titulo,Nome,Ficheiro
Sala A,1,...,...,...,...,Maria Alves,...
Sala A,2,...,...,...,...,João Silva,...
Sala B,1,...,...,...,...,Pedro Costa,...
```

#### Utilização

```powershell
.\folder-creator.ps1 <ficheiro.csv> [ficheiro_a_copiar]
```

#### Estrutura criada

```
Sala A/
  01 - Maria Alves/
  02 - João Silva/
Sala B/
  01 - Pedro Costa/
```

---

### pdf-migrator.ps1 — Copiar/mover PDFs com renomeação

Lê um CSV com colunas `ID` e `SP-ID`, procura ficheiros cujo nome comece por `ID` (suporta sufixos), verifica se são PDF, e permite copiá-los ou movê-los para uma pasta de destino com o nome `SP-ID.pdf`.

#### CSV esperado

```
ID,SP-ID
12345,CONF-2024-001
67890,CONF-2024-002
```

#### Utilização

```powershell
.\pdf-migrator.ps1 <ficheiro.csv> <pasta_origem> <pasta_destino>
```

#### Funcionalidades

- Match por prefixo (`ID*`) — tolera sufixos no nome do ficheiro
- Detecta e alerta ficheiros não encontrados, com formato errado, ou com múltiplos matches
- Pergunta se pretende **copiar** ou **mover** antes de executar
- Resumo final com contagens

---

### video-migrator.ps1 — Organizar vídeos MP4 a partir de CSV

Lê um CSV com colunas `Sessao`, `Ordem`, `Nome` e `ID`, procura ficheiros de vídeo cujo nome comece por `ID`, verifica se são MP4, e organiza-os numa estrutura de pastas `Sessao/Ordem - Nome/`.

#### CSV esperado

```
Sessao,Ordem,Nome,ID
Sala A,1,Maria Alves,12345
Sala A,2,João Silva,67890
```

#### Utilização

```powershell
.\video-migrator.ps1 <ficheiro.csv> <pasta_origem>
```

#### Estrutura criada

```
pasta_origem/
  Sala A/
    01 - Maria Alves/
      12345_original.mp4
    02 - João Silva/
      67890_gravacao.mp4
```

#### Funcionalidades

- Match por prefixo (`ID*`) — tolera sufixos no nome do ficheiro
- Detecta ficheiros não encontrados, com formato errado, ou com múltiplos matches
- Pré-visualização da estrutura antes de copiar
- Ordem formatada com dois dígitos (`01`, `02`, etc.)

---

## Licença

MIT — livre para usar, modificar e distribuir.
