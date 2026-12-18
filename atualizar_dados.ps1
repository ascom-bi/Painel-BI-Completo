# Script de Atualização e Extração de Dados - Balanço ASCOM
# Lê a planilha controle_dados.xlsx (via OpenXML, sem depender de Excel COM)
# e gera os arquivos estruturados assets/js/dados_painel.json e dados_painel.js.

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
if (-not $ScriptDir) { $ScriptDir = Get-Location }

# Localiza arquivo Excel na pasta raiz (ignorando arquivos temporários ~$)
$excelFiles = Get-ChildItem -Path $ScriptDir -Filter "*.xlsx" | Where-Object { $_.Name -notmatch "^\~\$" }
if ($excelFiles.Count -eq 0) {
    Write-Error "Nenhum arquivo .xlsx encontrado na pasta: $ScriptDir"
    exit 1
}

$excelPath = ($excelFiles | Where-Object { $_.Name -like "*controle*" } | Select-Object -First 1).FullName
if (-not $excelPath) {
    $excelPath = ($excelFiles | Sort-Object LastWriteTime -Descending | Select-Object -First 1).FullName
}

Write-Host "Processando arquivo: $excelPath"

$mapaMeses = [ordered]@{
    "JAN" = @{ Short = "Jan"; Nome = "Janeiro" }
    "FEV" = @{ Short = "Fev"; Nome = "Fevereiro" }
    "MAR" = @{ Short = "Mar"; Nome = "Março" }
    "ABR" = @{ Short = "Abr"; Nome = "Abril" }
    "MAI" = @{ Short = "Mai"; Nome = "Maio" }
    "JUN" = @{ Short = "Jun"; Nome = "Junho" }
    "JUL" = @{ Short = "Jul"; Nome = "Julho" }
    "AGO" = @{ Short = "Ago"; Nome = "Agosto" }
    "SET" = @{ Short = "Set"; Nome = "Setembro" }
    "OUT" = @{ Short = "Out"; Nome = "Outubro" }
    "NOV" = @{ Short = "Nov"; Nome = "Novembro" }
    "DEZ" = @{ Short = "Dez"; Nome = "Dezembro" }
}

function ColLetterToIndex([string]$colLetters) {
    $sum = 0
    foreach ($ch in $colLetters.ToCharArray()) {
        $sum = $sum * 26 + ([int][char]$ch - [int][char]'A' + 1)
    }
    return $sum
}

function IndexToColLetter([int]$colIndex) {
    $colName = ""
    $n = $colIndex
    while ($n -gt 0) {
        $mod = ($n - 1) % 26
        $colName = [char]([int][char]'A' + $mod) + $colName
        $n = [Math]::Floor(($n - $mod) / 26)
    }
    return $colName
}

function Load-XlsxWorkbook([string]$path) {
    $fs = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
    try {
        function ReadXml([string]$entryName) {
            $e = $zip.GetEntry($entryName)
            if (-not $e) { return $null }
            $sr = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
            $txt = $sr.ReadToEnd()
            $sr.Close()
            $doc = New-Object System.Xml.XmlDocument
            $doc.LoadXml($txt)
            return $doc
        }

        $strings = @()
        $ssDoc = ReadXml "xl/sharedStrings.xml"
        if ($ssDoc) {
            foreach ($si in $ssDoc.sst.si) {
                $strings += $si.InnerText
            }
        }

        $wbDoc = ReadXml "xl/workbook.xml"
        $relsDoc = ReadXml "xl/_rels/workbook.xml.rels"
        $relMap = @{}
        foreach ($rel in $relsDoc.Relationships.Relationship) {
            $target = $rel.Target.TrimStart("/")
            if (-not $target.StartsWith("xl/")) { $target = "xl/$target" }
            $relMap[$rel.Id] = $target
        }

        $sheets = [ordered]@{}
        foreach ($sh in $wbDoc.workbook.sheets.sheet) {
            $rid = $sh.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
            $sDoc = ReadXml $relMap[$rid]
            $ns = New-Object System.Xml.XmlNamespaceManager($sDoc.NameTable)
            $ns.AddNamespace("m", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

            $cells = @{}
            $maxRow = 0
            $maxCol = 0

            foreach ($c in $sDoc.SelectNodes("//m:c", $ns)) {
                $ref = $c.GetAttribute("r")
                if ($ref -match "^([A-Z]+)(\d+)$") {
                    $colIdx = ColLetterToIndex $matches[1]
                    $rowIdx = [int]$matches[2]
                    if ($rowIdx -gt $maxRow) { $maxRow = $rowIdx }
                    if ($colIdx -gt $maxCol) { $maxCol = $colIdx }
                }

                $t = $c.GetAttribute("t")
                $v = $c.SelectSingleNode("m:v", $ns)
                $val = ""
                if ($t -eq "inlineStr") {
                    $isNode = $c.SelectSingleNode("m:is", $ns)
                    if ($isNode) { $val = $isNode.InnerText }
                } elseif ($v) {
                    if ($t -eq "s") {
                        $val = $strings[[int]$v.InnerText]
                    } else {
                        $val = $v.InnerText
                    }
                }
                $cells[$ref] = $val
            }

            $sheets[$sh.name.Trim()] = @{
                Cells  = $cells
                MaxRow = $maxRow
                MaxCol = $maxCol
            }
        }
        return $sheets
    } finally {
        $zip.Dispose()
        $fs.Dispose()
    }
}

function Get-CellText($sheetObj, [int]$row, [int]$col) {
    $ref = (IndexToColLetter $col) + $row
    if ($sheetObj.Cells.ContainsKey($ref)) {
        return ([string]$sheetObj.Cells[$ref]).Trim()
    }
    return ""
}

function Get-RowValues($sheetObj, [int]$rowNum, [int]$startCol, [int]$endCol) {
    $vals = @()
    for ($c = $startCol; $c -le $endCol; $c++) {
        $raw = Get-CellText $sheetObj $rowNum $c
        $num = 0
        [int]::TryParse($raw, [ref]$num) | Out-Null
        $vals += $num
    }
    return ,$vals
}

function Sum-Array($arr) {
    $s = 0
    foreach ($v in $arr) { $s += [int]$v }
    return $s
}

$sheetMap = Load-XlsxWorkbook $excelPath

# 1. Localizar Balanço Geral e detectar dinamicamente os meses da linha 4 (a partir da col B)
$sheetBalanco = $null
foreach ($k in $sheetMap.Keys) {
    if ($k -like "*Balan*o Geral*") { $sheetBalanco = $sheetMap[$k]; break }
}
if (-not $sheetBalanco) {
    throw "Aba 'Balanço Geral' não encontrada no arquivo."
}

$meses = @()
$mesesNomes = @()
$endCol = 2
for ($c = 2; $c -le $sheetBalanco.MaxCol; $c++) {
    $hdr = (Get-CellText $sheetBalanco 4 $c).ToUpper()
    if ($mapaMeses.Contains($hdr)) {
        $meses += $mapaMeses[$hdr].Short
        $mesesNomes += $mapaMeses[$hdr].Nome
        $endCol = $c
    } else {
        break
    }
}

if ($meses.Count -eq 0) {
    throw "Não foi possível detectar colunas de meses na linha 4 da aba 'Balanço Geral'."
}

Write-Host "Meses detectados ($($meses.Count)): $($meses -join ', ')"

$resumoMensal = [ordered]@{
    "instagram"           = (Get-RowValues $sheetBalanco 5 2 $endCol)
    "design"              = (Get-RowValues $sheetBalanco 6 2 $endCol)
    "siteMaterias"        = (Get-RowValues $sheetBalanco 7 2 $endCol)
    "siteAcessos"         = (Get-RowValues $sheetBalanco 8 2 $endCol)
    "newsletterEdicoes"   = (Get-RowValues $sheetBalanco 9 2 $endCol)
    "newsletterNotas"     = (Get-RowValues $sheetBalanco 10 2 $endCol)
    "farcomBoletins"      = (Get-RowValues $sheetBalanco 11 2 $endCol)
    "producaoTexto"       = (Get-RowValues $sheetBalanco 13 2 $endCol)
    "producaoAudiovisual" = (Get-RowValues $sheetBalanco 14 2 $endCol)
    "producaoDesign"      = (Get-RowValues $sheetBalanco 15 2 $endCol)
    "totalSemAcessos"     = (Get-RowValues $sheetBalanco 17 2 $endCol)
    "totalComAcessos"     = (Get-RowValues $sheetBalanco 18 2 $endCol)
}

# 2. Ler Produção Geral
$sheetProd = $null
foreach ($k in $sheetMap.Keys) {
    if ($k -like "*Produ*Geral*") { $sheetProd = $sheetMap[$k]; break }
}
if (-not $sheetProd) {
    throw "Aba 'Produção Geral' não encontrada no arquivo."
}

$producaoTexto = [ordered]@{
    "materias"         = (Get-RowValues $sheetProd 4 2 $endCol)
    "notasNewsletter"  = (Get-RowValues $sheetProd 5 2 $endCol)
    "edicoes"          = (Get-RowValues $sheetProd 6 2 $endCol)
    "legendas"         = (Get-RowValues $sheetProd 7 2 $endCol)
    "roteiros"         = (Get-RowValues $sheetProd 8 2 $endCol)
}

$producaoAudiovisual = [ordered]@{
    "reels"                = (Get-RowValues $sheetProd 9 2 $endCol)
    "stories"              = (Get-RowValues $sheetProd 10 2 $endCol)
    "boletins"             = (Get-RowValues $sheetProd 11 2 $endCol)
    "videosInstitucionais" = (Get-RowValues $sheetProd 12 2 $endCol)
}

$producaoDesign = [ordered]@{
    "cards"       = (Get-RowValues $sheetProd 13 2 $endCol)
    "carrosseis"  = (Get-RowValues $sheetProd 14 2 $endCol)
    "cartilhas"   = (Get-RowValues $sheetProd 15 2 $endCol)
    "crachas"     = (Get-RowValues $sheetProd 16 2 $endCol)
    "assinaturas" = (Get-RowValues $sheetProd 17 2 $endCol)
    "digitais"    = (Get-RowValues $sheetProd 18 2 $endCol)
    "fisicos"     = (Get-RowValues $sheetProd 19 2 $endCol)
    "impressos"   = (Get-RowValues $sheetProd 20 2 $endCol)
    "alteracoes"  = (Get-RowValues $sheetProd 21 2 $endCol)
}

$instagramFormatos = [ordered]@{
    "totalMensal" = $resumoMensal.instagram
    "carrosseis"  = $producaoDesign.carrosseis
    "cards"       = $producaoDesign.cards
    "reels"       = $producaoAudiovisual.reels
    "stories"     = $producaoAudiovisual.stories
}

# 3. Ler Demandas Detalhadas das abas dos meses
$demandas = @()
for ($mi = 0; $mi -lt $meses.Count; $mi++) {
    $mShort = $meses[$mi]
    $mNome  = $mesesNomes[$mi]

    $sMonth = $null
    foreach ($k in $sheetMap.Keys) {
        if ($k.Trim().ToLower() -eq $mShort.ToLower()) {
            $sMonth = $sheetMap[$k]
            break
        }
    }

    if ($sMonth) {
        $curArea = "Geral"
        $curCategoria = "Demanda"

        for ($r = 4; $r -le $sMonth.MaxRow; $r++) {
            $c1 = Get-CellText $sMonth $r 1
            $c2 = Get-CellText $sMonth $r 2
            $c3 = Get-CellText $sMonth $r 3

            if ($c1 -match "Total:" -and $c1 -match "INSTAGRAM|DESIGN|SITE|NEWSLETTER|FARCOM") {
                $curArea = ($c1 -split "•|Total:")[0].Trim()
                continue
            }

            if ($c1 -ne "" -and $c1 -ne "•" -and ($c2 -match "Total:\s*(\d+)" -or $c2 -eq "")) {
                $curCategoria = $c1
                continue
            }

            if ($c2 -ne "" -and $c2 -notmatch "^Total:") {
                $desc = $c2
                $qtd = 1
                if ($c3 -ne "") {
                    [int]::TryParse($c3, [ref]$qtd) | Out-Null
                }

                $demandas += [ordered]@{
                    "mes"        = $mShort
                    "mesNome"    = $mNome
                    "area"       = $curArea
                    "categoria"  = $curCategoria
                    "descricao"  = $desc
                    "quantidade" = $qtd
                }
            }
        }
    }
}

# 4. Totais Consolidados calculados dinamicamente a partir das séries da planilha
$totais = [ordered]@{
    "totalSemAcessos"   = (Sum-Array $resumoMensal.totalSemAcessos)
    "totalComAcessos"   = (Sum-Array $resumoMensal.totalComAcessos)
    "texto"             = (Sum-Array $resumoMensal.producaoTexto)
    "design"            = (Sum-Array $resumoMensal.producaoDesign)
    "audiovisual"       = (Sum-Array $resumoMensal.producaoAudiovisual)
    "instagram"         = (Sum-Array $resumoMensal.instagram)
    "siteMaterias"      = (Sum-Array $resumoMensal.siteMaterias)
    "siteAcessos"       = (Sum-Array $resumoMensal.siteAcessos)
    "newsletterEdicoes" = (Sum-Array $resumoMensal.newsletterEdicoes)
    "newsletterNotas"   = (Sum-Array $resumoMensal.newsletterNotas)
    "farcomBoletins"    = (Sum-Array $resumoMensal.farcomBoletins)
}

$primeiroMes = $mesesNomes[0]
$ultimoMes   = $mesesNomes[$mesesNomes.Count - 1]

$dadosConsolidados = [ordered]@{
    "meta" = [ordered]@{
        "titulo"        = "Balanço de Produção ASCOM 2026"
        "periodo"       = "$primeiroMes a $ultimoMes de 2026"
        "geradoEm"      = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        "arquivoOrigem" = [System.IO.Path]::GetFileName($excelPath)
    }
    "meses"               = $meses
    "mesesNomes"          = $mesesNomes
    "totais"              = $totais
    "resumoMensal"        = $resumoMensal
    "producaoTexto"       = $producaoTexto
    "producaoAudiovisual" = $producaoAudiovisual
    "producaoDesign"      = $producaoDesign
    "instagram"           = $instagramFormatos
    "demandas"            = $demandas
}

$utf8NoBom = [System.Text.UTF8Encoding]::new($false)

$json = $dadosConsolidados | ConvertTo-Json -Depth 6
$jsonPath = Join-Path $ScriptDir "assets\js\dados_painel.json"
[System.IO.File]::WriteAllText($jsonPath, $json, $utf8NoBom)

$jsContent = "// Base de Dados Consolidada do Balanço ASCOM 2026`nwindow.DADOS_PAINEL = " + $json + ";`n"
$jsPath = Join-Path $ScriptDir "assets\js\dados_painel.js"
[System.IO.File]::WriteAllText($jsPath, $jsContent, $utf8NoBom)

Write-Host "Extração concluída com sucesso!"
Write-Host "Período: $($dadosConsolidados.meta.periodo)"
Write-Host "Total sem acessos: $($totais.totalSemAcessos) | Acessos: $($totais.siteAcessos)"
Write-Host "Total de registros detalhados: $($demandas.Count)"
Write-Host "Arquivo JS gerado: $jsPath"
