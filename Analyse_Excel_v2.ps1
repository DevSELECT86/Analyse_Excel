$ErrorActionPreference = 'Stop'

$DossierBatch = $env:ANALYSE_EXCEL_DIR
if ([string]::IsNullOrWhiteSpace($DossierBatch)) { $DossierBatch = (Get-Location).Path }
$DossierBatch = $DossierBatch.TrimEnd('\')
$DossierFichiers = Join-Path $DossierBatch 'Fichiers'

$LargeurTitre = 80

Write-Host ''
Write-Host ('=' * $LargeurTitre)
Write-Host ('ANALYSE DES FICHIERS EXCEL (.XLSX)').PadLeft(
    [int](($LargeurTitre + 'ANALYSE DES FICHIERS EXCEL (.XLSX)'.Length) / 2)
)
Write-Host ('SUPPRESSION DE TOUTES LES FEUILLES SAUF LA PREMIÈRE').PadLeft(
    [int](($LargeurTitre + 'SUPPRESSION DE TOUTES LES FEUILLES SAUF LA PREMIÈRE'.Length) / 2)
)
Write-Host 'par Romu'.PadLeft([int](($LargeurTitre + 'par Romu'.Length) / 2))
Write-Host ('=' * $LargeurTitre)
Write-Host ''

if (-not (Test-Path -LiteralPath $DossierBatch -PathType Container)) {
    Write-Host 'ERREUR : le dossier batch est introuvable.' -ForegroundColor Red
    Write-Host ('Dossier recherché : ' + $DossierBatch) -ForegroundColor Red
    Read-Host 'Appuyez sur Entrée pour fermer'
    exit 1
}

if (-not (Test-Path -LiteralPath $DossierFichiers -PathType Container)) {
    Write-Host 'ERREUR : le dossier "Fichiers" est introuvable.' -ForegroundColor Red
    Write-Host ('Dossier recherché : ' + $DossierFichiers) -ForegroundColor Red
    Read-Host 'Appuyez sur Entrée pour fermer'
    exit 1
}

$ExcelFiles = @(Get-ChildItem -LiteralPath $DossierBatch -File -Filter '*.xlsx' |
    Where-Object { $_.Name -notlike '~$*' })

if ($ExcelFiles.Count -eq 0) {
    Write-Host 'Aucun fichier .xlsx trouvé.' -ForegroundColor Yellow
    Read-Host 'Appuyez sur Entrée pour fermer'
    exit 0
}

# Supprime toutes les feuilles sauf la première dans chaque fichier Excel.
$Excel = $null
try {
    $Excel = New-Object -ComObject Excel.Application
    $Excel.Visible = $false
    $Excel.DisplayAlerts = $false

    foreach ($Fichier in $ExcelFiles) {
        $Classeur = $null
        try {
            $Classeur = $Excel.Workbooks.Open($Fichier.FullName)

            while ($Classeur.Sheets.Count -gt 1) {
                $Classeur.Sheets.Item($Classeur.Sheets.Count).Delete()
            }

            $Classeur.Save()
            Write-Host ('Feuilles supprimées : ' + $Fichier.Name) -ForegroundColor Green
        }
        finally {
            if ($null -ne $Classeur) {
                $Classeur.Close($true)
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Classeur)
            }
        }
    }
}
finally {
    if ($null -ne $Excel) {
        $Excel.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Excel)
    }

    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
Write-Host ''
Write-Host ('Nombre de fichiers Excel : ' + $ExcelFiles.Count)
Write-Host 'Indexation de "Fichiers"...'

$TousLesFichiers = @(Get-ChildItem -LiteralPath $DossierFichiers -File -Recurse)
$IndexExact = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
$NomsFichiers = New-Object System.Collections.Generic.List[string]

foreach ($F in $TousLesFichiers) {
    $Nom = [System.IO.Path]::GetFileNameWithoutExtension($F.Name)
    [void]$IndexExact.Add($Nom)
    [void]$NomsFichiers.Add($Nom)
}

Write-Host ('Fichiers indexés : ' + $TousLesFichiers.Count)
Write-Host ''

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Get-XmlText {
    param([System.Xml.XmlNode]$Node)

    if ($null -eq $Node) { return '' }

    $Parts = New-Object System.Collections.Generic.List[string]
    foreach ($T in $Node.SelectNodes('.//*[local-name()="t"]')) {
        [void]$Parts.Add([string]$T.InnerText)
    }

    if ($Parts.Count -eq 0) { return [string]$Node.InnerText }
    return ($Parts -join '')
}

function Get-ColumnNumber {
    param([string]$Letters)

    $n = 0
    foreach ($ch in $Letters.ToUpperInvariant().ToCharArray()) {
        $n = ($n * 26) + ([int][char]$ch - [int][char]'A' + 1)
    }

    return $n
}

function Get-CellCoordinates {
    param([string]$Reference)

    $m = [regex]::Match($Reference, '^([A-Za-z]+)([0-9]+)$')
    if (-not $m.Success) { return $null }

    [pscustomobject]@{
        Col = Get-ColumnNumber $m.Groups[1].Value
        Row = [int]$m.Groups[2].Value
    }
}

function Test-CellMerged {
    param(
        [int]$Row,
        [int]$Col,
        [System.Xml.XmlNodeList]$MergeNodes
    )

    foreach ($Merge in $MergeNodes) {
        $Ref = [string]$Merge.GetAttribute('ref')
        if ([string]::IsNullOrWhiteSpace($Ref)) { continue }

        $Parts = $Ref -split ':'
        $A = Get-CellCoordinates $Parts[0]
        $B = if ($Parts.Count -gt 1) {
            Get-CellCoordinates $Parts[1]
        } else {
            $A
        }

        if ($null -eq $A -or $null -eq $B) { continue }

        if ($Row -ge [Math]::Min($A.Row, $B.Row) -and
            $Row -le [Math]::Max($A.Row, $B.Row) -and
            $Col -ge [Math]::Min($A.Col, $B.Col) -and
            $Col -le [Math]::Max($A.Col, $B.Col)) {
            return $true
        }
    }

    return $false
}

function Get-ZipEntryXml {
    param(
        [System.IO.Compression.ZipArchive]$Zip,
        [string]$EntryName
    )

    $Entry = $Zip.GetEntry($EntryName)
    if ($null -eq $Entry) { return $null }

    $Stream = $Entry.Open()
    try {
        $Reader = New-Object System.IO.StreamReader($Stream)
        try {
            $Text = $Reader.ReadToEnd()
        }
        finally {
            $Reader.Dispose()
        }
    }
    finally {
        $Stream.Dispose()
    }

    $Xml = New-Object System.Xml.XmlDocument
    $Xml.LoadXml($Text)
    return $Xml
}

function Resolve-WorksheetPath {
    param([System.IO.Compression.ZipArchive]$Zip)

    $Workbook = Get-ZipEntryXml $Zip 'xl/workbook.xml'
    if ($null -eq $Workbook) { throw 'xl/workbook.xml introuvable.' }

    $Sheets = $Workbook.SelectNodes(
        '/*[local-name()="workbook"]/*[local-name()="sheets"]/*[local-name()="sheet"]'
    )
    if ($Sheets.Count -eq 0) { throw 'Aucune feuille dans le classeur.' }

    $FirstSheet = $Sheets[0]
    $Rid = $FirstSheet.GetAttribute(
        'id',
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    )

    if ([string]::IsNullOrWhiteSpace($Rid)) {
        foreach ($Attr in $FirstSheet.Attributes) {
            if ($Attr.LocalName -eq 'id') {
                $Rid = $Attr.Value
                break
            }
        }
    }

    $Rels = Get-ZipEntryXml $Zip 'xl/_rels/workbook.xml.rels'
    if ($null -eq $Rels) { throw 'Relations du classeur introuvables.' }

    $Rel = $Rels.SelectNodes(
        '/*[local-name()="Relationships"]/*[local-name()="Relationship"]'
    ) |
        Where-Object { $_.GetAttribute('Id') -eq $Rid } |
        Select-Object -First 1

    if ($null -eq $Rel) { throw 'Relation de la première feuille introuvable.' }

    $Target = $Rel.GetAttribute('Target') -replace '\\', '/'

    if ($Target.StartsWith('/')) { return $Target.TrimStart('/') }
    if ($Target.StartsWith('xl/')) { return $Target }
    return ('xl/' + $Target.TrimStart('/'))
}

function Get-TextCellsFromXlsx {
    param([string]$Path)

    $FileStream = $null
    $Zip = $null

    try {
        $Share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
        $FileStream = New-Object System.IO.FileStream(
            $Path,
            [System.IO.FileMode]::Open,
            [System.IO.FileAccess]::Read,
            $Share
        )

        $Zip = New-Object System.IO.Compression.ZipArchive(
            $FileStream,
            [System.IO.Compression.ZipArchiveMode]::Read,
            $false
        )

        $SharedStrings = @()
        $SS = Get-ZipEntryXml $Zip 'xl/sharedStrings.xml'

        if ($null -ne $SS) {
            foreach ($SI in $SS.SelectNodes(
                '/*[local-name()="sst"]/*[local-name()="si"]'
            )) {
                $SharedStrings += ,(Get-XmlText $SI)
            }
        }

        $SheetPath = Resolve-WorksheetPath $Zip
        $Sheet = Get-ZipEntryXml $Zip $SheetPath
        if ($null -eq $Sheet) {
            throw ('Première feuille introuvable : ' + $SheetPath)
        }

        $MergeNodes = $Sheet.SelectNodes(
            '/*[local-name()="worksheet"]/*[local-name()="mergeCells"]/*[local-name()="mergeCell"]'
        )
        $Result = New-Object System.Collections.Generic.List[string]

        $CellNodes = $Sheet.SelectNodes(
            '//*[local-name()="sheetData"]/*[local-name()="row"]/*[local-name()="c"]'
        )

        foreach ($Cell in $CellNodes) {
            $Coord = Get-CellCoordinates $Cell.GetAttribute('r')

            if ($null -eq $Coord -or
                $Coord.Col -ne 2 -or
                $Coord.Row -lt 8 -or
                $Coord.Row -gt 250) {
                continue
            }

            if (Test-CellMerged -Row $Coord.Row -Col $Coord.Col -MergeNodes $MergeNodes) {
                continue
            }

            $Type = $Cell.GetAttribute('t')
            $ValueNode = $Cell.SelectSingleNode('./*[local-name()="v"]')
            $InlineNode = $Cell.SelectSingleNode('./*[local-name()="is"]')
            $Texte = $null

            if ($Type -eq 's' -and $null -ne $ValueNode) {
                $Index = 0
                if ([int]::TryParse($ValueNode.InnerText, [ref]$Index) -and
                    $Index -ge 0 -and
                    $Index -lt $SharedStrings.Count) {
                    $Texte = $SharedStrings[$Index]
                }
            }
            elseif ($Type -eq 'inlineStr' -and $null -ne $InlineNode) {
                $Texte = Get-XmlText $InlineNode
            }
            elseif ($Type -eq 'str' -and $null -ne $ValueNode) {
                $Texte = [string]$ValueNode.InnerText
            }
            else {
                continue
            }

            if ($null -ne $Texte) {
                $Texte = ([string]$Texte).Trim()

                if (-not [string]::IsNullOrWhiteSpace($Texte)) {
                    [void]$Result.Add($Texte)
                }
            }
        }

        return $Result
    }
    finally {
        if ($null -ne $Zip) {
            try { $Zip.Dispose() } catch {}
        }

        if ($null -ne $FileStream) {
            try { $FileStream.Dispose() } catch {}
        }
    }
}

$Total = $ExcelFiles.Count
$Compteur = 0

foreach ($ExcelFile in $ExcelFiles) {
    $Compteur++
    $Pourcentage = [math]::Floor(($Compteur / $Total) * 100)

    Write-Progress -Activity 'Analyse des fichiers Excel' `
        -Status ($ExcelFile.Name + ' - fichier ' + $Compteur + '/' + $Total) `
        -PercentComplete $Pourcentage

    Write-Host ''
    Write-Host ('[' + $Compteur + '/' + $Total + '] ' + $ExcelFile.Name) -ForegroundColor Cyan

    try {
        $References = @(Get-TextCellsFromXlsx $ExcelFile.FullName)
        $NonTrouves = New-Object System.Collections.Generic.List[string]

        foreach ($Texte in $References) {
            $Trouve = $IndexExact.Contains($Texte)

            if (-not $Trouve) {
                $Prefixe = $Texte + '-'

                foreach ($Nom in $NomsFichiers) {
                    if ($Nom.StartsWith(
                        $Prefixe,
                        [System.StringComparison]::OrdinalIgnoreCase
                    )) {
                        $Trouve = $true
                        break
                    }
                }
            }

            if (-not $Trouve) {
                [void]$NonTrouves.Add($Texte)
            }
        }

        $Nombre = $NonTrouves.Count
        $NomBase = [System.IO.Path]::GetFileNameWithoutExtension($ExcelFile.Name)
        $CheminTXT = Join-Path $DossierBatch (
            $NomBase + '___________________' + $Nombre + '_fichier(s)_absent(s).txt'
        )

        $Sortie = New-Object System.Collections.Generic.List[string]
        [void]$Sortie.Add('============================================================')
        [void]$Sortie.Add('ANALYSE DU FICHIER EXCEL')
        [void]$Sortie.Add('============================================================')
        [void]$Sortie.Add('')
        [void]$Sortie.Add('Fichier Excel : ' + $ExcelFile.Name)
        [void]$Sortie.Add('Première feuille')
        [void]$Sortie.Add('Zone analysée : colonne B, lignes 8 à 250')
        [void]$Sortie.Add('Nombre de cellules texte analysées : ' + $References.Count)
        [void]$Sortie.Add('Nombre de références non trouvées : ' + $Nombre)
        [void]$Sortie.Add('')

        if ($Nombre -eq 0) {
            [void]$Sortie.Add('AUCUNE RÉFÉRENCE MANQUANTE')
        }
        else {
            [void]$Sortie.Add('RÉFÉRENCES NON TROUVÉES :')
            [void]$Sortie.Add('')

            foreach ($R in $NonTrouves) {
                [void]$Sortie.Add($R)
            }
        }

        [System.IO.File]::WriteAllLines(
            $CheminTXT,
            $Sortie,
            [System.Text.UTF8Encoding]::new($false)
        )

        Write-Host ('  Cellules texte analysées : ' + $References.Count)

        if ($Nombre -eq 0) {
            Write-Host '  -> Aucune référence manquante' -ForegroundColor Green
        }
        else {
            Write-Host ('  -> ' + $Nombre + ' référence(s) non trouvée(s)') -ForegroundColor Yellow
        }

        Write-Host ('  -> TXT : ' + [System.IO.Path]::GetFileName($CheminTXT)) -ForegroundColor Green
    }
    catch {
        Write-Host ('  ERREUR : ' + $_.Exception.Message) -ForegroundColor Red
    }
}

Write-Progress -Activity 'Analyse des fichiers Excel' -Completed

Write-Host ''
Write-Host '============================================================' -ForegroundColor Green
Write-Host '                 ANALYSE TERMINEE'
Write-Host '============================================================' -ForegroundColor Green
Write-Host ''
