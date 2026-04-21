param(
    [string]$ExcelPath = "C:\Users\Sebastian\Downloads\Copia de BDCartas 2.xlsx",
    [switch]$SelfTest
)

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.Windows.Forms.Application]::EnableVisualStyles()

function Normalize-Text {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return "" }
    $normalized = $Value.Normalize([Text.NormalizationForm]::FormD)
    $builder = New-Object System.Text.StringBuilder
    foreach ($char in $normalized.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($char) -ne [Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$builder.Append($char)
        }
    }
    return $builder.ToString().Normalize([Text.NormalizationForm]::FormC).ToLowerInvariant().Trim()
}

function Get-XmlDocumentFromArchiveEntry {
    param([System.IO.Compression.ZipArchive]$Archive, [string]$EntryPath)
    $entry = $Archive.GetEntry($EntryPath)
    if (-not $entry) { throw "No se encontro la entrada '$EntryPath' dentro del Excel." }
    $stream = $entry.Open()
    try {
        $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8)
        try { $content = $reader.ReadToEnd() } finally { $reader.Dispose() }
    }
    finally { $stream.Dispose() }
    $xml = New-Object System.Xml.XmlDocument
    $xml.LoadXml($content)
    return $xml
}

function Get-SharedStrings {
    param([System.IO.Compression.ZipArchive]$Archive)
    $result = New-Object System.Collections.Generic.List[string]
    if (-not $Archive.GetEntry("xl/sharedStrings.xml")) { return $result }
    $xml = Get-XmlDocumentFromArchiveEntry -Archive $Archive -EntryPath "xl/sharedStrings.xml"
    $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
    $ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    foreach ($si in $xml.SelectNodes("//x:si", $ns)) {
        [void]$result.Add((($si.SelectNodes(".//x:t", $ns) | ForEach-Object { $_.'#text' }) -join ""))
    }
    return $result
}

function Resolve-SheetEntryPath {
    param([System.IO.Compression.ZipArchive]$Archive, [string]$PreferredSheetName = "Datos")
    $workbook = Get-XmlDocumentFromArchiveEntry -Archive $Archive -EntryPath "xl/workbook.xml"
    $rels = Get-XmlDocumentFromArchiveEntry -Archive $Archive -EntryPath "xl/_rels/workbook.xml.rels"
    $wbNs = New-Object System.Xml.XmlNamespaceManager($workbook.NameTable)
    $wbNs.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    $relNs = New-Object System.Xml.XmlNamespaceManager($rels.NameTable)
    $relNs.AddNamespace("p", "http://schemas.openxmlformats.org/package/2006/relationships")
    $sheets = @($workbook.SelectNodes("//x:sheets/x:sheet", $wbNs))
    if (-not $sheets.Count) { throw "El Excel no contiene hojas legibles." }
    $sheet = $sheets | Where-Object { $_.GetAttribute("name") -eq $PreferredSheetName } | Select-Object -First 1
    if (-not $sheet) { $sheet = $sheets[0] }
    $rid = $sheet.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    $relationship = $rels.SelectSingleNode("//p:Relationship[@Id='$rid']", $relNs)
    if (-not $relationship) { throw "No se pudo resolver la hoja '$($sheet.GetAttribute("name"))'." }
    $target = $relationship.GetAttribute("Target").Replace("\", "/")
    if ($target.StartsWith("/")) { $target = $target.TrimStart("/") }
    if (-not $target.StartsWith("xl/")) { $target = "xl/$target" }
    return [pscustomobject]@{ SheetName = $sheet.GetAttribute("name"); EntryPath = $target }
}

function Get-CellRawValue {
    param([System.Xml.XmlElement]$Cell, [System.Collections.Generic.List[string]]$SharedStrings, [System.Xml.XmlNamespaceManager]$NamespaceManager)
    if (-not $Cell) { return "" }
    $type = $Cell.GetAttribute("t")
    if ($type -eq "inlineStr") { return (($Cell.SelectNodes(".//x:t", $NamespaceManager) | ForEach-Object { $_.'#text' }) -join "") }
    $valueNode = $Cell.SelectSingleNode("./x:v", $NamespaceManager)
    if (-not $valueNode) { return "" }
    $raw = $valueNode.InnerText
    if ($type -eq "s") { return $SharedStrings[[int]$raw] }
    return $raw
}

function Get-WorksheetRows {
    param([string]$ExcelPath, [string]$PreferredSheetName = "Datos")
    if (-not (Test-Path -LiteralPath $ExcelPath)) { throw "No encuentro el archivo '$ExcelPath'." }
    $archive = [System.IO.Compression.ZipFile]::OpenRead($ExcelPath)
    try {
        $sharedStrings = Get-SharedStrings -Archive $archive
        $sheetInfo = Resolve-SheetEntryPath -Archive $archive -PreferredSheetName $PreferredSheetName
        $sheetXml = Get-XmlDocumentFromArchiveEntry -Archive $archive -EntryPath $sheetInfo.EntryPath
        $ns = New-Object System.Xml.XmlNamespaceManager($sheetXml.NameTable)
        $ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($row in $sheetXml.SelectNodes("//x:sheetData/x:row", $ns)) {
            $map = @{}
            foreach ($cell in $row.SelectNodes("./x:c", $ns)) {
                $column = ([regex]::Match($cell.GetAttribute("r"), "^[A-Z]+")).Value
                $map[$column] = Get-CellRawValue -Cell $cell -SharedStrings $sharedStrings -NamespaceManager $ns
            }
            [void]$rows.Add([pscustomobject]@{ RowNumber = [int]$row.GetAttribute("r"); Cells = $map })
        }
        return [pscustomobject]@{ SheetName = $sheetInfo.SheetName; Rows = $rows }
    }
    finally { $archive.Dispose() }
}

function Import-CardsFromExcel {
    param([string]$ExcelPath)
    $worksheet = Get-WorksheetRows -ExcelPath $ExcelPath
    $headerRow = $worksheet.Rows | Where-Object {
        (Normalize-Text $_.Cells["A"]) -eq "carta" -and (Normalize-Text $_.Cells["B"]) -eq "frecuencia"
    } | Select-Object -First 1
    if (-not $headerRow) { throw "No he encontrado las columnas 'Carta' y 'Frecuencia'." }
    $hasTypeColumn = (Normalize-Text $headerRow.Cells["C"]) -eq "tipo carta"
    $cards = New-Object System.Collections.Generic.List[object]
    foreach ($row in $worksheet.Rows | Where-Object { $_.RowNumber -gt $headerRow.RowNumber }) {
        $name = [string]$row.Cells["A"]
        $rarity = [string]$row.Cells["B"]
        $type = if ($hasTypeColumn) { [string]$row.Cells["C"] } else { "" }
        if ([string]::IsNullOrWhiteSpace($name) -or [string]::IsNullOrWhiteSpace($rarity)) { continue }
        [void]$cards.Add([pscustomobject]@{
            Name = $name.Trim()
            Rarity = $rarity.Trim()
            NormalizedRarity = Normalize-Text $rarity
            Type = $type.Trim()
            NormalizedType = Normalize-Text $type
        })
    }
    if (-not $cards.Count) { throw "El Excel no contiene cartas validas." }
    $rarityStats = $cards | Group-Object Rarity | Sort-Object Count -Descending | ForEach-Object {
        [pscustomobject]@{ Rarity = $_.Name; Count = $_.Count; NormalizedRarity = Normalize-Text $_.Name }
    }
    $typeStats = $cards | Where-Object { -not [string]::IsNullOrWhiteSpace($_.Type) } | Group-Object Type | Sort-Object Count -Descending | ForEach-Object {
        [pscustomobject]@{ Type = $_.Name; Count = $_.Count; NormalizedType = Normalize-Text $_.Name }
    }
    $starterEligibleCards = @($cards | Where-Object {
        $_.NormalizedRarity -in @("mortal", "heroe", "semidios") -and $_.NormalizedType -in @("e", "c", "h")
    })
    $starterCounts = $starterEligibleCards | Group-Object Type | ForEach-Object {
        [pscustomobject]@{ Type = $_.Name; Count = $_.Count; NormalizedType = Normalize-Text $_.Name }
    }
    $structures = ($starterCounts | Where-Object { $_.NormalizedType -eq "e" } | Select-Object -First 1).Count
    $creatures = ($starterCounts | Where-Object { $_.NormalizedType -eq "c" } | Select-Object -First 1).Count
    $spells = ($starterCounts | Where-Object { $_.NormalizedType -eq "h" } | Select-Object -First 1).Count
    return [pscustomobject]@{
        Path = $ExcelPath
        SheetName = $worksheet.SheetName
        Cards = $cards
        RarityStats = $rarityStats
        TypeStats = $typeStats
        CommonRarity = ($rarityStats | Select-Object -First 1).Rarity
        HasTypeColumn = $hasTypeColumn
        StarterEligibleCards = $starterEligibleCards
        StarterCanGenerate = ($structures -ge 6 -and $creatures -ge 15 -and $spells -ge 15)
    }
}

function Get-RandomWeightedItem {
    param([object[]]$Items, [string]$WeightProperty, [string]$ValueProperty)
    if (-not $Items -or -not $Items.Count) { return $null }
    $total = ($Items | Measure-Object -Property $WeightProperty -Sum).Sum
    if ($total -le 0) { return $Items[0].$ValueProperty }
    $roll = Get-Random -Minimum 0.0 -Maximum ([double]$total)
    $cursor = 0.0
    foreach ($item in $Items) {
        $cursor += [double]$item.$WeightProperty
        if ($roll -lt $cursor) { return $item.$ValueProperty }
    }
    return $Items[-1].$ValueProperty
}

function Take-RandomCardFromPool {
    param([System.Collections.IDictionary]$Pools, [string[]]$PreferredRarities, [System.Collections.Generic.HashSet[string]]$UsedCardNames)
    foreach ($rarity in $PreferredRarities) {
        if (-not $Pools.Contains($rarity)) { continue }
        $available = @($Pools[$rarity] | Where-Object { -not $UsedCardNames.Contains($_.Name) })
        if ($available.Count -gt 0) {
            $chosen = Get-Random -InputObject $available
            [void]$UsedCardNames.Add($chosen.Name)
            return $chosen
        }
    }
    $fallback = @()
    foreach ($bucket in $Pools.Values) { $fallback += @($bucket | Where-Object { -not $UsedCardNames.Contains($_.Name) }) }
    if (-not $fallback.Count) { return $null }
    $chosenFallback = Get-Random -InputObject $fallback
    [void]$UsedCardNames.Add($chosenFallback.Name)
    return $chosenFallback
}

function New-BoosterPack {
    param([object]$Database, [int]$CardsPerPack, [double]$LegendChance = 0.10, [double]$DivinityChance = 0.05)
    $pools = @{}
    foreach ($card in $Database.Cards) {
        if (-not $pools.Contains($card.Rarity)) { $pools[$card.Rarity] = New-Object System.Collections.Generic.List[object] }
        [void]$pools[$card.Rarity].Add($card)
    }
    $usedCards = New-Object System.Collections.Generic.HashSet[string]
    $pack = New-Object System.Collections.Generic.List[object]
    $commonCount = [Math]::Min($CardsPerPack, [Math]::Floor($CardsPerPack / 2) + 1)
    $nonCommonSlots = $CardsPerPack - $commonCount
    $divinity = ($Database.RarityStats | Where-Object { $_.NormalizedRarity -eq "divinidad" } | Select-Object -First 1).Rarity
    $legend = ($Database.RarityStats | Where-Object { $_.NormalizedRarity -eq "leyenda" } | Select-Object -First 1).Rarity
    $special = $null
    if ($nonCommonSlots -gt 0) {
        $roll = Get-Random -Minimum 0.0 -Maximum 1.0
        if ($divinity -and $roll -lt $DivinityChance) { $special = $divinity }
        elseif ($legend -and $roll -lt ($DivinityChance + $LegendChance)) { $special = $legend }
    }
    $regularStats = @($Database.RarityStats | Where-Object {
        $_.Rarity -ne $Database.CommonRarity -and $_.NormalizedRarity -ne "leyenda" -and $_.NormalizedRarity -ne "divinidad"
    })
    for ($i = 0; $i -lt $commonCount; $i++) {
        $card = Take-RandomCardFromPool -Pools $pools -PreferredRarities @($Database.CommonRarity) -UsedCardNames $usedCards
        if ($card) { [void]$pack.Add($card) }
    }
    $regularSlots = $nonCommonSlots - $(if ($special) { 1 } else { 0 })
    for ($i = 0; $i -lt $regularSlots; $i++) {
        $picked = Get-RandomWeightedItem -Items $regularStats -WeightProperty "Count" -ValueProperty "Rarity"
        $preferred = @($picked) + ($regularStats | Sort-Object Count -Descending | ForEach-Object { $_.Rarity })
        $card = Take-RandomCardFromPool -Pools $pools -PreferredRarities $preferred -UsedCardNames $usedCards
        if ($card) { [void]$pack.Add($card) }
    }
    if ($special) {
        $card = Take-RandomCardFromPool -Pools $pools -PreferredRarities @($special) -UsedCardNames $usedCards
        if ($card) { [void]$pack.Add($card) }
    }
    while ($pack.Count -lt $CardsPerPack) {
        $fallback = Take-RandomCardFromPool -Pools $pools -PreferredRarities @($Database.CommonRarity) -UsedCardNames $usedCards
        if (-not $fallback) { break }
        [void]$pack.Add($fallback)
    }
    return $pack | Sort-Object Rarity, Name
}

function Take-RandomCardByTypeAndRarity {
    param([object[]]$Cards, [System.Collections.Generic.HashSet[string]]$UsedCardNames, [string]$RequiredType, [string[]]$PreferredRarities)
    foreach ($rarity in $PreferredRarities) {
        $available = @($Cards | Where-Object {
            $_.NormalizedType -eq $RequiredType -and $_.Rarity -eq $rarity -and -not $UsedCardNames.Contains($_.Name)
        })
        if ($available.Count -gt 0) {
            $chosen = Get-Random -InputObject $available
            [void]$UsedCardNames.Add($chosen.Name)
            return $chosen
        }
    }
    $fallback = @($Cards | Where-Object { $_.NormalizedType -eq $RequiredType -and -not $UsedCardNames.Contains($_.Name) })
    if (-not $fallback.Count) { return $null }
    $chosenFallback = Get-Random -InputObject $fallback
    [void]$UsedCardNames.Add($chosenFallback.Name)
    return $chosenFallback
}

function Get-StarterDeckSemidiosBudget {
    $weights = @(
        [pscustomobject]@{ Amount = 0; Weight = 48 }
        [pscustomobject]@{ Amount = 1; Weight = 30 }
        [pscustomobject]@{ Amount = 2; Weight = 15 }
        [pscustomobject]@{ Amount = 3; Weight = 7 }
    )
    return [int](Get-RandomWeightedItem -Items $weights -WeightProperty "Weight" -ValueProperty "Amount")
}

function New-StarterDeck {
    param([object]$Database)
    if (-not $Database.StarterCanGenerate) { throw "La base actual no tiene suficientes cartas para crear decks de inicio." }
    $eligible = @($Database.StarterEligibleCards)
    $used = New-Object System.Collections.Generic.HashSet[string]
    $deck = New-Object System.Collections.Generic.List[object]
    $mortal = ($Database.RarityStats | Where-Object { $_.NormalizedRarity -eq "mortal" } | Select-Object -First 1).Rarity
    $heroe = ($Database.RarityStats | Where-Object { $_.NormalizedRarity -eq "heroe" } | Select-Object -First 1).Rarity
    $semidios = ($Database.RarityStats | Where-Object { $_.NormalizedRarity -eq "semidios" } | Select-Object -First 1).Rarity
    $sections = @(
        [pscustomobject]@{ Type = "e"; Count = 6; Label = "Estructura" }
        [pscustomobject]@{ Type = "c"; Count = 15; Label = "Criatura" }
        [pscustomobject]@{ Type = "h"; Count = 15; Label = "Hechizo" }
    )
    $slotsRemaining = ($sections | Measure-Object -Property Count -Sum).Sum
    $semidiosBudget = Get-StarterDeckSemidiosBudget
    foreach ($section in $sections) {
        for ($i = 0; $i -lt $section.Count; $i++) {
            $useSemidios = $false
            if ($semidios -and $semidiosBudget -gt 0 -and $slotsRemaining -gt 0) {
                if ((Get-Random -Minimum 0.0 -Maximum 1.0) -lt ([double]$semidiosBudget / [double]$slotsRemaining)) {
                    $useSemidios = $true
                    $semidiosBudget--
                }
            }
            $base = Get-RandomWeightedItem -Items @(
                [pscustomobject]@{ Rarity = $mortal; Weight = 65 }
                [pscustomobject]@{ Rarity = $heroe; Weight = 35 }
            ) -WeightProperty "Weight" -ValueProperty "Rarity"
            $preferred = if ($useSemidios) {
                @($semidios, $base) + (@($mortal, $heroe) | Where-Object { $_ -ne $base })
            } else {
                @($base) + (@($mortal, $heroe) | Where-Object { $_ -ne $base }) + @($semidios)
            }
            $card = Take-RandomCardByTypeAndRarity -Cards $eligible -UsedCardNames $used -RequiredType $section.Type -PreferredRarities $preferred
            if (-not $card) { throw "No hay suficientes cartas de tipo '$($section.Label)' para completar el deck." }
            [void]$deck.Add($card)
            $slotsRemaining--
        }
    }
    return $deck | Sort-Object Type, Rarity, Name
}

function Format-DatabaseSummary {
    param([object]$Database)
    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add("Hoja usada: $($Database.SheetName)")
    [void]$lines.Add("Cartas cargadas: $($Database.Cards.Count)")
    [void]$lines.Add("Rareza comun principal: $($Database.CommonRarity)")
    [void]$lines.Add("")
    [void]$lines.Add("Reparto por rareza:")
    foreach ($stat in $Database.RarityStats) { [void]$lines.Add(" - $($stat.Rarity): $($stat.Count)") }
    if ($Database.TypeStats.Count -gt 0) {
        [void]$lines.Add("")
        [void]$lines.Add("Reparto por tipo:")
        foreach ($stat in $Database.TypeStats) { [void]$lines.Add(" - $($stat.Type): $($stat.Count)") }
    }
    if ($Database.HasTypeColumn) {
        [void]$lines.Add("")
        [void]$lines.Add("Deck inicial disponible: $(if ($Database.StarterCanGenerate) { 'Si' } else { 'No' })")
    }
    return ($lines -join [Environment]::NewLine)
}

function Format-PackResults {
    param([object]$Database, [object[]]$Packs, [int]$CardsPerPack)
    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add("Configuracion actual")
    [void]$lines.Add(" - Cartas por sobre: $CardsPerPack")
    [void]$lines.Add(" - Comun principal detectada: $($Database.CommonRarity)")
    [void]$lines.Add(" - Leyenda: objetivo ~1 de cada 10 sobres")
    [void]$lines.Add(" - Divinidad: objetivo ~1 de cada 20 sobres")
    [void]$lines.Add("")
    $index = 1
    foreach ($pack in $Packs) {
        [void]$lines.Add("Sobre $index")
        foreach ($card in $pack) { [void]$lines.Add(" - [$($card.Rarity)] $($card.Name)") }
        [void]$lines.Add("")
        $index++
    }
    return ($lines -join [Environment]::NewLine)
}

function Format-StarterDeckResults {
    param([object]$Database, [object[]]$Decks)
    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add("Configuracion actual")
    [void]$lines.Add(" - Deck inicial: 6 estructuras + 15 criaturas + 15 hechizos")
    [void]$lines.Add(" - Rarezas validas: Mortal, Heroe y Semidios")
    [void]$lines.Add(" - Semidios: ocasional, no garantizado")
    [void]$lines.Add("")
    $index = 1
    foreach ($deck in $Decks) {
        [void]$lines.Add("Deck $index")
        foreach ($section in @(
            [pscustomobject]@{ Type = "e"; Label = "Estructuras" }
            [pscustomobject]@{ Type = "c"; Label = "Criaturas" }
            [pscustomobject]@{ Type = "h"; Label = "Hechizos" }
        )) {
            [void]$lines.Add(" $($section.Label)")
            foreach ($card in ($deck | Where-Object { $_.NormalizedType -eq $section.Type })) {
                [void]$lines.Add(" - [$($card.Rarity)] $($card.Name)")
            }
        }
        [void]$lines.Add("")
        $index++
    }
    return ($lines -join [Environment]::NewLine)
}

$defaultExcel = $ExcelPath

if ($SelfTest) {
    $database = Import-CardsFromExcel -ExcelPath $defaultExcel
    $packs = New-Object System.Collections.Generic.List[object]
    [void]$packs.Add((New-BoosterPack -Database $database -CardsPerPack 8))
    [void]$packs.Add((New-BoosterPack -Database $database -CardsPerPack 8))
    Write-Host (Format-DatabaseSummary -Database $database)
    Write-Host ""
    Write-Host (Format-PackResults -Database $database -Packs $packs -CardsPerPack 8)
    if ($database.StarterCanGenerate) {
        $decks = New-Object System.Collections.Generic.List[object]
        [void]$decks.Add((New-StarterDeck -Database $database))
        Write-Host ""
        Write-Host (Format-StarterDeckResults -Database $database -Decks $decks)
    }
    exit 0
}

$form = New-Object System.Windows.Forms.Form
$form.Text = "Generador de Booster Packs y Decks Iniciales"
$form.StartPosition = "CenterScreen"
$form.Size = New-Object System.Drawing.Size(1120, 860)
$form.MinimumSize = New-Object System.Drawing.Size(1040, 760)
$form.BackColor = [System.Drawing.Color]::FromArgb(245, 246, 250)

$titleLabel = New-Object System.Windows.Forms.Label
$titleLabel.Text = "Generador de sobres y decks de inicio"
$titleLabel.Font = New-Object System.Drawing.Font("Segoe UI", 18, [System.Drawing.FontStyle]::Bold)
$titleLabel.AutoSize = $true
$titleLabel.Location = New-Object System.Drawing.Point(24, 20)
$form.Controls.Add($titleLabel)

$subtitleLabel = New-Object System.Windows.Forms.Label
$subtitleLabel.Text = "Carga tu Excel y genera boosters o decks iniciales desde pestanas separadas."
$subtitleLabel.Font = New-Object System.Drawing.Font("Segoe UI", 10)
$subtitleLabel.AutoSize = $true
$subtitleLabel.Location = New-Object System.Drawing.Point(27, 58)
$form.Controls.Add($subtitleLabel)

$pathLabel = New-Object System.Windows.Forms.Label
$pathLabel.Text = "Archivo Excel"
$pathLabel.AutoSize = $true
$pathLabel.Location = New-Object System.Drawing.Point(28, 105)
$form.Controls.Add($pathLabel)

$pathBox = New-Object System.Windows.Forms.TextBox
$pathBox.Location = New-Object System.Drawing.Point(30, 126)
$pathBox.Size = New-Object System.Drawing.Size(760, 30)
$pathBox.Text = $defaultExcel
$form.Controls.Add($pathBox)

$browseButton = New-Object System.Windows.Forms.Button
$browseButton.Text = "Buscar..."
$browseButton.Location = New-Object System.Drawing.Point(804, 123)
$browseButton.Size = New-Object System.Drawing.Size(110, 32)
$form.Controls.Add($browseButton)

$loadButton = New-Object System.Windows.Forms.Button
$loadButton.Text = "Cargar base"
$loadButton.Location = New-Object System.Drawing.Point(928, 123)
$loadButton.Size = New-Object System.Drawing.Size(110, 32)
$loadButton.BackColor = [System.Drawing.Color]::FromArgb(23, 99, 214)
$loadButton.ForeColor = [System.Drawing.Color]::White
$loadButton.FlatStyle = "Flat"
$form.Controls.Add($loadButton)

$summaryBox = New-Object System.Windows.Forms.GroupBox
$summaryBox.Text = "Resumen de la base cargada"
$summaryBox.Location = New-Object System.Drawing.Point(30, 180)
$summaryBox.Size = New-Object System.Drawing.Size(1008, 155)
$form.Controls.Add($summaryBox)

$summaryText = New-Object System.Windows.Forms.TextBox
$summaryText.Location = New-Object System.Drawing.Point(18, 27)
$summaryText.Size = New-Object System.Drawing.Size(970, 108)
$summaryText.Multiline = $true
$summaryText.ReadOnly = $true
$summaryText.ScrollBars = "Vertical"
$summaryText.BackColor = [System.Drawing.Color]::White
$summaryBox.Controls.Add($summaryText)

$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Location = New-Object System.Drawing.Point(30, 355)
$tabs.Size = New-Object System.Drawing.Size(1008, 405)
$tabs.Font = New-Object System.Drawing.Font("Segoe UI", 10)
$form.Controls.Add($tabs)

$boosterTab = New-Object System.Windows.Forms.TabPage
$boosterTab.Text = "Booster Packs"
$tabs.TabPages.Add($boosterTab)

$starterTab = New-Object System.Windows.Forms.TabPage
$starterTab.Text = "Decks de Inicio"
$tabs.TabPages.Add($starterTab)

$boosterCardsLabel = New-Object System.Windows.Forms.Label
$boosterCardsLabel.Text = "Cartas por sobre"
$boosterCardsLabel.AutoSize = $true
$boosterCardsLabel.Location = New-Object System.Drawing.Point(20, 18)
$boosterTab.Controls.Add($boosterCardsLabel)

$boosterCardsInput = New-Object System.Windows.Forms.NumericUpDown
$boosterCardsInput.Location = New-Object System.Drawing.Point(20, 40)
$boosterCardsInput.Size = New-Object System.Drawing.Size(120, 28)
$boosterCardsInput.Minimum = 3
$boosterCardsInput.Maximum = 30
$boosterCardsInput.Value = 8
$boosterTab.Controls.Add($boosterCardsInput)

$boosterCountLabel = New-Object System.Windows.Forms.Label
$boosterCountLabel.Text = "Sobres a generar"
$boosterCountLabel.AutoSize = $true
$boosterCountLabel.Location = New-Object System.Drawing.Point(170, 18)
$boosterTab.Controls.Add($boosterCountLabel)

$boosterCountInput = New-Object System.Windows.Forms.NumericUpDown
$boosterCountInput.Location = New-Object System.Drawing.Point(170, 40)
$boosterCountInput.Size = New-Object System.Drawing.Size(120, 28)
$boosterCountInput.Minimum = 1
$boosterCountInput.Maximum = 200
$boosterCountInput.Value = 10
$boosterTab.Controls.Add($boosterCountInput)

$boosterGenerateButton = New-Object System.Windows.Forms.Button
$boosterGenerateButton.Text = "Generar sobres"
$boosterGenerateButton.Location = New-Object System.Drawing.Point(320, 36)
$boosterGenerateButton.Size = New-Object System.Drawing.Size(150, 34)
$boosterGenerateButton.BackColor = [System.Drawing.Color]::FromArgb(33, 150, 83)
$boosterGenerateButton.ForeColor = [System.Drawing.Color]::White
$boosterGenerateButton.FlatStyle = "Flat"
$boosterGenerateButton.Enabled = $false
$boosterTab.Controls.Add($boosterGenerateButton)

$boosterRules = New-Object System.Windows.Forms.Label
$boosterRules.Text = "• La rareza mas abundante del Excel se usa como comun principal.`n• Cada sobre tiene mas comunes que no comunes.`n• Divinidad sale aproximadamente en 1 de cada 20 sobres.`n• Leyenda sale aproximadamente en 1 de cada 10 sobres cuando no sale Divinidad."
$boosterRules.AutoSize = $false
$boosterRules.Size = New-Object System.Drawing.Size(940, 68)
$boosterRules.Location = New-Object System.Drawing.Point(20, 84)
$boosterTab.Controls.Add($boosterRules)

$boosterOutput = New-Object System.Windows.Forms.TextBox
$boosterOutput.Location = New-Object System.Drawing.Point(20, 165)
$boosterOutput.Size = New-Object System.Drawing.Size(940, 180)
$boosterOutput.Multiline = $true
$boosterOutput.ScrollBars = "Vertical"
$boosterOutput.ReadOnly = $true
$boosterOutput.Font = New-Object System.Drawing.Font("Consolas", 10)
$boosterOutput.BackColor = [System.Drawing.Color]::White
$boosterTab.Controls.Add($boosterOutput)

$starterDecksLabel = New-Object System.Windows.Forms.Label
$starterDecksLabel.Text = "Decks a generar"
$starterDecksLabel.AutoSize = $true
$starterDecksLabel.Location = New-Object System.Drawing.Point(20, 18)
$starterTab.Controls.Add($starterDecksLabel)

$starterDecksInput = New-Object System.Windows.Forms.NumericUpDown
$starterDecksInput.Location = New-Object System.Drawing.Point(20, 40)
$starterDecksInput.Size = New-Object System.Drawing.Size(120, 28)
$starterDecksInput.Minimum = 1
$starterDecksInput.Maximum = 100
$starterDecksInput.Value = 5
$starterTab.Controls.Add($starterDecksInput)

$starterGenerateButton = New-Object System.Windows.Forms.Button
$starterGenerateButton.Text = "Generar decks"
$starterGenerateButton.Location = New-Object System.Drawing.Point(170, 36)
$starterGenerateButton.Size = New-Object System.Drawing.Size(150, 34)
$starterGenerateButton.BackColor = [System.Drawing.Color]::FromArgb(231, 111, 81)
$starterGenerateButton.ForeColor = [System.Drawing.Color]::White
$starterGenerateButton.FlatStyle = "Flat"
$starterGenerateButton.Enabled = $false
$starterTab.Controls.Add($starterGenerateButton)

$starterRules = New-Object System.Windows.Forms.Label
$starterRules.Text = "• Cada deck lleva 6 estructuras y 30 cartas mas.`n• Las 30 restantes se reparten en 15 criaturas y 15 hechizos.`n• Solo entran Mortal, Heroe y Semidios.`n• Semidios puede salir, pero no esta garantizado."
$starterRules.AutoSize = $false
$starterRules.Size = New-Object System.Drawing.Size(940, 68)
$starterRules.Location = New-Object System.Drawing.Point(20, 84)
$starterTab.Controls.Add($starterRules)

$starterInfoLabel = New-Object System.Windows.Forms.Label
$starterInfoLabel.Text = "Carga una base con la columna 'Tipo Carta' para activar esta pestana."
$starterInfoLabel.AutoSize = $true
$starterInfoLabel.Location = New-Object System.Drawing.Point(20, 150)
$starterTab.Controls.Add($starterInfoLabel)

$starterOutput = New-Object System.Windows.Forms.TextBox
$starterOutput.Location = New-Object System.Drawing.Point(20, 175)
$starterOutput.Size = New-Object System.Drawing.Size(940, 170)
$starterOutput.Multiline = $true
$starterOutput.ScrollBars = "Vertical"
$starterOutput.ReadOnly = $true
$starterOutput.Font = New-Object System.Drawing.Font("Consolas", 10)
$starterOutput.BackColor = [System.Drawing.Color]::White
$starterTab.Controls.Add($starterOutput)

$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Text = "Cargando interfaz..."
$statusLabel.AutoSize = $true
$statusLabel.Location = New-Object System.Drawing.Point(28, 780)
$statusLabel.ForeColor = [System.Drawing.Color]::FromArgb(70, 70, 70)
$form.Controls.Add($statusLabel)

$openDialog = New-Object System.Windows.Forms.OpenFileDialog
$openDialog.Filter = "Excel (*.xlsx)|*.xlsx"
$openDialog.Title = "Selecciona tu base de cartas"
$script:CurrentDatabase = $null

$browseButton.Add_Click({
    if (Test-Path -LiteralPath $pathBox.Text) { $openDialog.FileName = $pathBox.Text }
    if ($openDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $pathBox.Text = $openDialog.FileName }
})

$loadAction = {
    try {
        $statusLabel.Text = "Cargando base de cartas..."
        $form.UseWaitCursor = $true
        $database = Import-CardsFromExcel -ExcelPath $pathBox.Text
        $script:CurrentDatabase = $database
        $summaryText.Text = Format-DatabaseSummary -Database $database
        $boosterOutput.Text = ""
        $starterOutput.Text = ""
        $boosterGenerateButton.Enabled = $true
        $starterGenerateButton.Enabled = $database.StarterCanGenerate
        if ($database.StarterCanGenerate) {
            $starterInfoLabel.Text = "Base valida para decks iniciales. Se usaran solo Mortal, Heroe y Semidios."
        } elseif ($database.HasTypeColumn) {
            $starterInfoLabel.Text = "La base tiene tipos, pero no alcanza los minimos para 6E + 15C + 15H."
        } else {
            $starterInfoLabel.Text = "Esta base no incluye la columna 'Tipo Carta', asi que la pestana de decks queda desactivada."
        }
        $statusLabel.Text = "Base cargada correctamente."
    }
    catch {
        $script:CurrentDatabase = $null
        $summaryText.Text = ""
        $boosterOutput.Text = ""
        $starterOutput.Text = ""
        $boosterGenerateButton.Enabled = $false
        $starterGenerateButton.Enabled = $false
        $starterInfoLabel.Text = "Carga una base con la columna 'Tipo Carta' para activar esta pestana."
        $statusLabel.Text = "No se pudo cargar la base."
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Error al cargar el Excel", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
    }
    finally { $form.UseWaitCursor = $false }
}

$loadButton.Add_Click($loadAction)

$boosterGenerateButton.Add_Click({
    if (-not $script:CurrentDatabase) {
        [System.Windows.Forms.MessageBox]::Show("Primero necesitas cargar una base de cartas.", "Base no cargada", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
        return
    }
    try {
        $statusLabel.Text = "Generando sobres..."
        $form.UseWaitCursor = $true
        $packs = New-Object System.Collections.Generic.List[object]
        for ($i = 0; $i -lt [int]$boosterCountInput.Value; $i++) {
            [void]$packs.Add((New-BoosterPack -Database $script:CurrentDatabase -CardsPerPack ([int]$boosterCardsInput.Value)))
        }
        $boosterOutput.Text = Format-PackResults -Database $script:CurrentDatabase -Packs $packs -CardsPerPack ([int]$boosterCardsInput.Value)
        $statusLabel.Text = "Se generaron $([int]$boosterCountInput.Value) sobres."
    }
    catch {
        $statusLabel.Text = "No se pudieron generar los sobres."
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Error al generar sobres", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
    }
    finally { $form.UseWaitCursor = $false }
})

$starterGenerateButton.Add_Click({
    if (-not $script:CurrentDatabase) {
        [System.Windows.Forms.MessageBox]::Show("Primero necesitas cargar una base de cartas.", "Base no cargada", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
        return
    }
    if (-not $script:CurrentDatabase.StarterCanGenerate) {
        [System.Windows.Forms.MessageBox]::Show("La base actual no cumple los requisitos para generar decks iniciales.", "Decks no disponibles", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
        return
    }
    try {
        $statusLabel.Text = "Generando decks de inicio..."
        $form.UseWaitCursor = $true
        $decks = New-Object System.Collections.Generic.List[object]
        for ($i = 0; $i -lt [int]$starterDecksInput.Value; $i++) {
            [void]$decks.Add((New-StarterDeck -Database $script:CurrentDatabase))
        }
        $starterOutput.Text = Format-StarterDeckResults -Database $script:CurrentDatabase -Decks $decks
        $statusLabel.Text = "Se generaron $([int]$starterDecksInput.Value) decks de inicio."
    }
    catch {
        $statusLabel.Text = "No se pudieron generar los decks."
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Error al generar decks", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
    }
    finally { $form.UseWaitCursor = $false }
})

if (Test-Path -LiteralPath $defaultExcel) { & $loadAction } else { $statusLabel.Text = "Selecciona un Excel y pulsa 'Cargar base'." }
[void]$form.ShowDialog()
