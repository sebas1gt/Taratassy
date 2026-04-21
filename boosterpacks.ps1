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

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return ""
    }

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
    param(
        [System.IO.Compression.ZipArchive]$Archive,
        [string]$EntryPath
    )

    $entry = $Archive.GetEntry($EntryPath)
    if (-not $entry) {
        throw "No se encontró la entrada '$EntryPath' dentro del Excel."
    }

    $stream = $entry.Open()
    try {
        $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8)
        try {
            $content = $reader.ReadToEnd()
        }
        finally {
            $reader.Dispose()
        }
    }
    finally {
        $stream.Dispose()
    }

    $xml = New-Object System.Xml.XmlDocument
    $xml.LoadXml($content)
    return $xml
}

function Get-SharedStrings {
    param([System.IO.Compression.ZipArchive]$Archive)

    $sharedStrings = New-Object System.Collections.Generic.List[string]
    $entry = $Archive.GetEntry("xl/sharedStrings.xml")
    if (-not $entry) {
        return $sharedStrings
    }

    $xml = Get-XmlDocumentFromArchiveEntry -Archive $Archive -EntryPath "xl/sharedStrings.xml"
    $ns = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
    $ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

    foreach ($node in $xml.SelectNodes("//x:si", $ns)) {
        $parts = $node.SelectNodes(".//x:t", $ns)
        $text = ($parts | ForEach-Object { $_.'#text' }) -join ""
        [void]$sharedStrings.Add($text)
    }

    return $sharedStrings
}

function Resolve-SheetEntryPath {
    param(
        [System.IO.Compression.ZipArchive]$Archive,
        [string]$PreferredSheetName = "Datos"
    )

    $workbook = Get-XmlDocumentFromArchiveEntry -Archive $Archive -EntryPath "xl/workbook.xml"
    $rels = Get-XmlDocumentFromArchiveEntry -Archive $Archive -EntryPath "xl/_rels/workbook.xml.rels"

    $wbNs = New-Object System.Xml.XmlNamespaceManager($workbook.NameTable)
    $wbNs.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    $wbNs.AddNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")

    $relNs = New-Object System.Xml.XmlNamespaceManager($rels.NameTable)
    $relNs.AddNamespace("p", "http://schemas.openxmlformats.org/package/2006/relationships")

    $sheets = @($workbook.SelectNodes("//x:sheets/x:sheet", $wbNs))
    if (-not $sheets.Count) {
        throw "No se encontró ninguna hoja dentro del Excel."
    }

    $sheetNode = $sheets | Where-Object { $_.GetAttribute("name") -eq $PreferredSheetName } | Select-Object -First 1
    if (-not $sheetNode) {
        $sheetNode = $sheets[0]
    }

    $relationshipId = $sheetNode.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    $relationship = $rels.SelectSingleNode("//p:Relationship[@Id='$relationshipId']", $relNs)
    if (-not $relationship) {
        throw "No se pudo resolver la hoja '$($sheetNode.GetAttribute("name"))'."
    }

    $target = $relationship.GetAttribute("Target").Replace("\", "/")
    if ($target.StartsWith("/")) {
        $target = $target.TrimStart("/")
    }
    if (-not $target.StartsWith("xl/")) {
        $target = "xl/$target"
    }

    return [pscustomobject]@{
        SheetName = $sheetNode.GetAttribute("name")
        EntryPath = $target
    }
}

function Get-CellRawValue {
    param(
        [System.Xml.XmlElement]$Cell,
        [System.Collections.Generic.List[string]]$SharedStrings,
        [System.Xml.XmlNamespaceManager]$NamespaceManager
    )

    if (-not $Cell) {
        return ""
    }

    $type = $Cell.GetAttribute("t")
    $valueNode = $Cell.SelectSingleNode("./x:v", $NamespaceManager)

    if ($type -eq "inlineStr") {
        return (($Cell.SelectNodes(".//x:t", $NamespaceManager) | ForEach-Object { $_.'#text' }) -join "")
    }

    if (-not $valueNode) {
        return ""
    }

    $raw = $valueNode.InnerText
    if ($type -eq "s") {
        return $SharedStrings[[int]$raw]
    }

    return $raw
}

function Get-WorksheetRows {
    param(
        [string]$ExcelPath,
        [string]$PreferredSheetName = "Datos"
    )

    if (-not (Test-Path -LiteralPath $ExcelPath)) {
        throw "No encuentro el archivo '$ExcelPath'."
    }

    $archive = [System.IO.Compression.ZipFile]::OpenRead($ExcelPath)
    try {
        $sharedStrings = Get-SharedStrings -Archive $archive
        $sheetInfo = Resolve-SheetEntryPath -Archive $archive -PreferredSheetName $PreferredSheetName
        $sheetXml = Get-XmlDocumentFromArchiveEntry -Archive $archive -EntryPath $sheetInfo.EntryPath

        $ns = New-Object System.Xml.XmlNamespaceManager($sheetXml.NameTable)
        $ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

        $rows = New-Object System.Collections.Generic.List[object]
        foreach ($row in $sheetXml.SelectNodes("//x:sheetData/x:row", $ns)) {
            $cellMap = @{}
            foreach ($cell in $row.SelectNodes("./x:c", $ns)) {
                $column = ([regex]::Match($cell.GetAttribute("r"), "^[A-Z]+")).Value
                $cellMap[$column] = Get-CellRawValue -Cell $cell -SharedStrings $sharedStrings -NamespaceManager $ns
            }

            [void]$rows.Add([pscustomobject]@{
                RowNumber = [int]$row.GetAttribute("r")
                Cells = $cellMap
            })
        }

        return [pscustomobject]@{
            SheetName = $sheetInfo.SheetName
            Rows = $rows
        }
    }
    finally {
        $archive.Dispose()
    }
}

function Import-CardsFromExcel {
    param([string]$ExcelPath)

    $worksheet = Get-WorksheetRows -ExcelPath $ExcelPath
    $headerRow = $worksheet.Rows | Where-Object {
        (Normalize-Text $_.Cells["A"]) -eq "carta" -and (Normalize-Text $_.Cells["B"]) -eq "frecuencia"
    } | Select-Object -First 1

    if (-not $headerRow) {
        throw "No he encontrado las columnas 'Carta' y 'Frecuencia' en la hoja '$($worksheet.SheetName)'."
    }

    $hasTypeColumn = (Normalize-Text $headerRow.Cells["C"]) -eq "tipo carta"

    $cards = New-Object System.Collections.Generic.List[object]

    foreach ($row in $worksheet.Rows | Where-Object { $_.RowNumber -gt $headerRow.RowNumber }) {
        $name = [string]$row.Cells["A"]
        $rarity = [string]$row.Cells["B"]
        $type = if ($hasTypeColumn) { [string]$row.Cells["C"] } else { "" }

        if ([string]::IsNullOrWhiteSpace($name) -or [string]::IsNullOrWhiteSpace($rarity)) {
            continue
        }

        [void]$cards.Add([pscustomobject]@{
            Name = $name.Trim()
            Rarity = $rarity.Trim()
            NormalizedRarity = Normalize-Text $rarity
            Type = $type.Trim()
            NormalizedType = Normalize-Text $type
        })
    }

    if (-not $cards.Count) {
        throw "El Excel no contiene cartas válidas después de la cabecera."
    }

    $rarityStats = $cards |
        Group-Object Rarity |
        Sort-Object Count -Descending |
        ForEach-Object {
            [pscustomobject]@{
                Rarity = $_.Name
                Count = $_.Count
                NormalizedRarity = Normalize-Text $_.Name
            }
        }

    $commonRarity = $rarityStats | Select-Object -First 1
    $typeStats = $cards |
        Where-Object { -not [string]::IsNullOrWhiteSpace($_.Type) } |
        Group-Object Type |
        Sort-Object Count -Descending |
        ForEach-Object {
            [pscustomobject]@{
                Type = $_.Name
                Count = $_.Count
                NormalizedType = Normalize-Text $_.Name
            }
        }

    $starterEligibleCards = @(
        $cards | Where-Object {
            $_.NormalizedRarity -in @("mortal", "heroe", "semidios") -and
            $_.NormalizedType -in @("e", "c", "h")
        }
    )

    $starterTypeCounts = $starterEligibleCards |
        Group-Object Type |
        ForEach-Object {
            [pscustomobject]@{
                Type = $_.Name
                Count = $_.Count
                NormalizedType = Normalize-Text $_.Name
            }
        }

    $starterCanGenerate = (
        ($starterTypeCounts | Where-Object { $_.NormalizedType -eq "e" } | Select-Object -First 1).Count -ge 6 -and
        ($starterTypeCounts | Where-Object { $_.NormalizedType -eq "c" } | Select-Object -First 1).Count -ge 15 -and
        ($starterTypeCounts | Where-Object { $_.NormalizedType -eq "h" } | Select-Object -First 1).Count -ge 15
    )

    return [pscustomobject]@{
        Path = $ExcelPath
        SheetName = $worksheet.SheetName
        Cards = $cards
        RarityStats = $rarityStats
        TypeStats = $typeStats
        CommonRarity = $commonRarity.Rarity
        HasTypeColumn = $hasTypeColumn
        StarterEligibleCards = $starterEligibleCards
        StarterTypeCounts = $starterTypeCounts
        StarterCanGenerate = $starterCanGenerate
    }
}

function Get-RandomWeightedItem {
    param(
        [object[]]$Items,
        [string]$WeightProperty = "Count",
        [string]$ValueProperty = "Rarity"
    )

    if (-not $Items -or -not $Items.Count) {
        return $null
    }

    $totalWeight = ($Items | Measure-Object -Property $WeightProperty -Sum).Sum
    if ($totalWeight -le 0) {
        return $Items[0].$ValueProperty
    }

    $roll = Get-Random -Minimum 0.0 -Maximum ([double]$totalWeight)
    $cursor = 0.0

    foreach ($item in $Items) {
        $cursor += [double]$item.$WeightProperty
        if ($roll -lt $cursor) {
            return $item.$ValueProperty
        }
    }

    return $Items[-1].$ValueProperty
}

function Get-RandomWeightedRarity {
    param([object[]]$Stats)
    return Get-RandomWeightedItem -Items $Stats -WeightProperty "Count" -ValueProperty "Rarity"
}

function Take-RandomCardFromPool {
    param(
        [System.Collections.IDictionary]$Pools,
        [string[]]$PreferredRarities,
        [System.Collections.Generic.HashSet[string]]$UsedCardNames
    )

    foreach ($rarity in $PreferredRarities) {
        if (-not $Pools.Contains($rarity)) {
            continue
        }

        $available = @($Pools[$rarity] | Where-Object { -not $UsedCardNames.Contains($_.Name) })
        if ($available.Count -eq 0) {
            continue
        }

        $chosen = Get-Random -InputObject $available
        [void]$UsedCardNames.Add($chosen.Name)
        return $chosen
    }

    $fallback = @()
    foreach ($bucket in $Pools.Values) {
        $fallback += @($bucket | Where-Object { -not $UsedCardNames.Contains($_.Name) })
    }

    if (-not $fallback.Count) {
        return $null
    }

    $chosenFallback = Get-Random -InputObject $fallback
    [void]$UsedCardNames.Add($chosenFallback.Name)
    return $chosenFallback
}

function New-BoosterPack {
    param(
        [object]$Database,
        [int]$CardsPerPack,
        [double]$LegendChance = 0.10,
        [double]$DivinityChance = 0.05
    )

    if ($CardsPerPack -lt 1) {
        throw "Cada sobre debe tener al menos una carta."
    }

    $cards = $Database.Cards
    $rarityStats = $Database.RarityStats
    $commonRarity = $Database.CommonRarity
    $normalizedLegend = "leyenda"
    $normalizedDivinity = "divinidad"

    $pools = @{}
    foreach ($card in $cards) {
        if (-not $pools.Contains($card.Rarity)) {
            $pools[$card.Rarity] = New-Object System.Collections.Generic.List[object]
        }
        [void]$pools[$card.Rarity].Add($card)
    }

    $usedCards = New-Object System.Collections.Generic.HashSet[string]
    $packCards = New-Object System.Collections.Generic.List[object]

    $commonCount = [Math]::Min($CardsPerPack, [Math]::Floor($CardsPerPack / 2) + 1)
    $nonCommonSlots = $CardsPerPack - $commonCount

    $specialRarity = $null
    if ($nonCommonSlots -gt 0) {
        $divinityAvailable = $rarityStats | Where-Object { $_.NormalizedRarity -eq $normalizedDivinity }
        $legendAvailable = $rarityStats | Where-Object { $_.NormalizedRarity -eq $normalizedLegend }

        $roll = Get-Random -Minimum 0.0 -Maximum 1.0
        if ($divinityAvailable -and $roll -lt $DivinityChance) {
            $specialRarity = $divinityAvailable.Rarity
        }
        elseif ($legendAvailable -and $roll -lt ($DivinityChance + $LegendChance)) {
            $specialRarity = $legendAvailable.Rarity
        }
    }

    $regularNonCommonStats = @(
        $rarityStats | Where-Object {
            $_.Rarity -ne $commonRarity -and
            $_.NormalizedRarity -ne $normalizedLegend -and
            $_.NormalizedRarity -ne $normalizedDivinity
        }
    )

    $regularNonCommonSlots = $nonCommonSlots
    if ($specialRarity) {
        $regularNonCommonSlots--
    }

    for ($index = 0; $index -lt $commonCount; $index++) {
        $card = Take-RandomCardFromPool -Pools $pools -PreferredRarities @($commonRarity) -UsedCardNames $usedCards
        if ($card) {
            [void]$packCards.Add($card)
        }
    }

    for ($index = 0; $index -lt $regularNonCommonSlots; $index++) {
        $pickedRarity = Get-RandomWeightedRarity -Stats $regularNonCommonStats
        $preferred = @($pickedRarity) + ($regularNonCommonStats | Sort-Object Count -Descending | ForEach-Object { $_.Rarity })
        $card = Take-RandomCardFromPool -Pools $pools -PreferredRarities $preferred -UsedCardNames $usedCards
        if ($card) {
            [void]$packCards.Add($card)
        }
    }

    if ($specialRarity) {
        $fallbackSpecials = @($specialRarity) + ($rarityStats | Where-Object { $_.Rarity -ne $commonRarity } | Sort-Object Count | ForEach-Object { $_.Rarity })
        $specialCard = Take-RandomCardFromPool -Pools $pools -PreferredRarities $fallbackSpecials -UsedCardNames $usedCards
        if ($specialCard) {
            [void]$packCards.Add($specialCard)
        }
    }

    while ($packCards.Count -lt $CardsPerPack) {
        $fallbackCard = Take-RandomCardFromPool -Pools $pools -PreferredRarities @($commonRarity) -UsedCardNames $usedCards
        if (-not $fallbackCard) {
            break
        }
        [void]$packCards.Add($fallbackCard)
    }

    return $packCards | Sort-Object Rarity, Name
}

function Take-RandomCardByTypeAndRarity {
    param(
        [object[]]$Cards,
        [System.Collections.Generic.HashSet[string]]$UsedCardNames,
        [string]$RequiredType,
        [string[]]$PreferredRarities
    )

    foreach ($rarity in $PreferredRarities) {
        $available = @(
            $Cards | Where-Object {
                $_.NormalizedType -eq $RequiredType -and
                $_.Rarity -eq $rarity -and
                -not $UsedCardNames.Contains($_.Name)
            }
        )

        if ($available.Count -gt 0) {
            $chosen = Get-Random -InputObject $available
            [void]$UsedCardNames.Add($chosen.Name)
            return $chosen
        }
    }

    $fallback = @(
        $Cards | Where-Object {
            $_.NormalizedType -eq $RequiredType -and
            -not $UsedCardNames.Contains($_.Name)
        }
    )

    if (-not $fallback.Count) {
        return $null
    }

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

    if (-not $Database.StarterCanGenerate) {
        throw "La base actual no tiene suficientes cartas de tipo E, C y H entre Mortal, Heroe y Semidios para construir decks de inicio."
    }

    $eligibleCards = @($Database.StarterEligibleCards)
    $usedCards = New-Object System.Collections.Generic.HashSet[string]
    $deckCards = New-Object System.Collections.Generic.List[object]
    $semidiosRarity = ($Database.RarityStats | Where-Object { $_.NormalizedRarity -eq "semidios" } | Select-Object -First 1).Rarity
    $mortalRarity = ($Database.RarityStats | Where-Object { $_.NormalizedRarity -eq "mortal" } | Select-Object -First 1).Rarity
    $heroeRarity = ($Database.RarityStats | Where-Object { $_.NormalizedRarity -eq "heroe" } | Select-Object -First 1).Rarity

    if (-not $mortalRarity -or -not $heroeRarity) {
        throw "Necesito encontrar las rarezas Mortal y Heroe para crear decks de inicio."
    }

    $sections = @(
        [pscustomobject]@{ Type = "e"; Count = 6; Label = "Estructura" }
        [pscustomobject]@{ Type = "c"; Count = 15; Label = "Criatura" }
        [pscustomobject]@{ Type = "h"; Count = 15; Label = "Hechizo" }
    )

    $totalSlotsRemaining = ($sections | Measure-Object -Property Count -Sum).Sum
    $semidiosBudget = Get-StarterDeckSemidiosBudget

    foreach ($section in $sections) {
        for ($index = 0; $index -lt $section.Count; $index++) {
            $useSemidios = $false
            if ($semidiosRarity -and $semidiosBudget -gt 0 -and $totalSlotsRemaining -gt 0) {
                $roll = Get-Random -Minimum 0.0 -Maximum 1.0
                if ($roll -lt ([double]$semidiosBudget / [double]$totalSlotsRemaining)) {
                    $useSemidios = $true
                    $semidiosBudget--
                }
            }

            $baseWeights = @(
                [pscustomobject]@{ Rarity = $mortalRarity; Weight = 65 }
                [pscustomobject]@{ Rarity = $heroeRarity; Weight = 35 }
            )
            $baseRarity = Get-RandomWeightedItem -Items $baseWeights -WeightProperty "Weight" -ValueProperty "Rarity"

            $preferredRarities = if ($useSemidios) {
                @($semidiosRarity, $baseRarity) + (@($mortalRarity, $heroeRarity) | Where-Object { $_ -ne $baseRarity })
            }
            else {
                @($baseRarity) + (@($mortalRarity, $heroeRarity) | Where-Object { $_ -ne $baseRarity }) + @($semidiosRarity)
            }

            $card = Take-RandomCardByTypeAndRarity -Cards $eligibleCards -UsedCardNames $usedCards -RequiredType $section.Type -PreferredRarities $preferredRarities
            if (-not $card) {
                throw "No hay suficientes cartas de tipo '$($section.Label)' para completar el deck de inicio sin repetir."
            }

            [void]$deckCards.Add($card)
            $totalSlotsRemaining--
        }
    }

    return $deckCards | Sort-Object Type, Rarity, Name
}

function Format-DatabaseSummary {
    param([object]$Database)

    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add("Hoja usada: $($Database.SheetName)")
    [void]$lines.Add("Cartas cargadas: $($Database.Cards.Count)")
    [void]$lines.Add("Rareza base más común: $($Database.CommonRarity)")
    [void]$lines.Add("")
    [void]$lines.Add("Reparto de cartas por rareza:")

    foreach ($stat in $Database.RarityStats) {
        [void]$lines.Add(" - $($stat.Rarity): $($stat.Count)")
    }

    if ($Database.TypeStats.Count -gt 0) {
        [void]$lines.Add("")
        [void]$lines.Add("Reparto por tipo:")
        foreach ($stat in $Database.TypeStats) {
            [void]$lines.Add(" - $($stat.Type): $($stat.Count)")
        }
    }

    if ($Database.HasTypeColumn) {
        [void]$lines.Add("")
        [void]$lines.Add("Deck de inicio disponible: " + ($(if ($Database.StarterCanGenerate) { "Sí" } else { "No" })))
    }

    return ($lines -join [Environment]::NewLine)
}

function Format-PackResults {
    param(
        [object]$Database,
        [object[]]$Packs,
        [int]$CardsPerPack
    )

    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add("Configuración actual")
    [void]$lines.Add(" - Cartas por sobre: $CardsPerPack")
    [void]$lines.Add(" - Común principal detectada: $($Database.CommonRarity)")
    [void]$lines.Add(" - Leyenda: objetivo ~1 de cada 10 sobres")
    [void]$lines.Add(" - Divinidad: objetivo ~1 de cada 20 sobres")
    [void]$lines.Add("")

    $packIndex = 1
    foreach ($pack in $Packs) {
        [void]$lines.Add("Sobre $packIndex")
        foreach ($card in $pack) {
            [void]$lines.Add(" - [$($card.Rarity)] $($card.Name)")
        }
        [void]$lines.Add("")
        $packIndex++
    }

    return ($lines -join [Environment]::NewLine)
}

function Format-StarterDeckResults {
    param(
        [object]$Database,
        [object[]]$Decks
    )

    $lines = New-Object System.Collections.Generic.List[string]
    [void]$lines.Add("Configuración actual")
    [void]$lines.Add(" - Deck de inicio: 6 estructuras + 15 criaturas + 15 hechizos")
    [void]$lines.Add(" - Rarezas permitidas: Mortal, Heroe y Semidios")
    [void]$lines.Add(" - Semidios: ocasional, no garantizado")
    [void]$lines.Add("")

    $deckIndex = 1
    foreach ($deck in $Decks) {
        [void]$lines.Add("Deck $deckIndex")

        foreach ($section in @(
            [pscustomobject]@{ Type = "E"; Label = "Estructuras" }
            [pscustomobject]@{ Type = "C"; Label = "Criaturas" }
            [pscustomobject]@{ Type = "H"; Label = "Hechizos" }
        )) {
            [void]$lines.Add(" $($section.Label)")
            foreach ($card in ($deck | Where-Object { $_.NormalizedType -eq ($section.Type.ToLowerInvariant()) })) {
                [void]$lines.Add(" - [$($card.Rarity)] $($card.Name)")
            }
        }

        [void]$lines.Add("")
        $deckIndex++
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
    exit 0
}

$form = New-Object System.Windows.Forms.Form
$form.Text = "Generador de Booster Packs"
$form.StartPosition = "CenterScreen"
$form.Size = New-Object System.Drawing.Size(1080, 760)
$form.MinimumSize = New-Object System.Drawing.Size(980, 680)
$form.BackColor = [System.Drawing.Color]::FromArgb(245, 246, 250)

$titleLabel = New-Object System.Windows.Forms.Label
$titleLabel.Text = "Generador de sobres para BOOSTERPACKS"
$titleLabel.Font = New-Object System.Drawing.Font("Segoe UI", 18, [System.Drawing.FontStyle]::Bold)
$titleLabel.AutoSize = $true
$titleLabel.Location = New-Object System.Drawing.Point(24, 20)
$form.Controls.Add($titleLabel)

$subtitleLabel = New-Object System.Windows.Forms.Label
$subtitleLabel.Text = "Carga tu Excel, elige cuántas cartas lleva cada sobre y genera los packs aleatorios respetando la rareza."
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

$cardsLabel = New-Object System.Windows.Forms.Label
$cardsLabel.Text = "Cartas por sobre"
$cardsLabel.AutoSize = $true
$cardsLabel.Location = New-Object System.Drawing.Point(30, 182)
$form.Controls.Add($cardsLabel)

$cardsInput = New-Object System.Windows.Forms.NumericUpDown
$cardsInput.Location = New-Object System.Drawing.Point(30, 203)
$cardsInput.Size = New-Object System.Drawing.Size(120, 28)
$cardsInput.Minimum = 3
$cardsInput.Maximum = 30
$cardsInput.Value = 8
$form.Controls.Add($cardsInput)

$packsLabel = New-Object System.Windows.Forms.Label
$packsLabel.Text = "Sobres a generar"
$packsLabel.AutoSize = $true
$packsLabel.Location = New-Object System.Drawing.Point(180, 182)
$form.Controls.Add($packsLabel)

$packsInput = New-Object System.Windows.Forms.NumericUpDown
$packsInput.Location = New-Object System.Drawing.Point(180, 203)
$packsInput.Size = New-Object System.Drawing.Size(120, 28)
$packsInput.Minimum = 1
$packsInput.Maximum = 200
$packsInput.Value = 10
$form.Controls.Add($packsInput)

$generateButton = New-Object System.Windows.Forms.Button
$generateButton.Text = "Generar sobres"
$generateButton.Location = New-Object System.Drawing.Point(330, 199)
$generateButton.Size = New-Object System.Drawing.Size(160, 36)
$generateButton.BackColor = [System.Drawing.Color]::FromArgb(33, 150, 83)
$generateButton.ForeColor = [System.Drawing.Color]::White
$generateButton.FlatStyle = "Flat"
$generateButton.Enabled = $false
$form.Controls.Add($generateButton)

$rulesBox = New-Object System.Windows.Forms.GroupBox
$rulesBox.Text = "Reglas de generación"
$rulesBox.Location = New-Object System.Drawing.Point(30, 255)
$rulesBox.Size = New-Object System.Drawing.Size(470, 145)
$form.Controls.Add($rulesBox)

$rulesText = New-Object System.Windows.Forms.Label
$rulesText.Text = "• La rareza más abundante del Excel se toma como común principal.`n• Cada sobre tendrá siempre más comunes que no comunes.`n• Divinidad sale aproximadamente en 1 de cada 20 sobres.`n• Leyenda sale aproximadamente en 1 de cada 10 sobres cuando no salga Divinidad."
$rulesText.AutoSize = $false
$rulesText.Size = New-Object System.Drawing.Size(430, 100)
$rulesText.Location = New-Object System.Drawing.Point(18, 28)
$rulesBox.Controls.Add($rulesText)

$summaryBox = New-Object System.Windows.Forms.GroupBox
$summaryBox.Text = "Resumen de la base cargada"
$summaryBox.Location = New-Object System.Drawing.Point(520, 255)
$summaryBox.Size = New-Object System.Drawing.Size(518, 145)
$form.Controls.Add($summaryBox)

$summaryText = New-Object System.Windows.Forms.TextBox
$summaryText.Location = New-Object System.Drawing.Point(18, 27)
$summaryText.Size = New-Object System.Drawing.Size(480, 100)
$summaryText.Multiline = $true
$summaryText.ReadOnly = $true
$summaryText.ScrollBars = "Vertical"
$summaryText.BackColor = [System.Drawing.Color]::White
$summaryBox.Controls.Add($summaryText)

$outputLabel = New-Object System.Windows.Forms.Label
$outputLabel.Text = "Sobres generados"
$outputLabel.AutoSize = $true
$outputLabel.Location = New-Object System.Drawing.Point(28, 420)
$form.Controls.Add($outputLabel)

$outputBox = New-Object System.Windows.Forms.TextBox
$outputBox.Location = New-Object System.Drawing.Point(30, 442)
$outputBox.Size = New-Object System.Drawing.Size(1008, 250)
$outputBox.Multiline = $true
$outputBox.ScrollBars = "Vertical"
$outputBox.ReadOnly = $true
$outputBox.Font = New-Object System.Drawing.Font("Consolas", 10)
$outputBox.BackColor = [System.Drawing.Color]::White
$form.Controls.Add($outputBox)

$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Text = "Cargando interfaz..."
$statusLabel.AutoSize = $true
$statusLabel.Location = New-Object System.Drawing.Point(28, 700)
$statusLabel.ForeColor = [System.Drawing.Color]::FromArgb(70, 70, 70)
$form.Controls.Add($statusLabel)

$openDialog = New-Object System.Windows.Forms.OpenFileDialog
$openDialog.Filter = "Excel (*.xlsx)|*.xlsx"
$openDialog.Title = "Selecciona tu base de cartas"

$script:CurrentDatabase = $null

$browseButton.Add_Click({
    if (Test-Path -LiteralPath $pathBox.Text) {
        $openDialog.FileName = $pathBox.Text
    }

    if ($openDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $pathBox.Text = $openDialog.FileName
    }
})

$loadAction = {
    try {
        $statusLabel.Text = "Cargando base de cartas..."
        $form.UseWaitCursor = $true
        $database = Import-CardsFromExcel -ExcelPath $pathBox.Text
        $script:CurrentDatabase = $database
        $summaryText.Text = Format-DatabaseSummary -Database $database
        $outputBox.Text = ""
        $statusLabel.Text = "Base cargada correctamente."
        $generateButton.Enabled = $true
    }
    catch {
        $script:CurrentDatabase = $null
        $summaryText.Text = ""
        $outputBox.Text = ""
        $generateButton.Enabled = $false
        $statusLabel.Text = "No se pudo cargar la base."
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Error al cargar el Excel", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
    }
    finally {
        $form.UseWaitCursor = $false
    }
}

$loadButton.Add_Click($loadAction)

$generateButton.Add_Click({
    if (-not $script:CurrentDatabase) {
        [System.Windows.Forms.MessageBox]::Show("Primero necesitas cargar una base de cartas.", "Base no cargada", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
        return
    }

    try {
        $statusLabel.Text = "Generando sobres..."
        $form.UseWaitCursor = $true
        $allPacks = New-Object System.Collections.Generic.List[object]

        for ($index = 0; $index -lt [int]$packsInput.Value; $index++) {
            [void]$allPacks.Add((New-BoosterPack -Database $script:CurrentDatabase -CardsPerPack ([int]$cardsInput.Value)))
        }

        $outputBox.Text = Format-PackResults -Database $script:CurrentDatabase -Packs $allPacks -CardsPerPack ([int]$cardsInput.Value)
        $statusLabel.Text = "Se generaron $([int]$packsInput.Value) sobres."
    }
    catch {
        $statusLabel.Text = "No se pudieron generar los sobres."
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Error al generar", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
    }
    finally {
        $form.UseWaitCursor = $false
    }
})

if (Test-Path -LiteralPath $defaultExcel) {
    & $loadAction
}
else {
    $statusLabel.Text = "Selecciona un Excel y pulsa 'Cargar base'."
}

[void]$form.ShowDialog()
