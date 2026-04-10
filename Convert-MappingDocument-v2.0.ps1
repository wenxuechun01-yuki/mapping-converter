param(
    [string]$InputPath,
    [string]$OutputPath,
    [string]$TemplatePath,
    [string]$OutputDir,
    [switch]$Gui
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

function New-UtfString {
    param([int[]]$Codes)
    return (-join ($Codes | ForEach-Object { [char]$_ }))
}

# Chinese labels as Unicode code points
$LBL_BUSINESS = New-UtfString @(0x4E1A, 0x52A1, 0x8868, 0x53F7)
$LBL_REMARK = New-UtfString @(0x5907, 0x6CE8)
$LBL_DOWNLOAD = New-UtfString @(0x4E0B, 0x8F7D, 0x65B9, 0x6CD5)
$LBL_DOWNLOAD_LINK = New-UtfString @(0x4E0B, 0x8F7D, 0x94FE, 0x63A5)
$LBL_STORAGE_REQ = New-UtfString @(0x5165, 0x5E93, 0x8981, 0x6C42)
$LBL_CHANNEL = New-UtfString @(0x9891, 0x9053, 0x540D, 0x79F0)
$LBL_TABLE_NAME = New-UtfString @(0x8868, 0x540D)
$LBL_INDICATOR = New-UtfString @(0x6307, 0x6807, 0x4EE3, 0x7801)
$NAME_PREFIX_SHORT = New-UtfString @(0x81EA, 0x52A8, 0x5316, 0x9700, 0x6C42)
$NAME_PREFIX = New-UtfString @(0x81EA, 0x52A8, 0x5316, 0x9700, 0x6C42, 0x6587, 0x6863)
$AUTO_REQ_PREFIX = $NAME_PREFIX_SHORT + "-"
$AUTO_DOC_PREFIX = $NAME_PREFIX + "-"

$script:LogCallback = $null

function Invoke-Log {
    param([string]$Message)
    if ($script:LogCallback) {
        & $script:LogCallback $Message
    }
}

function ConvertTo-ColName {
    param([int]$Index)
    if ($Index -lt 1) {
        throw "Column index must start at 1."
    }
    $name = ""
    while ($Index -gt 0) {
        $rem = ($Index - 1) % 26
        $name = [char]([int][char]'A' + $rem) + $name
        $Index = [int](($Index - 1) / 26)
    }
    return $name
}

function ConvertTo-ColIndex {
    param([string]$Letters)
    $sum = 0
    foreach ($ch in $Letters.ToUpper().ToCharArray()) {
        $sum = $sum * 26 + ([int][char]$ch - [int][char]'A' + 1)
    }
    return $sum
}

function Parse-CellRef {
    param([string]$CellRef)
    if ($CellRef -match '^([A-Za-z]+)(\d+)$') {
        return @{
            Col = (ConvertTo-ColIndex $matches[1])
            Row = [int]$matches[2]
        }
    }
    return $null
}

function Get-ZipEntryText {
    param(
        [System.IO.Compression.ZipArchive]$Zip,
        [string]$EntryPath
    )
    $entry = $Zip.GetEntry($EntryPath)
    if (-not $entry) { return $null }
    $sr = New-Object System.IO.StreamReader($entry.Open())
    try { return $sr.ReadToEnd() } finally { $sr.Close() }
}

function Set-ZipEntryText {
    param(
        [System.IO.Compression.ZipArchive]$Zip,
        [string]$EntryPath,
        [string]$Content
    )
    $existing = $Zip.GetEntry($EntryPath)
    if ($existing) { $existing.Delete() }

    $entry = $Zip.CreateEntry($EntryPath)
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $sw = New-Object System.IO.StreamWriter($entry.Open(), $utf8NoBom)
    try { $sw.Write($Content) } finally { $sw.Close() }
}

function Load-XmlDocument {
    param([string]$XmlText)
    if ([string]::IsNullOrWhiteSpace($XmlText)) { return $null }
    $doc = New-Object System.Xml.XmlDocument
    $doc.PreserveWhitespace = $true
    try {
        $doc.LoadXml($XmlText)
        return $doc
    }
    catch {
        Invoke-Log ("XML 加载失败，尝试修复: " + $_.Exception.Message)
        return $null
    }
}

function Xml-ToString {
    param([System.Xml.XmlDocument]$Doc)
    $settings = New-Object System.Xml.XmlWriterSettings
    $settings.Encoding = New-Object System.Text.UTF8Encoding($false)
    $settings.Indent = $false
    $settings.OmitXmlDeclaration = $false
    $ms = New-Object System.IO.MemoryStream
    $writer = [System.Xml.XmlWriter]::Create($ms, $settings)
    try { $Doc.Save($writer) } finally { $writer.Close() }
    $bytes = $ms.ToArray()
    return [System.Text.Encoding]::UTF8.GetString($bytes)
}

function Get-WorkbookFirstSheetTarget {
    param([System.IO.Compression.ZipArchive]$Zip)
    $wbDoc = Load-XmlDocument (Get-ZipEntryText -Zip $Zip -EntryPath "xl/workbook.xml")
    $relsDoc = Load-XmlDocument (Get-ZipEntryText -Zip $Zip -EntryPath "xl/_rels/workbook.xml.rels")
    if (-not $wbDoc -or -not $relsDoc) {
        throw "Cannot read workbook structure."
    }

    $ridToTarget = @{}
    foreach ($rel in $relsDoc.SelectNodes("//*[local-name()='Relationship']")) {
        $id = $rel.GetAttribute("Id")
        $target = $rel.GetAttribute("Target")
        if (-not [string]::IsNullOrWhiteSpace($id)) {
            $ridToTarget[$id] = $target
        }
    }

    $sheetNode = $wbDoc.SelectSingleNode("//*[local-name()='sheet']")
    if (-not $sheetNode) {
        throw "Workbook has no sheet node."
    }

    $rid = $sheetNode.GetAttribute("r:id")
    if ([string]::IsNullOrWhiteSpace($rid)) {
        foreach ($attr in $sheetNode.Attributes) {
            if ($attr.LocalName -eq "id" -and $attr.Prefix -eq "r") {
                $rid = $attr.Value
                break
            }
        }
    }

    if ([string]::IsNullOrWhiteSpace($rid) -or -not $ridToTarget.ContainsKey($rid)) {
        throw "Cannot map first worksheet relationship."
    }

    $target = $ridToTarget[$rid]
    if ($target -notmatch '^xl/') {
        $target = "xl/" + $target.TrimStart('/')
    }
    return $target
}

function Get-WorkbookFirstSheetName {
    param([System.IO.Compression.ZipArchive]$Zip)
    $wbDoc = Load-XmlDocument (Get-ZipEntryText -Zip $Zip -EntryPath "xl/workbook.xml")
    if (-not $wbDoc) { return "" }
    $sheetNode = $wbDoc.SelectSingleNode("//*[local-name()='sheet']")
    if (-not $sheetNode) { return "" }
    return [string]$sheetNode.GetAttribute("name")
}

function Set-WorkbookFirstSheetName {
    param(
        [System.IO.Compression.ZipArchive]$Zip,
        [string]$SheetName = "Sheet1"
    )
    $wbDoc = Load-XmlDocument (Get-ZipEntryText -Zip $Zip -EntryPath "xl/workbook.xml")
    if (-not $wbDoc) { return }
    $sheetNode = $wbDoc.SelectSingleNode("//*[local-name()='sheet']")
    if (-not $sheetNode) { return }
    $sheetNode.SetAttribute("name", $SheetName)
    Set-ZipEntryText -Zip $Zip -EntryPath "xl/workbook.xml" -Content (Xml-ToString -Doc $wbDoc)
}

function Test-StandardTemplateFile {
    param([string]$TemplateFilePath)

    $result = @{
        IsValid = $false
        Reason = ""
        FirstSheetName = ""
        DrawingCount = 0
        MediaCount = 0
        TemplatePath = $TemplateFilePath
    }

    if ([string]::IsNullOrWhiteSpace($TemplateFilePath) -or -not (Test-Path -LiteralPath $TemplateFilePath)) {
        $result.Reason = "模板文件不存在。"
        return $result
    }

    $zip = [System.IO.Compression.ZipFile]::OpenRead($TemplateFilePath)
    try {
        $result.FirstSheetName = Get-WorkbookFirstSheetName -Zip $zip
        $result.DrawingCount = @($zip.Entries | Where-Object { $_.FullName -like "xl/drawings/*" }).Count
        $result.MediaCount = @($zip.Entries | Where-Object { $_.FullName -like "xl/media/*" }).Count

        $reasons = New-Object System.Collections.Generic.List[string]
        if ([string]::IsNullOrWhiteSpace($result.FirstSheetName)) {
            $reasons.Add("无法读取工作表名称。") | Out-Null
        }
        elseif ($result.FirstSheetName -ne "Sheet1") {
            $reasons.Add("首个工作表名称不是 Sheet1（当前为 " + $result.FirstSheetName + "）。") | Out-Null
        }

        if ($result.DrawingCount -gt 0 -or $result.MediaCount -gt 0) {
            $reasons.Add("包含图片或绘图对象（drawings=" + $result.DrawingCount + ", media=" + $result.MediaCount + "）。") | Out-Null
        }

        try {
            [void](Get-WorkbookFirstSheetTarget -Zip $zip)
        }
        catch {
            $reasons.Add("工作簿结构异常，无法定位首个 sheet。") | Out-Null
        }

        if ($reasons.Count -eq 0) {
            $result.IsValid = $true
        }
        else {
            $result.Reason = ($reasons -join " ")
        }
    }
    finally {
        $zip.Dispose()
    }

    return $result
}

function Assert-StandardTemplateFile {
    param([string]$TemplateFilePath)
    $check = Test-StandardTemplateFile -TemplateFilePath $TemplateFilePath
    if (-not $check.IsValid) {
        throw ("模板校验失败: " + $check.Reason + " 请使用标准模板（Sheet1 且不含图片/绘图对象）。")
    }
}

function Remove-VisualPartsFromWorkbook {
    param(
        [System.IO.Compression.ZipArchive]$Zip,
        [string]$SheetPath,
        [System.Xml.XmlDocument]$SheetDoc
    )

    $removedNodeCount = 0
    $removedRelCount = 0
    $removedEntryCount = 0

    if ($SheetDoc -and $SheetDoc.DocumentElement) {
        $nsmgr = New-Object System.Xml.XmlNamespaceManager($SheetDoc.NameTable)
        $nsmgr.AddNamespace("x", $SheetDoc.DocumentElement.NamespaceURI)
        $nodes = @($SheetDoc.SelectNodes("/x:worksheet/x:drawing | /x:worksheet/x:legacyDrawing | /x:worksheet/x:legacyDrawingHF | /x:worksheet/x:picture | /x:worksheet/x:oleObjects | /x:worksheet/x:controls", $nsmgr))
        foreach ($node in $nodes) {
            $node.ParentNode.RemoveChild($node) | Out-Null
            $removedNodeCount++
        }
    }

    $sheetPathNorm = ($SheetPath -replace "\\", "/")
    $sheetDir = [System.IO.Path]::GetDirectoryName($sheetPathNorm)
    if ([string]::IsNullOrWhiteSpace($sheetDir)) { $sheetDir = "xl/worksheets" }
    $sheetDir = $sheetDir -replace "\\", "/"
    $sheetFile = [System.IO.Path]::GetFileName($sheetPathNorm)
    $sheetRelsPath = $sheetDir + "/_rels/" + $sheetFile + ".rels"

    $relsDoc = Load-XmlDocument (Get-ZipEntryText -Zip $Zip -EntryPath $sheetRelsPath)
    if ($relsDoc) {
        $rels = @($relsDoc.SelectNodes("//*[local-name()='Relationship']"))
        foreach ($rel in $rels) {
            $type = $rel.GetAttribute("Type")
            $target = $rel.GetAttribute("Target")
            $isVisual = $false
            if ($type -match "/(drawing|image|chart|chartUserShapes)$") { $isVisual = $true }
            if ($target -match "^\.\./(drawings|media|charts)/") { $isVisual = $true }
            if ($isVisual) {
                $rel.ParentNode.RemoveChild($rel) | Out-Null
                $removedRelCount++
            }
        }

        if ($removedRelCount -gt 0) {
            $remain = @($relsDoc.SelectNodes("//*[local-name()='Relationship']")).Count
            if ($remain -eq 0) {
                $relsEntry = $Zip.GetEntry($sheetRelsPath)
                if ($relsEntry) { $relsEntry.Delete() }
            }
            else {
                Set-ZipEntryText -Zip $Zip -EntryPath $sheetRelsPath -Content (Xml-ToString -Doc $relsDoc)
            }
        }
    }

    $deleteEntries = @($Zip.Entries | Where-Object {
        $_.FullName -like "xl/drawings/*" -or $_.FullName -like "xl/media/*" -or $_.FullName -like "xl/charts/*" -or $_.FullName -like "xl/printerSettings/*"
    })
    foreach ($entry in $deleteEntries) {
        $entry.Delete()
        $removedEntryCount++
    }

    $contentTypes = Load-XmlDocument (Get-ZipEntryText -Zip $Zip -EntryPath "[Content_Types].xml")
    if ($contentTypes) {
        $changed = $false
        $overrideNodes = @($contentTypes.SelectNodes("//*[local-name()='Override']"))
        foreach ($node in $overrideNodes) {
            $partName = $node.GetAttribute("PartName")
            if ($partName -match "^/xl/(drawings|media|charts|printerSettings)/") {
                $node.ParentNode.RemoveChild($node) | Out-Null
                $changed = $true
            }
        }
        if ($changed) {
            Set-ZipEntryText -Zip $Zip -EntryPath "[Content_Types].xml" -Content (Xml-ToString -Doc $contentTypes)
        }
    }

    return @{
        RemovedNodeCount = $removedNodeCount
        RemovedRelCount = $removedRelCount
        RemovedEntryCount = $removedEntryCount
    }
}

function Get-SharedStringsList {
    param([System.IO.Compression.ZipArchive]$Zip)
    $doc = Load-XmlDocument (Get-ZipEntryText -Zip $Zip -EntryPath "xl/sharedStrings.xml")
    if (-not $doc) { return @() }

    $list = @()
    foreach ($si in $doc.SelectNodes("//*[local-name()='si']")) {
        $text = ""
        $tNode = $si.SelectSingleNode("./*[local-name()='t']")
        if ($tNode) {
            $text = [string]$tNode.InnerText
        }
        else {
            $runNodes = $si.SelectNodes("./*[local-name()='r']/*[local-name()='t']")
            if ($runNodes -and $runNodes.Count -gt 0) {
                $parts = @()
                foreach ($run in $runNodes) { $parts += [string]$run.InnerText }
                $text = ($parts -join "")
            }
        }
        $list += $text
    }
    return $list
}

function Build-SharedStringState {
    param([System.Xml.XmlDocument]$SharedStringsDoc)
    $list = New-Object System.Collections.Generic.List[string]
    $map = @{}

    foreach ($si in $SharedStringsDoc.SelectNodes("//*[local-name()='si']")) {
        $text = ""
        $tNode = $si.SelectSingleNode("./*[local-name()='t']")
        if ($tNode) {
            $text = [string]$tNode.InnerText
        }
        else {
            $runNodes = $si.SelectNodes("./*[local-name()='r']/*[local-name()='t']")
            if ($runNodes -and $runNodes.Count -gt 0) {
                $parts = @()
                foreach ($run in $runNodes) { $parts += [string]$run.InnerText }
                $text = ($parts -join "")
            }
        }

        $idx = $list.Count
        $list.Add($text) | Out-Null
        if (-not $map.ContainsKey($text)) {
            $map[$text] = $idx
        }
    }

    return @{ List = $list; Map = $map }
}

function Add-SharedString {
    param(
        [System.Xml.XmlDocument]$SharedStringsDoc,
        [hashtable]$SharedState,
        [string]$Text
    )
    if ($null -eq $Text) { $Text = "" }
    if ($SharedState.Map.ContainsKey($Text)) {
        return [int]$SharedState.Map[$Text]
    }

    $ns = $SharedStringsDoc.DocumentElement.NamespaceURI
    $si = $SharedStringsDoc.CreateElement("si", $ns)
    $t = $SharedStringsDoc.CreateElement("t", $ns)
    $t.InnerText = $Text
    $si.AppendChild($t) | Out-Null
    $SharedStringsDoc.DocumentElement.AppendChild($si) | Out-Null

    $idx = $SharedState.List.Count
    $SharedState.List.Add($Text) | Out-Null
    $SharedState.Map[$Text] = $idx
    return $idx
}

function Get-CellValue {
    param(
        [System.Xml.XmlElement]$Cell,
        [string[]]$SharedStrings
    )
    $t = $Cell.GetAttribute("t")

    if ($t -eq "s") {
        $v = $Cell.SelectSingleNode("./*[local-name()='v']")
        if (-not $v) { return "" }
        $idx = 0
        [void][int]::TryParse($v.InnerText, [ref]$idx)
        if ($idx -ge 0 -and $idx -lt $SharedStrings.Count) {
            return [string]$SharedStrings[$idx]
        }
        return ""
    }

    if ($t -eq "inlineStr") {
        $tNode = $Cell.SelectSingleNode("./*[local-name()='is']/*[local-name()='t']")
        if ($tNode) { return [string]$tNode.InnerText }
        $runNodes = $Cell.SelectNodes("./*[local-name()='is']/*[local-name()='r']/*[local-name()='t']")
        if ($runNodes -and $runNodes.Count -gt 0) {
            $parts = @()
            foreach ($run in $runNodes) { $parts += [string]$run.InnerText }
            return ($parts -join "")
        }
        return ""
    }

    $v2 = $Cell.SelectSingleNode("./*[local-name()='v']")
    if ($v2) { return [string]$v2.InnerText }
    return ""
}

function Get-CellTextFromMap {
    param(
        [hashtable]$Map,
        [int]$Row,
        [int]$Col
    )
    $key = "$Row,$Col"
    if ($Map.ContainsKey($key)) {
        return [string]$Map[$key]
    }
    return ""
}

function ConvertTo-SafeFileName {
    param([string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) {
        return ""
    }
    $invalidChars = [System.IO.Path]::GetInvalidFileNameChars()
    $pattern = "[" + [regex]::Escape((-join $invalidChars)) + "]"
    $clean = [regex]::Replace($Name, $pattern, "_")
    $clean = $clean.Trim().TrimEnd(".")
    if ($clean.Length -gt 120) {
        $clean = $clean.Substring(0, 120).Trim()
    }
    return $clean
}

function Extract-AfterColon {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return "" }
    $idxCn = $Text.IndexOf([char]0xFF1A)
    $idxEn = $Text.IndexOf(":")
    $idx = -1
    if ($idxCn -ge 0 -and $idxEn -ge 0) { $idx = [Math]::Min($idxCn, $idxEn) }
    elseif ($idxCn -ge 0) { $idx = $idxCn }
    elseif ($idxEn -ge 0) { $idx = $idxEn }
    if ($idx -ge 0 -and $idx + 1 -lt $Text.Length) {
        return $Text.Substring($idx + 1).Trim()
    }
    return $Text.Trim()
}

function Get-ChannelNameFromOldFile {
    param([string]$OldFilePath)

    $zip = [System.IO.Compression.ZipFile]::OpenRead($OldFilePath)
    try {
        $shared = Get-SharedStringsList -Zip $zip
        $sheetPath = Get-WorkbookFirstSheetTarget -Zip $zip
        $sheetDoc = Load-XmlDocument (Get-ZipEntryText -Zip $zip -EntryPath $sheetPath)
        if (-not $sheetDoc) { return "" }

        $cellMap = @{}
        $rowNodes = $sheetDoc.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")
        foreach ($rowNode in $rowNodes) {
            foreach ($cell in $rowNode.SelectNodes("./*[local-name()='c']")) {
                $ref = Parse-CellRef ($cell.GetAttribute("r"))
                if (-not $ref) { continue }
                $val = Get-CellValue -Cell $cell -SharedStrings $shared
                if (-not [string]::IsNullOrWhiteSpace($val)) {
                    $cellMap["$($ref.Row),$($ref.Col)"] = ($val -replace "`r|`n", " ").Trim()
                }
            }
        }

        for ($r = 1; $r -le 60; $r++) {
            for ($c = 1; $c -le 20; $c++) {
                $left = Get-CellTextFromMap -Map $cellMap -Row $r -Col $c
                if (-not [string]::IsNullOrWhiteSpace($left) -and $left.Contains($LBL_CHANNEL)) {
                    $right = (Get-CellTextFromMap -Map $cellMap -Row $r -Col ($c + 1)).Trim()
                    if (-not [string]::IsNullOrWhiteSpace($right)) {
                        return $right
                    }
                }
            }
        }

        return ""
    }
    finally {
        $zip.Dispose()
    }
}

function Detect-MappingHeaderRow {
    param(
        [hashtable]$CellMap,
        [int]$MaxRow,
        [int]$MaxCol
    )
    
    for ($r = 1; $r -le [Math]::Min($MaxRow, 100); $r++) {
        for ($c = 1; $c -le [Math]::Min($MaxCol, 20); $c++) {
            $val = Get-CellTextFromMap -Map $CellMap -Row $r -Col $c
            if ($val.Contains("指标代码")) {
                Invoke-Log ("检测到映射表头行: 第 $r 行")
                return $r
            }
        }
    }
    return 0
}

function Extract-MappingRecordsOptimized {
    param([string]$OldFilePath)

    Invoke-Log ("读取旧映射文件: " + $OldFilePath)

    $zip = [System.IO.Compression.ZipFile]::OpenRead($OldFilePath)
    try {
        $shared = Get-SharedStringsList -Zip $zip
        $sheetPath = Get-WorkbookFirstSheetTarget -Zip $zip
        $sheetDoc = Load-XmlDocument (Get-ZipEntryText -Zip $zip -EntryPath $sheetPath)
        if (-not $sheetDoc) {
            throw "Cannot read source worksheet."
        }

        $cellMap = @{}
        $maxRow = 0
        $maxCol = 0

        $rowNodes = $sheetDoc.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")
        foreach ($rowNode in $rowNodes) {
            foreach ($cell in $rowNode.SelectNodes("./*[local-name()='c']")) {
                $ref = Parse-CellRef ($cell.GetAttribute("r"))
                if (-not $ref) { continue }
                $val = Get-CellValue -Cell $cell -SharedStrings $shared
                if (-not [string]::IsNullOrWhiteSpace($val)) {
                    $val = ($val -replace "`r|`n", " ").Trim()
                    $cellMap["$($ref.Row),$($ref.Col)"] = $val
                }
                if ($ref.Row -gt $maxRow) { $maxRow = $ref.Row }
                if ($ref.Col -gt $maxCol) { $maxCol = $ref.Col }
            }
        }

        $businessTable = ""
        for ($r = 1; $r -le [Math]::Min($maxRow, 25); $r++) {
            for ($c = 1; $c -le [Math]::Min($maxCol, 5); $c++) {
                $left = Get-CellTextFromMap -Map $cellMap -Row $r -Col $c
                $right = Get-CellTextFromMap -Map $cellMap -Row $r -Col ($c + 1)
                
                if ($left.Contains("业务表号") -and -not [string]::IsNullOrWhiteSpace($right)) {
                    $businessTable = $right.Trim()
                    Invoke-Log ("提取业务表号: " + $businessTable)
                    break
                }
            }
            if (-not [string]::IsNullOrWhiteSpace($businessTable)) { break }
        }

        $globalRemark = ""
        for ($r = 1; $r -le [Math]::Min($maxRow, 25); $r++) {
            for ($c = 1; $c -le [Math]::Min($maxCol, 5); $c++) {
                $left = Get-CellTextFromMap -Map $cellMap -Row $r -Col $c
                $right = Get-CellTextFromMap -Map $cellMap -Row $r -Col ($c + 1)
                
                if ($left.Contains($LBL_REMARK) -and -not [string]::IsNullOrWhiteSpace($right)) {
                    $globalRemark = $right.Trim()
                    Invoke-Log ("提取全局备注: " + $globalRemark)
                    break
                }
            }
            if (-not [string]::IsNullOrWhiteSpace($globalRemark)) { break }
        }

        $headerRow = Detect-MappingHeaderRow -CellMap $cellMap -MaxRow $maxRow -MaxCol $maxCol
        if ($headerRow -eq 0) {
            throw "未找到映射表头（包含'指标代码'的行）"
        }

        $indicatorCol = 0
        $freqCol = 0
        $regionCol = 0

        for ($c = 1; $c -le [Math]::Min($maxCol, 10); $c++) {
            $header = Get-CellTextFromMap -Map $cellMap -Row $headerRow -Col $c
            if ($header.Contains("指标代码")) { $indicatorCol = $c }
            elseif ($header -match "(freq|频率)" -or $header -eq "3") { $freqCol = $c }
            elseif ($header.Contains("地区") -or $header.Contains("区域") -or $header -match "(地区名称|文件上表头)") { $regionCol = $c }
        }

        if ($indicatorCol -eq 0) { $indicatorCol = 1 }
        if ($freqCol -eq 0) { $freqCol = 2 }
        if ($regionCol -eq 0) { $regionCol = 3 }

        Invoke-Log ("识别列: 指标代码=$indicatorCol, freq=$freqCol, 地区+表头=$regionCol")

        $records = New-Object System.Collections.Generic.List[object]
        $emptyStreak = 0
        $started = $false

        for ($r = $headerRow + 1; $r -le $maxRow; $r++) {
            $code = (Get-CellTextFromMap -Map $cellMap -Row $r -Col $indicatorCol).Trim()

            if (-not [string]::IsNullOrWhiteSpace($code) -and $code.Contains($LBL_INDICATOR)) {
                Invoke-Log ("遇到指标代码标签，停止读取")
                break
            }

            if ([string]::IsNullOrWhiteSpace($code)) {
                if ($started) {
                    $emptyStreak++
                    if ($emptyStreak -ge 50) {
                        Invoke-Log ("连续50行空白，停止读取")
                        break
                    }
                }
                continue
            }

            if ($code -notmatch "^[A-Za-z]\d{3,}$") {
                continue
            }

            $started = $true
            $emptyStreak = 0

            $freq = (Get-CellTextFromMap -Map $cellMap -Row $r -Col $freqCol).Trim()
            $regionText = (Get-CellTextFromMap -Map $cellMap -Row $r -Col $regionCol).Trim()

            $records.Add([pscustomobject]@{
                IndicatorCode = $code
                BusinessTable = $businessTable
                ProcessNote = $globalRemark
                MappingData = @($freq, $regionText) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
            }) | Out-Null
        }

        if ($records.Count -eq 0) {
            throw "未提取到有效指标代码记录。"
        }

        Invoke-Log ("提取记录数: " + $records.Count)
        return $records
    }
    finally {
        $zip.Dispose()
    }
}

function Ensure-SharedStringsDoc {
    param([System.IO.Compression.ZipArchive]$Zip)
    $xml = Get-ZipEntryText -Zip $Zip -EntryPath "xl/sharedStrings.xml"
    if (-not [string]::IsNullOrWhiteSpace($xml)) {
        return (Load-XmlDocument $xml)
    }
    $doc = New-Object System.Xml.XmlDocument
    $doc.LoadXml('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"></sst>')
    return $doc
}

function Update-SheetDimension {
    param(
        [System.Xml.XmlDocument]$SheetDoc,
        [int]$LastCol,
        [int]$LastRow
    )
    $ns = $SheetDoc.DocumentElement.NamespaceURI
    $nsmgr = New-Object System.Xml.XmlNamespaceManager($SheetDoc.NameTable)
    $nsmgr.AddNamespace("x", $ns)

    $dimRef = "A1:$((ConvertTo-ColName $LastCol))$LastRow"
    $dimNode = $SheetDoc.SelectSingleNode("/x:worksheet/x:dimension", $nsmgr)
    if ($dimNode) {
        $dimNode.SetAttribute("ref", $dimRef)
        return
    }

    $newDim = $SheetDoc.CreateElement("dimension", $ns)
    $newDim.SetAttribute("ref", $dimRef)
    $root = $SheetDoc.DocumentElement
    if ($root.FirstChild) {
        $root.InsertBefore($newDim, $root.FirstChild) | Out-Null
    }
    else {
        $root.AppendChild($newDim) | Out-Null
    }
}

function Repair-ExcelXmlStructure {
    param([System.Xml.XmlDocument]$SheetDoc)
    
    $ns = $SheetDoc.DocumentElement.NamespaceURI
    $nsmgr = New-Object System.Xml.XmlNamespaceManager($SheetDoc.NameTable)
    $nsmgr.AddNamespace("x", $ns)
    
    $sheetData = $SheetDoc.SelectSingleNode("/x:worksheet/x:sheetData", $nsmgr)
    if (-not $sheetData) {
        Invoke-Log "添加缺失的 sheetData 节点"
        $root = $SheetDoc.DocumentElement
        $newSheetData = $SheetDoc.CreateElement("sheetData", $ns)
        $root.AppendChild($newSheetData) | Out-Null
    }
    
    $rows = @($SheetDoc.SelectNodes("//x:row", $nsmgr))
    foreach ($row in $rows) {
        if (-not $row.GetAttribute("r")) {
            Invoke-Log "修复行属性缺失"
            $row.SetAttribute("r", "1")
        }
        
        $cells = @($row.SelectNodes("./x:c", $nsmgr))
        foreach ($cell in $cells) {
            if (-not $cell.GetAttribute("r")) {
                $cell.SetAttribute("r", "A1")
            }
        }
    }
}

function Convert-OldToStandardOptimized {
    param(
        [string]$OldFilePath,
        [string]$TemplateFilePath,
        [string]$OutputFilePath,
        [scriptblock]$Logger
    )

    $prevLogger = $script:LogCallback
    if ($Logger) { $script:LogCallback = $Logger }
    try {
        Invoke-Log "开始解析旧映射数据..."
        $records = Extract-MappingRecordsOptimized -OldFilePath $OldFilePath
        if ($records.Count -eq 0) {
            throw "No valid mapping records were extracted."
        }

        Assert-StandardTemplateFile -TemplateFilePath $TemplateFilePath
        Invoke-Log "复制模板并写入结果..."
        Copy-Item -LiteralPath $TemplateFilePath -Destination $OutputFilePath -Force

        $zip = [System.IO.Compression.ZipFile]::Open($OutputFilePath, [System.IO.Compression.ZipArchiveMode]::Update)
        try {
            $sheetPath = Get-WorkbookFirstSheetTarget -Zip $zip
            $sheetDoc = Load-XmlDocument (Get-ZipEntryText -Zip $zip -EntryPath $sheetPath)
            if (-not $sheetDoc) { throw "Cannot read template worksheet." }

            Repair-ExcelXmlStructure -SheetDoc $sheetDoc

            Set-WorkbookFirstSheetName -Zip $zip -SheetName "Sheet1"
            $cleanup = Remove-VisualPartsFromWorkbook -Zip $zip -SheetPath $sheetPath -SheetDoc $sheetDoc
            if ($cleanup.RemovedNodeCount -gt 0 -or $cleanup.RemovedRelCount -gt 0 -or $cleanup.RemovedEntryCount -gt 0) {
                Invoke-Log ("已清理图形对象: sheetNodes=" + $cleanup.RemovedNodeCount + ", rels=" + $cleanup.RemovedRelCount + ", parts=" + $cleanup.RemovedEntryCount)
            }

            $sharedDoc = Ensure-SharedStringsDoc -Zip $zip
            $sharedState = Build-SharedStringState -SharedStringsDoc $sharedDoc

            $sheetNs = $sheetDoc.DocumentElement.NamespaceURI
            $nsmgr = New-Object System.Xml.XmlNamespaceManager($sheetDoc.NameTable)
            $nsmgr.AddNamespace("x", $sheetNs)
            $sheetData = $sheetDoc.SelectSingleNode("/x:worksheet/x:sheetData", $nsmgr)
            if (-not $sheetData) { throw "Template worksheet has no sheetData node." }

            $styleByCol = @{}
            $headerByCol = @{}
            
            $headerRow = $sheetData.SelectSingleNode("./x:row[@r='1']", $nsmgr)
            $maxTemplateCol = 0
            if ($headerRow) {
                foreach ($c in $headerRow.SelectNodes("./x:c", $nsmgr)) {
                    $ref = Parse-CellRef ($c.GetAttribute("r"))
                    if (-not $ref) { continue }
                    $headerByCol[$ref.Col] = (Get-CellValue -Cell $c -SharedStrings $sharedState.List)
                    if ($ref.Col -gt $maxTemplateCol) { $maxTemplateCol = $ref.Col }
                }
            }

            $row2 = $sheetData.SelectSingleNode("./x:row[@r='2']", $nsmgr)
            if ($row2) {
                foreach ($c in $row2.SelectNodes("./x:c", $nsmgr)) {
                    $ref = Parse-CellRef ($c.GetAttribute("r"))
                    if (-not $ref) { continue }
                    $s = $c.GetAttribute("s")
                    if (-not [string]::IsNullOrWhiteSpace($s)) {
                        $styleByCol[$ref.Col] = $s
                    }
                }
            }

            $rowsToRemove = @($sheetData.SelectNodes("./x:row[number(@r) > 1]", $nsmgr))
            foreach ($node in $rowsToRemove) {
                $sheetData.RemoveChild($node) | Out-Null
            }

            $maxMappingCols = 0
            for ($i = 0; $i -lt $records.Count; $i++) {
                $rowIndex = $i + 2
                $rec = $records[$i]

                $valueByCol = @{}
                $valueByCol[1] = [string]$rec.IndicatorCode
                $valueByCol[2] = [string]$rec.BusinessTable
                $valueByCol[3] = [string]$rec.ProcessNote

                if ($rec.MappingData -and $rec.MappingData.Count -gt 0) {
                    for ($mi = 0; $mi -lt $rec.MappingData.Count; $mi++) {
                        $colIdx = 4 + $mi
                        $valueByCol[$colIdx] = [string]$rec.MappingData[$mi]
                        if ($colIdx -gt $maxMappingCols) { $maxMappingCols = $colIdx }
                    }
                }

                $rowNode = $sheetDoc.CreateElement("row", $sheetNs)
                $rowNode.SetAttribute("r", [string]$rowIndex)

                foreach ($col in @($valueByCol.Keys | Sort-Object)) {
                    $value = [string]$valueByCol[$col]
                    if ([string]::IsNullOrWhiteSpace($value)) { continue }

                    $cellRef = "$(ConvertTo-ColName $col)$rowIndex"
                    $cellNode = $sheetDoc.CreateElement("c", $sheetNs)
                    $cellNode.SetAttribute("r", $cellRef)
                    if ($styleByCol.ContainsKey($col)) {
                        $cellNode.SetAttribute("s", [string]$styleByCol[$col])
                    }
                    $cellNode.SetAttribute("t", "s")

                    $idx = Add-SharedString -SharedStringsDoc $sharedDoc -SharedState $sharedState -Text $value
                    $vNode = $sheetDoc.CreateElement("v", $sheetNs)
                    $vNode.InnerText = [string]$idx
                    $cellNode.AppendChild($vNode) | Out-Null
                    $rowNode.AppendChild($cellNode) | Out-Null
                }

                $sheetData.AppendChild($rowNode) | Out-Null
            }

            $lastCol = [Math]::Max($maxTemplateCol, $maxMappingCols)
            $lastRow = [Math]::Max(1, $records.Count + 1)
            Update-SheetDimension -SheetDoc $sheetDoc -LastCol $lastCol -LastRow $lastRow

            $sstRoot = $sharedDoc.DocumentElement
            $uniqueCount = $sharedState.List.Count
            $sstRoot.SetAttribute("count", [string]$uniqueCount)
            $sstRoot.SetAttribute("uniqueCount", [string]$uniqueCount)

            Set-ZipEntryText -Zip $zip -EntryPath $sheetPath -Content (Xml-ToString -Doc $sheetDoc)
            Set-ZipEntryText -Zip $zip -EntryPath "xl/sharedStrings.xml" -Content (Xml-ToString -Doc $sharedDoc)

            Invoke-Log ("输出完成: " + $OutputFilePath)
            return @{
                RecordCount = $records.Count
                OutputPath = $OutputFilePath
            }
        }
        finally {
            $zip.Dispose()
        }
    }
    finally {
        $script:LogCallback = $prevLogger
    }
}

function Resolve-InputPath {
    param([string]$RawInputPath)

    if (-not [string]::IsNullOrWhiteSpace($RawInputPath)) {
        return (Resolve-Path -LiteralPath $RawInputPath).Path
    }

    Add-Type -AssemblyName System.Windows.Forms
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title = "Select old mapping xlsx"
    $dialog.Filter = "Excel files (*.xlsx)|*.xlsx"
    $dialog.Multiselect = $false
    $result = $dialog.ShowDialog()
    if ($result -ne [System.Windows.Forms.DialogResult]::OK) {
        throw "Input file was not selected."
    }
    return $dialog.FileName
}

function Resolve-TemplateForInput {
    param([string]$InputFilePath,[string]$RawTemplatePath)

    if (-not [string]::IsNullOrWhiteSpace($RawTemplatePath)) {
        $manualTemplate = (Resolve-Path -LiteralPath $RawTemplatePath).Path
        Assert-StandardTemplateFile -TemplateFilePath $manualTemplate
        return $manualTemplate
    }

    $searchDirs = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrWhiteSpace($InputFilePath)) {
        $inputDir = Split-Path -Path $InputFilePath -Parent
        if (-not [string]::IsNullOrWhiteSpace($inputDir)) { $searchDirs.Add($inputDir) | Out-Null }
    }
    if (-not [string]::IsNullOrWhiteSpace($PSScriptRoot)) {
        $searchDirs.Add($PSScriptRoot) | Out-Null
    }

    $uniqueDirs = $searchDirs | Select-Object -Unique
    $priorityCandidates = New-Object System.Collections.Generic.List[object]
    foreach ($dir in $uniqueDirs) {
        if (-not (Test-Path -LiteralPath $dir)) { continue }

        $files = Get-ChildItem -Path $dir -Filter "*.xlsx" -File -Recurse -ErrorAction SilentlyContinue
        foreach ($file in $files) {
            $name = [string]$file.Name

            if ($name.StartsWith($AUTO_DOC_PREFIX)) { continue }

            $score = 999
            if ($name.StartsWith($AUTO_REQ_PREFIX)) {
                $score = 1
            }
            elseif ($name.Contains("映射") -and $name.Contains("模板")) {
                $score = 2
            }

            if ($score -lt 999) {
                $priorityCandidates.Add([pscustomobject]@{
                    Score = $score
                    Name = $name
                    FullName = $file.FullName
                }) | Out-Null
            }
        }
    }

    $orderedCandidates = $priorityCandidates |
        Sort-Object Score, Name, FullName |
        Group-Object FullName |
        ForEach-Object { $_.Group[0] }

    $invalidReasons = New-Object System.Collections.Generic.List[string]
    foreach ($candidate in $orderedCandidates) {
        $check = Test-StandardTemplateFile -TemplateFilePath $candidate.FullName
        if ($check.IsValid) {
            return $candidate.FullName
        }
        $invalidReasons.Add($candidate.Name + ": " + $check.Reason) | Out-Null
    }

    $searched = ($uniqueDirs -join "; ")
    if ($invalidReasons.Count -gt 0) {
        throw ("未找到可用标准模板。搜索目录: " + $searched + "。候选文件均不符合要求: " + ($invalidReasons -join " | "))
    }
    throw ("未提供模板文件，且搜索目录中未找到可用标准模板。搜索目录: " + $searched)
}

function Get-DefaultOutputPath {
    param([string]$InputFilePath,[string]$TargetDir)

    $outDir = $TargetDir
    if ([string]::IsNullOrWhiteSpace($outDir)) {
        $outDir = Split-Path -Path $InputFilePath -Parent
    }
    if (-not (Test-Path -LiteralPath $outDir)) {
        New-Item -Path $outDir -ItemType Directory -Force | Out-Null
    }

    $channelName = ""
    try {
        $channelName = (Get-ChannelNameFromOldFile -OldFilePath $InputFilePath)
    }
    catch {
        $channelName = ""
    }

    $safeBusinessName = ""
    if (-not [string]::IsNullOrWhiteSpace($channelName)) {
        $safeBusinessName = ConvertTo-SafeFileName -Name $channelName
    }

    if ([string]::IsNullOrWhiteSpace($safeBusinessName)) {
        $safeBusinessName = [System.IO.Path]::GetFileNameWithoutExtension($InputFilePath)
    }

    $defaultName = $NAME_PREFIX + "-" + $safeBusinessName + ".xlsx"
    return (Join-Path $outDir $defaultName)
}

function Invoke-CLI {
    $resolvedInput = Resolve-InputPath -RawInputPath $InputPath
    $resolvedTemplate = Resolve-TemplateForInput -InputFilePath $resolvedInput -RawTemplatePath $TemplatePath

    $targetOutput = $OutputPath
    if ([string]::IsNullOrWhiteSpace($targetOutput)) {
        $targetOutput = Get-DefaultOutputPath -InputFilePath $resolvedInput -TargetDir $OutputDir
    }
    $resolvedOutput = [System.IO.Path]::GetFullPath($targetOutput)

    $logger = { param($m) Write-Host ("[" + (Get-Date).ToString("HH:mm:ss") + "] " + $m) }
    $summary = Convert-OldToStandardOptimized -OldFilePath $resolvedInput -TemplateFilePath $resolvedTemplate -OutputFilePath $resolvedOutput -Logger $logger

    Write-Host ""
    Write-Host "Conversion completed."
    Write-Host ("Input: " + $resolvedInput)
    Write-Host ("Output: " + $summary.OutputPath)
    Write-Host ("Rows: " + $summary.RecordCount)
}

function Show-ConverterGui {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    $T_TITLE = New-UtfString @(0x81EA,0x52A8,0x5316,0x9700,0x6C42,0x8F6C,0x6362,0x5668,0x0020,0x0056,0x0032,0x002E,0x0030)
    $T_OLD = New-UtfString @(0x65E7,0x6620,0x5C04,0x9700,0x6C42,0x6587,0x6863,0x0028,0x5FC5,0x9009,0x0029)
    $T_TPL = New-UtfString @(0x6807,0x51C6,0x6620,0x5C04,0x6A21,0x677F,0x0028,0x53EF,0x9009,0x0029)
    $T_OUT = New-UtfString @(0x5B58,0x653E,0x4F4D,0x7F6E)
    $T_UPLOAD = New-UtfString @(0x4E0A,0x4F20,0x002F,0x9009,0x62E9)
    $T_BROWSE = New-UtfString @(0x6D4F,0x89C8)
    $T_DEFAULT = New-UtfString @(0x9ED8,0x8BA4)
    $T_RUN = New-UtfString @(0x8FD0,0x884C,0x8F6C,0x6362)
    $T_OPEN = New-UtfString @(0x6253,0x5F00,0x8F93,0x51FA,0x4F4D,0x7F6E)
    $T_LOG = New-UtfString @(0x8FD0,0x884C,0x65E5,0x5FD7)

    $form = New-Object System.Windows.Forms.Form
    $form.Text = $T_TITLE
    $form.StartPosition = "CenterScreen"
    $form.Size = [System.Drawing.Size]::new(980, 650)
    $form.MinimumSize = [System.Drawing.Size]::new(980, 650)
    $form.Font = [System.Drawing.Font]::new("Microsoft YaHei UI", 9)

    function New-PathRow {
        param([string]$LabelText,[int]$Top)

        $lbl = New-Object System.Windows.Forms.Label
        $lbl.Text = $LabelText
        $lbl.Location = [System.Drawing.Point]::new(20, $Top + 6)
        $lbl.Size = [System.Drawing.Size]::new(180, 22)
        $form.Controls.Add($lbl)

        $tb = New-Object System.Windows.Forms.TextBox
        $tb.Location = [System.Drawing.Point]::new(200, $Top)
        $tb.Size = [System.Drawing.Size]::new(640, 28)
        $form.Controls.Add($tb)

        $btnUp = New-Object System.Windows.Forms.Button
        $btnUp.Text = $T_UPLOAD
        $btnUp.Location = [System.Drawing.Point]::new(850, $Top - 1)
        $btnUp.Size = [System.Drawing.Size]::new(97, 30)
        $form.Controls.Add($btnUp)

        return @{ TextBox = $tb; Upload = $btnUp }
    }

    $rowOld = New-PathRow -LabelText $T_OLD -Top 20
    $rowTpl = New-PathRow -LabelText $T_TPL -Top 58

    $lblOut = New-Object System.Windows.Forms.Label
    $lblOut.Text = $T_OUT
    $lblOut.Location = [System.Drawing.Point]::new(20, 110)
    $lblOut.Size = [System.Drawing.Size]::new(180, 22)
    $form.Controls.Add($lblOut)

    $txtOutDir = New-Object System.Windows.Forms.TextBox
    $txtOutDir.Location = [System.Drawing.Point]::new(200, 104)
    $txtOutDir.Size = [System.Drawing.Size]::new(540, 28)
    $form.Controls.Add($txtOutDir)

    $btnBrowseOut = New-Object System.Windows.Forms.Button
    $btnBrowseOut.Text = $T_BROWSE
    $btnBrowseOut.Location = [System.Drawing.Point]::new(750, 103)
    $btnBrowseOut.Size = [System.Drawing.Size]::new(95, 30)
    $form.Controls.Add($btnBrowseOut)

    $btnDefaultOut = New-Object System.Windows.Forms.Button
    $btnDefaultOut.Text = $T_DEFAULT
    $btnDefaultOut.Location = [System.Drawing.Point]::new(852, 103)
    $btnDefaultOut.Size = [System.Drawing.Size]::new(95, 30)
    $form.Controls.Add($btnDefaultOut)

    $btnRun = New-Object System.Windows.Forms.Button
    $btnRun.Text = $T_RUN
    $btnRun.Location = [System.Drawing.Point]::new(20, 144)
    $btnRun.Size = [System.Drawing.Size]::new(140, 34)
    $form.Controls.Add($btnRun)

    $btnOpenOut = New-Object System.Windows.Forms.Button
    $btnOpenOut.Text = $T_OPEN
    $btnOpenOut.Location = [System.Drawing.Point]::new(170, 144)
    $btnOpenOut.Size = [System.Drawing.Size]::new(160, 34)
    $btnOpenOut.Enabled = $false
    $form.Controls.Add($btnOpenOut)

    $lblLog = New-Object System.Windows.Forms.Label
    $lblLog.Text = $T_LOG
    $lblLog.Location = [System.Drawing.Point]::new(20, 190)
    $lblLog.Size = [System.Drawing.Size]::new(200, 22)
    $form.Controls.Add($lblLog)

    $txtLog = New-Object System.Windows.Forms.TextBox
    $txtLog.Location = [System.Drawing.Point]::new(20, 214)
    $txtLog.Size = [System.Drawing.Size]::new(927, 400)
    $txtLog.Multiline = $true
    $txtLog.ScrollBars = "Vertical"
    $txtLog.ReadOnly = $true
    $txtLog.WordWrap = $true
    $form.Controls.Add($txtLog)

    $script:lastOutputPath = ""

    function Add-UILog {
        param([string]$Message)
        $txtLog.AppendText("[" + (Get-Date).ToString("HH:mm:ss") + "] " + $Message + "`r`n")
        $txtLog.SelectionStart = $txtLog.TextLength
        $txtLog.ScrollToCaret()
        [System.Windows.Forms.Application]::DoEvents()
    }

    $UILogger = ${function:Add-UILog}.GetNewClosure()
    $ResolveTemplateFn = ${function:Resolve-TemplateForInput}.GetNewClosure()
    $GetDefaultOutputPathFn = ${function:Get-DefaultOutputPath}.GetNewClosure()
    $ConvertFn = ${function:Convert-OldToStandardOptimized}.GetNewClosure()

    function Bind-UploadButton {
        param(
            [System.Windows.Forms.Button]$Button,
            [System.Windows.Forms.TextBox]$TextBox
        )

        $Button.Add_Click({
            $dlg = New-Object System.Windows.Forms.OpenFileDialog
            $dlg.Filter = "Excel files (*.xlsx)|*.xlsx|All files (*.*)|*.*"
            $dlg.Multiselect = $false
            if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
                if ($TextBox -is [System.Windows.Forms.TextBox]) {
                    $TextBox.Text = $dlg.FileName
                }
                else {
                    & $UILogger "内部错误：目标输入框不可用。"
                }
            }
        }.GetNewClosure())
    }

    Bind-UploadButton -Button $rowOld.Upload -TextBox $rowOld.TextBox
    Bind-UploadButton -Button $rowTpl.Upload -TextBox $rowTpl.TextBox

    $btnDefaultOut.Add_Click({
        if (-not [string]::IsNullOrWhiteSpace($rowOld.TextBox.Text) -and (Test-Path -LiteralPath $rowOld.TextBox.Text)) {
            $txtOutDir.Text = (Split-Path -Path $rowOld.TextBox.Text -Parent)
            & $UILogger "输出目录已设为旧映射所在目录。"
        }
        else {
            $txtOutDir.Text = [Environment]::GetFolderPath("Desktop")
            & $UILogger "旧映射未选择，输出目录已设为桌面。"
        }
    }.GetNewClosure())

    $btnBrowseOut.Add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        if (-not [string]::IsNullOrWhiteSpace($txtOutDir.Text) -and (Test-Path -LiteralPath $txtOutDir.Text)) {
            $dlg.SelectedPath = $txtOutDir.Text
        }
        if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $txtOutDir.Text = $dlg.SelectedPath
        }
    }.GetNewClosure())

    $btnOpenOut.Add_Click({
        if (-not [string]::IsNullOrWhiteSpace($script:lastOutputPath) -and (Test-Path -LiteralPath $script:lastOutputPath)) {
            Start-Process -FilePath "explorer.exe" -ArgumentList "/select,`"$script:lastOutputPath`""
        }
        elseif (-not [string]::IsNullOrWhiteSpace($txtOutDir.Text) -and (Test-Path -LiteralPath $txtOutDir.Text)) {
            Start-Process -FilePath "explorer.exe" -ArgumentList "`"$($txtOutDir.Text)`""
        }
    }.GetNewClosure())

    $btnRun.Add_Click({
        $btnRun.Enabled = $false
        try {
            $oldPath = $rowOld.TextBox.Text.Trim()
            if ([string]::IsNullOrWhiteSpace($oldPath) -or -not (Test-Path -LiteralPath $oldPath)) {
                throw ($T_OLD + " 未选择或文件��存在。")
            }

            $rawTpl = $rowTpl.TextBox.Text.Trim()
            $outDir = $txtOutDir.Text.Trim()
            if ([string]::IsNullOrWhiteSpace($outDir)) {
                $outDir = Split-Path -Path $oldPath -Parent
                $txtOutDir.Text = $outDir
            }

            & $UILogger "开始任务。"
            & $UILogger ("旧映射: " + $oldPath)

            $resolvedTemplate = & $ResolveTemplateFn -InputFilePath $oldPath -RawTemplatePath $rawTpl
            & $UILogger ("模板: " + $resolvedTemplate)

            $targetOut = & $GetDefaultOutputPathFn -InputFilePath $oldPath -TargetDir $outDir
            & $UILogger ("输出文件: " + $targetOut)

            $logger = { param($m) & $UILogger $m }.GetNewClosure()
            $summary = & $ConvertFn -OldFilePath $oldPath -TemplateFilePath $resolvedTemplate -OutputFilePath $targetOut -Logger $logger

            $script:lastOutputPath = $summary.OutputPath
            $btnOpenOut.Enabled = $true
            & $UILogger ("完成，写入条数: " + $summary.RecordCount)
            [System.Windows.Forms.MessageBox]::Show("转换完成。`r`n输出: " + $summary.OutputPath, $T_TITLE, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        }
        catch {
            & $UILogger ("失败: " + $_.Exception.Message)
            [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, $T_TITLE, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        }
        finally {
            $btnRun.Enabled = $true
        }
    }.GetNewClosure())

    & $UILogger "就绪。请选择旧映射需求文档后运行。"
    [void]$form.ShowDialog()
}

$useGui = $Gui.IsPresent
if (-not $useGui) {
    if ([string]::IsNullOrWhiteSpace($InputPath) -and [string]::IsNullOrWhiteSpace($OutputPath) -and [string]::IsNullOrWhiteSpace($TemplatePath) -and [string]::IsNullOrWhiteSpace($OutputDir)) {
        $useGui = $true
    }
}

function Publish-LocalFunctionsToGlobal {
    if ([string]::IsNullOrWhiteSpace($PSCommandPath)) { return }
    $fns = Get-Command -CommandType Function |
        Where-Object { $_.ScriptBlock -and $_.ScriptBlock.File -eq $PSCommandPath } |
        Select-Object -ExpandProperty Name
    foreach ($fn in $fns) {
        $localPath = "Function:\$fn"
        $globalPath = "Function:\global:$fn"
        if (Test-Path -LiteralPath $localPath) {
            $sb = (Get-Item -LiteralPath $localPath).ScriptBlock
            Set-Item -LiteralPath $globalPath -Value $sb -Force
        }
    }
}

Publish-LocalFunctionsToGlobal

if ($useGui) { Show-ConverterGui } else { Invoke-CLI }
