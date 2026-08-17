param(
  [string]$RepositoryRoot = (Split-Path -Parent $PSScriptRoot)
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

$skill = Join-Path $RepositoryRoot 'patent-innovation-planner'
$required = @(
  'README.md',
  'LICENSE',
  'NOTICE.md',
  'DATA_LICENSE.md',
  'DATA_PROVENANCE.md',
  'patent-innovation-planner/SKILL.md',
  'patent-innovation-planner/agents/openai.yaml',
  'patent-innovation-planner/references/拟名专用项目规则.md',
  'patent-innovation-planner/references/优先预审分类号资料索引.md',
  'patent-innovation-planner/references/分类号资料交叉核验报告.md',
  'patent-innovation-planner/references/优先审查四合一PDF结构与转换限制.md',
  'patent-innovation-planner/references/优先审查分类号（四合一文件）.md',
  'patent-innovation-planner/references/预审--优先审查--分类号匹配大全.md',
  'patent-innovation-planner/references/优先审查分类号（四合一文件）_PDF.md',
  'patent-innovation-planner/references/source/优先审查分类号（四合一文件）.xlsx',
  'patent-innovation-planner/references/source/预审--优先审查--分类号匹配大全.xlsx',
  'patent-innovation-planner/references/source/优先审查分类号（四合一文件）.pdf'
)

$missing = $required | Where-Object { -not (Test-Path -LiteralPath (Join-Path $RepositoryRoot $_)) }
if ($missing) { throw "Missing required release files: $($missing -join '; ')" }

$forbidden = @('patent-prosecution-suite', 'patent-claims-drafting', 'patent-specification-expander', 'solidworks-automation', 'autocad-automation')
foreach ($term in $forbidden) {
  $hits = rg -l --glob '!references/source/**' --fixed-strings -- $term $skill 2>$null
  if ($LASTEXITCODE -eq 0) { throw "Excluded dependency reference found for ${term}: $($hits -join '; ')" }
}

$xlsxChecks = @{
  '优先审查分类号（四合一文件）.xlsx' = @{ ExpectedMedia = 13; NoWorksheetHyperlinks = $false }
  '预审--优先审查--分类号匹配大全.xlsx' = @{ ExpectedMedia = 0; NoWorksheetHyperlinks = $true }
}

foreach ($file in $xlsxChecks.Keys) {
  $checks = $xlsxChecks[$file]
  $path = Join-Path $skill "references/source/$file"
  $archive = [System.IO.Compression.ZipFile]::OpenRead($path)
  try {
    $entries = @($archive.Entries)
    if (@($entries | Where-Object { $_.FullName -like 'customXml/*' }).Count -gt 0) { throw "customXml remains in $file" }
    $coreEntry = $entries | Where-Object { $_.FullName -eq 'docProps/core.xml' }
    if (-not $coreEntry) { throw "Missing core properties in $file" }
    $coreReader = [System.IO.StreamReader]::new($coreEntry.Open())
    try { $coreText = $coreReader.ReadToEnd() } finally { $coreReader.Dispose() }
    if ($coreText -match '<dc:creator[^>]*>\s*\S' -or $coreText -match '<cp:lastModifiedBy[^>]*>\s*\S') { throw "Identifying core author metadata remains in $file" }
    $mediaCount = @($entries | Where-Object { $_.FullName -like 'xl/media/*' }).Count
    if ($mediaCount -ne $checks['ExpectedMedia']) { throw "Unexpected embedded-media count in ${file}: $mediaCount" }
    foreach ($entry in $entries | Where-Object { $_.FullName -like '*.rels' }) {
      $reader = [System.IO.StreamReader]::new($entry.Open())
      try { $relationshipText = $reader.ReadToEnd() } finally { $reader.Dispose() }
      if ($relationshipText -match 'TargetMode="External"') { throw "External relationship remains in $file ($($entry.FullName))" }
    }
    if ($checks['NoWorksheetHyperlinks']) {
      foreach ($worksheet in $entries | Where-Object { $_.FullName -like 'xl/worksheets/*.xml' }) {
        $worksheetReader = [System.IO.StreamReader]::new($worksheet.Open())
        try { $worksheetText = $worksheetReader.ReadToEnd() } finally { $worksheetReader.Dispose() }
        if ($worksheetText -match '<hyperlinks(?:\s|>)') { throw "Worksheet hyperlink nodes remain in $file ($($worksheet.FullName))" }
      }
    }
  } finally { $archive.Dispose() }
}

$expectedHashes = [ordered]@{
  'patent-innovation-planner/references/source/优先审查分类号（四合一文件）.xlsx' = 'C586331C009A52DFDD996FFF5AC98FDA8499EB131E483BC8DEB50BF8A1C9CE3A'
  'patent-innovation-planner/references/source/预审--优先审查--分类号匹配大全.xlsx' = '148D7039A5508B75874A133B4D9249C2AF2235049C75C67BA9FAECA0DBE10736'
  'patent-innovation-planner/references/source/优先审查分类号（四合一文件）.pdf' = 'EEA32409388BB68E0EA9D1D92AD96113863AB2CBEF5668E951B4CBA1EF70C869'
  'patent-innovation-planner/references/优先审查分类号（四合一文件）.md' = '8645F3FA4017E46BF29559E040A9CF15F26321E4D20806743DD5E8C064CA9883'
  'patent-innovation-planner/references/预审--优先审查--分类号匹配大全.md' = '25D2E5776D5FE0F895E576822A75845D9B42AC51A94662935D7F3DBEFD856401'
  'patent-innovation-planner/references/优先审查分类号（四合一文件）_PDF.md' = 'B464805F6B5EC02CCC6EA0B10F7B15463606FE1DFFB2CDD03445BD401A479430'
  'patent-innovation-planner/references/优先预审分类号资料索引.md' = 'C67A702262446958750F5893704F57716A1B32D0B3918ACAC296D51600E6201C'
  'patent-innovation-planner/references/优先审查四合一PDF结构与转换限制.md' = '2CC710D463588F1B158DBB935EAC571217B6FB1258864A229537181FD959C9BA'
  'patent-innovation-planner/references/分类号资料交叉核验报告.md' = '53786F4F7DAAAA4D3139A8EED03B059D6B59275D4AE4BEAA8762820B7408BEC8'
}

foreach ($item in $expectedHashes.GetEnumerator()) {
  $path = Join-Path $RepositoryRoot $item.Key
  $hash = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
  if ($hash -ne $item.Value) { throw "Unexpected SHA-256 for $($item.Key) (got $hash)" }
}

Write-Output 'Release boundary checks passed.'
