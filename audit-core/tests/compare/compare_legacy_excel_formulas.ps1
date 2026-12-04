param(
    [Parameter(Mandatory)] [string] $Probe,
    [Parameter(Mandatory)] [string] $OutputDirectory,
    [string[]] $Group
)

$ErrorActionPreference = 'Stop'
$Probe = (Resolve-Path -LiteralPath $Probe).Path
if (Test-Path -LiteralPath $OutputDirectory) {
    throw "Output directory already exists: $OutputDirectory"
}
$root = [IO.Directory]::CreateDirectory($OutputDirectory).FullName
$suite = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'legacy_excel_formula_cases.json') -Raw |
    ConvertFrom-Json
$cases = @($suite.cases | Where-Object { -not $Group -or $_.group -in $Group })
if ($cases.Count -eq 0) { throw 'No matching formula groups' }

function Read-Part($archive, [string] $name) {
    $part = $archive.GetEntry($name)
    if ($null -eq $part) { throw "Missing XLSX part $name" }
    $reader = [IO.StreamReader]::new($part.Open())
    try { [xml] $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Read-Caches([string] $path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $book = Read-Part $zip 'xl/workbook.xml'
        $sheet = $book.SelectSingleNode("//*[local-name()='sheet' and @name='Cases']")
        $id = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $rels = Read-Part $zip 'xl/_rels/workbook.xml.rels'
        $rel = $rels.SelectSingleNode("//*[local-name()='Relationship' and @Id='$id']")
        $part = [uri]::new([uri] 'https://workbook.invalid/xl/workbook.xml', $rel.Target).AbsolutePath.TrimStart('/')
        $data = Read-Part $zip $part
        $strings = @()
        if ($null -ne $zip.GetEntry('xl/sharedStrings.xml')) {
            $shared = Read-Part $zip 'xl/sharedStrings.xml'
            $strings = @($shared.SelectNodes("//*[local-name()='si']") | ForEach-Object {
                ($_.SelectNodes(".//*[local-name()='t']") | ForEach-Object InnerText) -join ''
            })
        }

        $cells = @{}
        foreach ($cell in $data.SelectNodes("//*[local-name()='c' and *[local-name()='f']]")) {
            $kind = $cell.GetAttribute('t')
            $node = $cell.SelectSingleNode("*[local-name()='v']")
            $value = if ($node) { $node.InnerText }
            switch ($kind) {
                's' { $kind = 'str'; $value = $strings[[int] $value] }
                'str' { $value = [string] $value }
                'inlineStr' {
                    $kind = 'str'
                    $value = ($cell.SelectNodes(".//*[local-name()='t']") | ForEach-Object InnerText) -join ''
                }
                { $_ -in '', 'n' } {
                    $kind = 'n'
                    if ($null -ne $value -and $value -ne '') {
                        $value = [double]::Parse($value, [Globalization.CultureInfo]::InvariantCulture)
                    } else {
                        $kind = 'missing'
                        $value = $null
                    }
                }
            }
            $cells[$cell.GetAttribute('r')] = @{ kind = $kind; value = $value }
        }
        $cells
    } finally {
        $zip.Dispose()
    }
}

function Compare-Cache($expected, $actual) {
    if ($null -eq $actual -or $null -eq $expected -or $actual.kind -ne $expected.kind) { return $false }
    if ($expected.kind -ne 'n') { return $expected.value -ceq $actual.value }
    $scale = [Math]::Max([Math]::Abs($expected.value), [Math]::Abs($actual.value))
    [Math]::Abs($expected.value - $actual.value) -le [Math]::Max(1e-9, $scale * 1e-12)
}

function Invoke-Probe($request, [string] $directory) {
    $response = $request | ConvertTo-Json -Compress | & $Probe 2>> (Join-Path $directory 'probe.stderr.log')
    if ($LASTEXITCODE -ne 0) { return @{ok=$false; error="Probe exited $LASTEXITCODE"} }
    $response | ConvertFrom-Json -AsHashtable
}

function New-ExcelBaseline($excel, [array] $batch, [string] $path) {
    $book = $excel.Workbooks.Add(-4167)
    try {
        $results = $book.Worksheets.Item(1)
        $results.Name = 'Cases'
        $inputs = $book.Worksheets.Add()
        $inputs.Name = 'Inputs'
        $regions = @('East','West','East','West','East','North')
        $amounts = @(10,20,-5,18,0,15)
        $labels = @('red','blue','Redwood','green','red','blue')
        for ($i=0; $i -lt $amounts.Count; $i++) {
            $row = $i + 1
            $inputs.Cells.Item($row, 1).Value2 = [double] $row
            $inputs.Cells.Item($row, 2).Value2 = $regions[$i]
            $inputs.Cells.Item($row, 3).Value2 = [double] $amounts[$i]
            $inputs.Cells.Item($row, 4).Value2 = $labels[$i]
        }
        $inputs.Range('C7').Value2 = 'text'
        for ($i=1; $i -le 4; $i++) {
            $inputs.Cells.Item(1, $i + 5).Value2 = [double] $i
            $inputs.Cells.Item(2, $i + 5).Value2 = [double] ($i * 10)
        }
        for ($i=0; $i -lt $batch.Count; $i++) {
            $row = $i + 1
            $results.Cells.Item($row, 1).Value2 = $batch[$i].id
            $results.Cells.Item($row, 2).Formula = $batch[$i].formula
        }
        $excel.CalculateFullRebuild()
        $book.SaveAs($path, 51)
    } finally {
        $book.Close($false)
    }
}

function Invoke-FormulaBatch($excel, [array] $batch, [string] $name, [bool] $split) {
    $dir = [IO.Directory]::CreateDirectory((Join-Path $root $name)).FullName
    $oracle = Join-Path $dir 'excel.xlsx'
    $inputPath = Join-Path $dir 'input.xlsx'
    New-ExcelBaseline $excel $batch $oracle
    $prepare = Invoke-Probe @{action='prepare_calculation'; source=$oracle; output=$inputPath} $dir
    if (!$prepare.ok) { throw $prepare.error }
    $inputHash = (Get-FileHash -LiteralPath $inputPath -Algorithm SHA256).Hash
    $outputs = @{}
    $runs = @{}
    foreach ($engine in @('aspose-rust','betteroffice')) {
        $path = Join-Path $dir "$engine.xlsx"
        $action = if ($engine -eq 'aspose-rust') { 'calculate_rea' } else { 'calculate' }
        $run = Invoke-Probe @{action=$action; source=$inputPath; output=$path} $dir
        $runs[$engine] = $run
        if ($run.ok) { $outputs[$engine] = Read-Caches $path }
    }
    $runs | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $dir 'engine-runs.json') -Encoding utf8NoBOM
    if ((Get-FileHash -LiteralPath $inputPath -Algorithm SHA256).Hash -cne $inputHash) {
        throw "An engine modified the input workbook for $name"
    }
    if ($split -and $batch.Count -gt 1 -and $outputs.Count -ne 2) {
        foreach ($case in $batch) {
            Invoke-FormulaBatch $excel @($case) "$name/$($case.id)" $false
        }
        return
    }
    $expected = Read-Caches $oracle
    for ($i=0; $i -lt $batch.Count; $i++) {
        $address = 'B' + ($i + 1)
        $row = [ordered]@{ id=$batch[$i].id; group=$batch[$i].group; formula=$batch[$i].formula; excel=$expected[$address] }
        foreach ($engine in @('aspose-rust','betteroffice')) {
            if ($runs[$engine].ok) {
                $actual = $outputs[$engine][$address]
                $row[$engine] = @{ match=(Compare-Cache $expected[$address] $actual); value=$actual }
            } else {
                $row[$engine] = @{ match=$false; error=$runs[$engine].error }
            }
        }
        [pscustomobject] $row
    }
}

$excel = New-Object -ComObject Excel.Application
try {
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false
    $version = [string] $excel.Version
    $results = @(foreach ($batch in ($cases | Group-Object group)) {
        Invoke-FormulaBatch $excel $batch.Group $batch.Name $true
    })
} finally {
    $excel.Quit()
}
$both = @($results | Where-Object { $_.'aspose-rust'.match -and $_.betteroffice.match })
$report = [ordered]@{
    excel_version=$version
    numeric_tolerance=@{relative=1e-12; absolute=1e-9}
    references=$suite.sources
    total=$results.Count
    three_engines_match=$both.Count
    results=$results
}
$report | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath (Join-Path $root 'parity.json') -Encoding utf8NoBOM
"$($both.Count)/$($results.Count) match Excel COM in both engines"
$results | Where-Object { !$_.'aspose-rust'.match -or !$_.betteroffice.match } |
    Select-Object id, 'aspose-rust', betteroffice | ConvertTo-Json -Depth 7
if ($both.Count -ne $results.Count) { exit 1 }
