Add-Type -AssemblyName System.IO.Compression.FileSystem

$ErrorActionPreference = "Stop"

$RootDir = Split-Path -Parent $PSScriptRoot
$DataDir = Join-Path $RootDir "data"
$OutputDir = Join-Path $RootDir "outputs"
New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null

function Get-ZipText($zip, [string]$name) {
    $entry = $zip.GetEntry($name)
    if ($null -eq $entry) { return $null }
    $stream = $entry.Open()
    $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8)
    try {
        return $reader.ReadToEnd()
    } finally {
        $reader.Close()
        $stream.Close()
    }
}

function Get-ColumnNumber([string]$cellRef) {
    $letters = ([regex]::Match($cellRef, "^[A-Z]+")).Value
    $n = 0
    foreach ($ch in $letters.ToCharArray()) {
        $n = $n * 26 + ([int][char]$ch - [int][char]"A" + 1)
    }
    return $n
}

function Get-RowNumber([string]$cellRef) {
    return [int]([regex]::Match($cellRef, "\d+").Value)
}

function Get-SharedStrings($zip) {
    $text = Get-ZipText $zip "xl/sharedStrings.xml"
    $strings = @()
    if ($text) {
        [xml]$xml = $text
        foreach ($si in $xml.sst.si) {
            $pieces = @()
            if ($si.t) { $pieces += [string]$si.t }
            if ($si.r) {
                foreach ($run in $si.r) {
                    if ($run.t) { $pieces += [string]$run.t }
                }
            }
            $strings += (($pieces -join "") -replace "\s+", " ").Trim()
        }
    }
    return ,$strings
}

function Get-CellText($cell, $sharedStrings) {
    $type = [string]$cell.t
    if ($type -eq "s") { return $sharedStrings[[int]$cell.v] }
    if ($type -eq "inlineStr") {
        if ($cell.is.t) { return [string]$cell.is.t }
        if ($cell.is.r) { return (($cell.is.r | ForEach-Object { [string]$_.t }) -join "") }
    }
    if ($null -ne $cell.v) { return [string]$cell.v }
    return ""
}

function Read-XlsxRows([string]$path) {
    $zip = [System.IO.Compression.ZipFile]::OpenRead($path)
    try {
        $sharedStrings = Get-SharedStrings $zip
        [xml]$workbook = Get-ZipText $zip "xl/workbook.xml"
        [xml]$relationships = Get-ZipText $zip "xl/_rels/workbook.xml.rels"
        $relationshipMap = @{}
        foreach ($rel in $relationships.Relationships.Relationship) {
            $relationshipMap[[string]$rel.Id] = ([string]$rel.Target -replace "^/", "")
        }

        $sheet = $workbook.GetElementsByTagName("sheet")[0]
        $relationshipId = $sheet.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
        $target = $relationshipMap[$relationshipId]
        if ($target -notlike "xl/*") { $target = "xl/" + $target }

        [xml]$sheetXml = Get-ZipText $zip $target
        $rows = @{}
        $maxRow = 0
        $maxCol = 0

        foreach ($row in $sheetXml.GetElementsByTagName("row")) {
            foreach ($cell in $row.GetElementsByTagName("c")) {
                $ref = [string]$cell.r
                if (-not $ref) { continue }
                $value = Get-CellText $cell $sharedStrings
                if ($value -eq "") { continue }

                $rowNumber = Get-RowNumber $ref
                $columnNumber = Get-ColumnNumber $ref
                if (-not $rows.ContainsKey($rowNumber)) { $rows[$rowNumber] = @{} }
                $rows[$rowNumber][$columnNumber] = $value
                if ($rowNumber -gt $maxRow) { $maxRow = $rowNumber }
                if ($columnNumber -gt $maxCol) { $maxCol = $columnNumber }
            }
        }

        return @{
            Rows = $rows
            MaxRow = $maxRow
            MaxCol = $maxCol
            SheetName = $sheet.GetAttribute("name")
        }
    } finally {
        $zip.Dispose()
    }
}

function To-Number($value) {
    if ($null -eq $value -or $value -eq "") { return 0.0 }
    return [double]$value
}

function Get-YearFromName([string]$name) {
    return [int]([regex]::Match($name, "_(\d{4})\.xlsx$").Groups[1].Value)
}

function Get-Rate($numerator, $denominator) {
    if ($denominator -eq 0) { return 0.0 }
    return [math]::Round(($numerator / $denominator) * 100, 1)
}

function New-ValidationRow($check, $expected, $actual, $detail) {
    $status = if ([math]::Abs(([double]$expected) - ([double]$actual)) -lt 0.0001) { "PASS" } else { "FAIL" }
    return [pscustomobject]@{
        check = $check
        expected = $expected
        actual = $actual
        status = $status
        detail = $detail
    }
}

function Is-DropoutWorkbook($book) {
    return ($book.MaxCol -eq 18 -and $book.MaxRow -eq 28 -and $book.Rows.ContainsKey(7) -and $book.Rows[7].ContainsKey(18))
}

function Is-ForeignStudentStatusWorkbook($book) {
    return ($book.MaxCol -eq 27 -and $book.Rows.ContainsKey(9) -and $book.Rows[9].ContainsKey(27))
}

function Read-DropoutRecords {
    $records = @()
    $xlsxFiles = Get-ChildItem -LiteralPath $DataDir -Filter "*.xlsx" | Sort-Object Name

    foreach ($file in $xlsxFiles) {
        $book = Read-XlsxRows $file.FullName
        if (-not (Is-DropoutWorkbook $book)) { continue }

        $fileYear = Get-YearFromName $file.Name
        $rows = $book.Rows
        $maxRow = $book.MaxRow

        $baseYear = ""
        for ($rowNumber = 8; $rowNumber -le $maxRow; $rowNumber++) {
            $row = $rows[$rowNumber]
            if ($row.ContainsKey(1)) {
                $baseYear = [string]$row[1]
                break
            }
        }

        $total = $rows[7]
        $records += [pscustomobject]@{
            record_type = "TOTAL"
            file_name = $file.Name
            file_year = $fileYear
            base_year = [int]$baseYear
            country = "TOTAL"
            enrolled_total = To-Number $total[4]
            enrolled_degree = To-Number $total[5]
            enrolled_joint = To-Number $total[6]
            enrolled_language = To-Number $total[7]
            enrolled_exchange = To-Number $total[8]
            enrolled_visit = To-Number $total[9]
            enrolled_other = To-Number $total[10]
            dropout_total = To-Number $total[11]
            dropout_degree = To-Number $total[12]
            dropout_joint = To-Number $total[13]
            dropout_language = To-Number $total[14]
            dropout_exchange = To-Number $total[15]
            dropout_visit = To-Number $total[16]
            dropout_other = To-Number $total[17]
            dropout_rate = To-Number $total[18]
        }

        $forwardBaseYear = ""
        for ($rowNumber = 8; $rowNumber -le $maxRow; $rowNumber++) {
            $row = $rows[$rowNumber]
            if ($row.ContainsKey(1)) { $forwardBaseYear = [string]$row[1] }
            $country = $row[3]
            if (-not $country) { continue }

            $records += [pscustomobject]@{
                record_type = "COUNTRY"
                file_name = $file.Name
                file_year = $fileYear
                base_year = [int]$forwardBaseYear
                country = [string]$country
                enrolled_total = To-Number $row[4]
                enrolled_degree = To-Number $row[5]
                enrolled_joint = To-Number $row[6]
                enrolled_language = To-Number $row[7]
                enrolled_exchange = To-Number $row[8]
                enrolled_visit = To-Number $row[9]
                enrolled_other = To-Number $row[10]
                dropout_total = To-Number $row[11]
                dropout_degree = To-Number $row[12]
                dropout_joint = To-Number $row[13]
                dropout_language = To-Number $row[14]
                dropout_exchange = To-Number $row[15]
                dropout_visit = To-Number $row[16]
                dropout_other = To-Number $row[17]
                dropout_rate = To-Number $row[18]
            }
        }
    }

    return ,$records
}

function Read-StatusTotals {
    $totals = @{}
    $xlsxFiles = Get-ChildItem -LiteralPath $DataDir -Filter "*.xlsx" | Sort-Object Name

    foreach ($file in $xlsxFiles) {
        $book = Read-XlsxRows $file.FullName
        if (-not (Is-ForeignStudentStatusWorkbook $book)) { continue }

        $fileYear = Get-YearFromName $file.Name
        $row = $book.Rows[9]
        $totals[$fileYear] = [pscustomobject]@{
            file_name = $file.Name
            file_year = $fileYear
            enrolled_total = To-Number $row[4]
            enrolled_degree = To-Number $row[5]
            enrolled_language = To-Number $row[13]
            enrolled_exchange = To-Number $row[14]
        }
    }

    return $totals
}

function Add-ProgramRows($sourceRows) {
    $programs = @(
        @{ code = "degree"; label = "degree"; enrolled = "enrolled_degree"; dropout = "dropout_degree" },
        @{ code = "joint"; label = "joint_curriculum"; enrolled = "enrolled_joint"; dropout = "dropout_joint" },
        @{ code = "language"; label = "language_training"; enrolled = "enrolled_language"; dropout = "dropout_language" },
        @{ code = "exchange"; label = "exchange"; enrolled = "enrolled_exchange"; dropout = "dropout_exchange" },
        @{ code = "visit"; label = "visiting"; enrolled = "enrolled_visit"; dropout = "dropout_visit" },
        @{ code = "other"; label = "other_training"; enrolled = "enrolled_other"; dropout = "dropout_other" }
    )

    $programRows = @()
    foreach ($row in $sourceRows) {
        foreach ($program in $programs) {
            $enrolled = [double]$row.($program.enrolled)
            $dropouts = [double]$row.($program.dropout)
            if ($enrolled -eq 0 -and $dropouts -eq 0) { continue }
            $programRows += [pscustomobject]@{
                record_type = $row.record_type
                base_year = $row.base_year
                country = $row.country
                program_code = $program.code
                program = $program.label
                enrolled = $enrolled
                dropouts = $dropouts
                dropout_rate = Get-Rate $dropouts $enrolled
                total_dropout_contribution = 0.0
            }
        }
    }

    $totalByYear = @{}
    foreach ($total in ($sourceRows | Where-Object { $_.record_type -eq "TOTAL" })) {
        $totalByYear[$total.base_year] = [double]$total.dropout_total
    }

    foreach ($row in $programRows) {
        $yearTotal = [double]$totalByYear[$row.base_year]
        if ($yearTotal -gt 0) {
            $row.total_dropout_contribution = [math]::Round(($row.dropouts / $yearTotal) * 100, 1)
        }
    }

    return ,$programRows
}

function Get-PriorityReason($row) {
    $reasons = @()
    if ($row.dropouts -ge 3) { $reasons += "dropouts >= 3" }
    if ($row.enrolled -ge 10 -and $row.dropout_rate -ge 5) { $reasons += "enrolled >= 10 and rate >= 5%" }
    if ($row.enrolled -lt 5 -and $row.dropout_rate -ge 20) { $reasons += "small denominator: do not rank by rate alone" }
    return $reasons -join "; "
}

function Get-Hypothesis($country, $program) {
    if ($program -eq "degree") { return "Academic performance, language readiness, or enrollment continuity risk" }
    if ($program -eq "language_training") { return "Attendance, living adaptation, or visa/residence support risk" }
    return "Needs group-specific case review"
}

function Get-Intervention($program) {
    if ($program -eq "degree") { return "Advisor review, first-term grade monitoring, mentoring, language support" }
    if ($program -eq "language_training") { return "Attendance alert, living support check-in, visa/residence support" }
    return "4/8/12 week check-in and case review"
}

$dropoutRecords = Read-DropoutRecords
if (($dropoutRecords | Measure-Object).Count -eq 0) {
    throw "No dropout workbooks were detected."
}

$statusTotals = Read-StatusTotals
$yearTotals = $dropoutRecords | Where-Object { $_.record_type -eq "TOTAL" } | Sort-Object base_year
$countryRows = $dropoutRecords | Where-Object { $_.record_type -eq "COUNTRY" } | Sort-Object base_year, country
$programRows = Add-ProgramRows $dropoutRecords
$programSummary = $programRows | Where-Object { $_.record_type -eq "TOTAL" } | Sort-Object base_year, program
$countryProgramRows = $programRows | Where-Object { $_.record_type -eq "COUNTRY" } | Sort-Object base_year, country, program

$priorityRows = $countryProgramRows |
    Where-Object {
        ($_.dropouts -ge 3) -or
        ($_.enrolled -ge 10 -and $_.dropout_rate -ge 5)
    } |
    ForEach-Object {
        [pscustomobject]@{
            base_year = $_.base_year
            risk_group = "$($_.country) / $($_.program)"
            country = $_.country
            program = $_.program
            enrolled = $_.enrolled
            dropouts = $_.dropouts
            dropout_rate = $_.dropout_rate
            total_dropout_contribution = $_.total_dropout_contribution
            priority_reason = Get-PriorityReason $_
            main_hypothesis = Get-Hypothesis $_.country $_.program
            intervention = Get-Intervention $_.program
        }
    } |
    Sort-Object @{ Expression = "base_year"; Descending = $false }, @{ Expression = "dropouts"; Descending = $true }, @{ Expression = "enrolled"; Descending = $true }

$validations = @()
foreach ($total in $yearTotals) {
    $year = $total.base_year
    $countries = $countryRows | Where-Object { $_.base_year -eq $year }
    $validations += New-ValidationRow "country enrolled sum matches total ($year)" $total.enrolled_total (($countries | Measure-Object enrolled_total -Sum).Sum) "sum country enrolled_total"
    $validations += New-ValidationRow "country dropout sum matches total ($year)" $total.dropout_total (($countries | Measure-Object dropout_total -Sum).Sum) "sum country dropout_total"
    $programs = $programSummary | Where-Object { $_.base_year -eq $year }
    $validations += New-ValidationRow "program dropout sum matches total ($year)" $total.dropout_total (($programs | Measure-Object dropouts -Sum).Sum) "sum program dropouts"

    if ($statusTotals.ContainsKey($year)) {
        $status = $statusTotals[$year]
        $validations += New-ValidationRow "dropout file aligns with status total ($year)" $status.enrolled_total $total.enrolled_total "$($total.file_name) vs $($status.file_name)"
    } else {
        $validations += [pscustomobject]@{
            check = "dropout file aligns with status total ($year)"
            expected = ""
            actual = $total.enrolled_total
            status = "INFO"
            detail = "No matching status workbook; use as trend reference only"
        }
    }
}

$studentSchema = @(
    @{ column = "base_year"; description = "analysis year"; required = "Y"; privacy = "low" },
    @{ column = "anonymous_student_id"; description = "pseudonymous student id"; required = "Y"; privacy = "pseudonymous" },
    @{ column = "country"; description = "nationality/country"; required = "Y"; privacy = "medium" },
    @{ column = "program_type"; description = "degree/language/exchange/visiting/other"; required = "Y"; privacy = "low" },
    @{ column = "admission_term"; description = "admission term"; required = "Y"; privacy = "medium" },
    @{ column = "stay_months"; description = "months since entry/admission"; required = "N"; privacy = "medium" },
    @{ column = "academic_status"; description = "enrolled/leave/withdrawn/dismissed/etc."; required = "Y"; privacy = "medium" },
    @{ column = "dropout_flag"; description = "dropout indicator"; required = "Y"; privacy = "low" },
    @{ column = "gpa"; description = "GPA"; required = "N"; privacy = "high" },
    @{ column = "earned_credits"; description = "earned credits"; required = "N"; privacy = "high" },
    @{ column = "attendance_rate"; description = "attendance rate"; required = "N"; privacy = "high" },
    @{ column = "counseling_count"; description = "counseling count"; required = "N"; privacy = "high" },
    @{ column = "dormitory_flag"; description = "dormitory placement flag"; required = "N"; privacy = "medium" },
    @{ column = "language_requirement_flag"; description = "language requirement met flag"; required = "N"; privacy = "medium" },
    @{ column = "tuition_payment_status"; description = "tuition/payment status"; required = "N"; privacy = "high" },
    @{ column = "visa_status"; description = "visa status"; required = "N"; privacy = "high" }
) | ForEach-Object { [pscustomobject]$_ }

$warningRules = @(
    @{ rule_id = "EW01"; signal = "first-term academic weakness"; threshold = "GPA bottom quartile or academic probation"; action = "academic advising and tutoring" },
    @{ rule_id = "EW02"; signal = "attendance decline"; threshold = "attendance below 80% at week 4 or 8"; action = "immediate advisor interview" },
    @{ rule_id = "EW03"; signal = "no counseling contact"; threshold = "high-risk group and zero counseling by week 8"; action = "schedule country/program advisor session" },
    @{ rule_id = "EW04"; signal = "housing risk"; threshold = "new arrival or non-degree student without dormitory placement"; action = "living support check-in" },
    @{ rule_id = "EW05"; signal = "registration or visa delay"; threshold = "tuition/registration delay or visa renewal issue"; action = "administrative and residence support" },
    @{ rule_id = "EW99"; signal = "intensive management"; threshold = "two or more EW01-EW05 signals"; action = "add to 4/8/12 week intervention list" }
) | ForEach-Object { [pscustomobject]$_ }

$yearTotals | Export-Csv -Path (Join-Path $OutputDir "dropout_year_summary.csv") -NoTypeInformation -Encoding UTF8
$countryRows | Export-Csv -Path (Join-Path $OutputDir "dropout_country_summary.csv") -NoTypeInformation -Encoding UTF8
$programSummary | Export-Csv -Path (Join-Path $OutputDir "dropout_program_summary.csv") -NoTypeInformation -Encoding UTF8
$countryProgramRows | Export-Csv -Path (Join-Path $OutputDir "dropout_country_program_summary.csv") -NoTypeInformation -Encoding UTF8
$priorityRows | Export-Csv -Path (Join-Path $OutputDir "dropout_priority_groups.csv") -NoTypeInformation -Encoding UTF8
$validations | Export-Csv -Path (Join-Path $OutputDir "dropout_validation.csv") -NoTypeInformation -Encoding UTF8
$studentSchema | Export-Csv -Path (Join-Path $OutputDir "student_level_schema.csv") -NoTypeInformation -Encoding UTF8
$warningRules | Export-Csv -Path (Join-Path $OutputDir "early_warning_rules.csv") -NoTypeInformation -Encoding UTF8

$topCountries = $countryRows |
    Group-Object country |
    ForEach-Object {
        $enrolled = ($_.Group | Measure-Object enrolled_total -Sum).Sum
        $dropouts = ($_.Group | Measure-Object dropout_total -Sum).Sum
        [pscustomobject]@{
            country = $_.Name
            enrolled_3yr = $enrolled
            dropouts_3yr = $dropouts
            rate_3yr = Get-Rate $dropouts $enrolled
        }
    } |
    Sort-Object @{ Expression = "dropouts_3yr"; Descending = $true }, @{ Expression = "enrolled_3yr"; Descending = $true } |
    Select-Object -First 10

$reportLines = @()
$reportLines += "# Foreign Student Dropout 3-Year Analysis and Intervention Plan"
$reportLines += ""
$reportLines += "## 1. Year Alignment"
$reportLines += ""
$reportLines += "The analysis uses the workbook body year (base_year), not the filename year. Dropout workbooks for 2023, 2024, and 2025 correspond to base years 2022, 2023, and 2024."
$reportLines += ""
$reportLines += "| base_year | enrolled | dropouts | dropout_rate | degree_dropouts | language_dropouts | exchange_dropouts |"
$reportLines += "|---:|---:|---:|---:|---:|---:|---:|"
foreach ($row in $yearTotals) {
    $reportLines += "| $($row.base_year) | $([int]$row.enrolled_total) | $([int]$row.dropout_total) | $($row.dropout_rate)% | $([int]$row.dropout_degree) | $([int]$row.dropout_language) | $([int]$row.dropout_exchange) |"
}
$reportLines += ""
$reportLines += "## 2. Top Countries by 3-Year Dropouts"
$reportLines += ""
$reportLines += "| country | enrolled_3yr | dropouts_3yr | dropout_rate_3yr |"
$reportLines += "|---|---:|---:|---:|"
foreach ($row in $topCountries) {
    $reportLines += "| $($row.country) | $([int]$row.enrolled_3yr) | $([int]$row.dropouts_3yr) | $($row.rate_3yr)% |"
}
$reportLines += ""
$reportLines += "## 3. Priority Groups"
$reportLines += ""
$reportLines += "Priority rule: dropouts >= 3, or enrolled >= 10 and dropout_rate >= 5%. Small denominators must not be ranked by rate alone."
$reportLines += ""
$reportLines += "| base_year | risk_group | enrolled | dropouts | dropout_rate | contribution | intervention |"
$reportLines += "|---:|---|---:|---:|---:|---:|---|"
foreach ($row in ($priorityRows | Select-Object -First 25)) {
    $reportLines += "| $($row.base_year) | $($row.risk_group) | $([int]$row.enrolled) | $([int]$row.dropouts) | $($row.dropout_rate)% | $($row.total_dropout_contribution)% | $($row.intervention) |"
}
$reportLines += ""
$reportLines += "## 4. Intervention System"
$reportLines += ""
$reportLines += "- Update early-warning lists at weeks 4, 8, and 12."
$reportLines += "- Assign intensive management when at least two signals are present: weak first-term grades, attendance decline, no counseling contact, housing risk, registration or visa delay."
$reportLines += "- Use student_level_schema.csv for the next phase: pseudonymous student-level joins across academic records, attendance, counseling, dormitory, language readiness, payment, and visa data."
$reportLines += "- Target: keep total dropout rate at or below 3%, and reduce each country-program risk group below 5%."
$reportLines += ""
$reportLines += "## 5. Validation"
$reportLines += ""
$reportLines += "See dropout_validation.csv for country totals, program totals, and base-year alignment checks."
$reportLines | Set-Content -Path (Join-Path $OutputDir "dropout_analysis_report.md") -Encoding UTF8

$cards = ($yearTotals | ForEach-Object {
    "<section class='card'><h2>$($_.base_year)</h2><p class='value'>$($_.dropout_rate)%</p><p>enrolled $([int]$_.enrolled_total), dropouts $([int]$_.dropout_total)</p></section>"
}) -join "`n"
$priorityTableRows = ($priorityRows | Select-Object -First 25 | ForEach-Object {
    "<tr><td>$($_.base_year)</td><td>$($_.risk_group)</td><td>$([int]$_.enrolled)</td><td>$([int]$_.dropouts)</td><td>$($_.dropout_rate)%</td><td>$($_.intervention)</td></tr>"
}) -join "`n"
$html = @"
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <title>Foreign Student Dropout Dashboard</title>
  <style>
    body { margin: 0; font-family: Arial, sans-serif; color: #1f2933; background: #f6f7f9; }
    header { padding: 28px 36px; background: #153243; color: white; }
    main { padding: 28px 36px; }
    .cards { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 16px; margin-bottom: 28px; }
    .card { background: white; border: 1px solid #d8dee4; border-radius: 8px; padding: 18px; }
    .value { font-size: 34px; font-weight: 700; margin: 8px 0; color: #b23a48; }
    table { width: 100%; border-collapse: collapse; background: white; border: 1px solid #d8dee4; }
    th, td { padding: 10px 12px; border-bottom: 1px solid #e6e8eb; text-align: left; font-size: 14px; }
    th { background: #eef2f5; }
  </style>
</head>
<body>
  <header>
    <h1>Foreign Student Dropout 3-Year Analysis</h1>
    <p>Base-year alignment, country-program risk groups, and early intervention priorities</p>
  </header>
  <main>
    <div class="cards">
      $cards
    </div>
    <h2>Priority Groups</h2>
    <table>
      <thead><tr><th>Base year</th><th>Risk group</th><th>Enrolled</th><th>Dropouts</th><th>Rate</th><th>Intervention</th></tr></thead>
      <tbody>
        $priorityTableRows
      </tbody>
    </table>
  </main>
</body>
</html>
"@
$html | Set-Content -Path (Join-Path $OutputDir "dropout_dashboard.html") -Encoding UTF8

Write-Host "Generated outputs in $OutputDir"
Get-ChildItem -LiteralPath $OutputDir | Sort-Object Name | Select-Object Name, Length
