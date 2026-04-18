param(
    [string]$InputPath = "D:\Pet Balance\2\petbalance_content_plan_ua.xlsx",
    [string]$OutputPath = "D:\Pet Balance\2\petbalance_content_plan_ua_pretty_table.html"
)

$ErrorActionPreference = 'Stop'

function Escape-Html {
    param([string]$Text)

    if ($null -eq $Text) {
        return ""
    }

    return [System.Net.WebUtility]::HtmlEncode([string]$Text)
}

function Get-CellLink {
    param($Cell)

    try {
        if ($Cell.Hyperlinks.Count -gt 0) {
            $hyperlink = $Cell.Hyperlinks.Item(1)
            $address = [string]$hyperlink.Address
            $subAddress = [string]$hyperlink.SubAddress

            if (-not [string]::IsNullOrWhiteSpace($address) -and -not [string]::IsNullOrWhiteSpace($subAddress)) {
                return "$address#$subAddress"
            }

            if (-not [string]::IsNullOrWhiteSpace($address)) {
                return $address
            }

            if (-not [string]::IsNullOrWhiteSpace($subAddress)) {
                return "#$subAddress"
            }
        }
    }
    catch {
        return $null
    }

    return $null
}

if (-not (Test-Path -LiteralPath $InputPath)) {
    throw "Input file not found: $InputPath"
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $workbook = $excel.Workbooks.Open($InputPath)
    $sheetBlocks = New-Object System.Collections.Generic.List[string]
    $sheetCards = New-Object System.Collections.Generic.List[string]

    foreach ($worksheet in $workbook.Worksheets) {
        $usedRange = $worksheet.UsedRange
        $rowCount = [int]$usedRange.Rows.Count
        $colCount = [int]$usedRange.Columns.Count

        if ($rowCount -lt 1 -or $colCount -lt 1) {
            continue
        }

        $sheetName = Escape-Html $worksheet.Name
        $headers = @()
        for ($col = 1; $col -le $colCount; $col++) {
            $headers += (Escape-Html $usedRange.Cells.Item(1, $col).Text)
        }

        $tableRows = New-Object System.Collections.Generic.List[string]
        for ($row = 2; $row -le $rowCount; $row++) {
            $cells = New-Object System.Collections.Generic.List[string]
            for ($col = 1; $col -le $colCount; $col++) {
                $cell = $usedRange.Cells.Item($row, $col)
                $cellText = Escape-Html $cell.Text
                $cellLink = Get-CellLink $cell

                if (-not [string]::IsNullOrWhiteSpace($cellLink)) {
                    $safeLink = Escape-Html $cellLink
                    $cellText = "<a class='table-link' href='$safeLink'>$cellText</a>"
                }

                if ($col -eq 1 -and $sheetName -eq 'Контент план 30 днів') {
                    $cells.Add("<td class='cell-day'>$cellText</td>")
                } else {
                    $cells.Add("<td>$cellText</td>")
                }
            }
            $tableRows.Add("<tr>$($cells -join '')</tr>")
        }

        $headerHtml = ($headers | ForEach-Object { "<th>$_</th>" }) -join ''
        $sheetCards.Add(@"
<article class='sheet-card'>
  <div class='sheet-card__meta'>Лист</div>
  <h2>$sheetName</h2>
  <div class='sheet-card__stats'>$rowCount рядків • $colCount колонок</div>
  <div class='table-wrap'>
    <table>
      <thead>
        <tr>$headerHtml</tr>
      </thead>
      <tbody>
        $($tableRows -join "`n        ")
      </tbody>
    </table>
  </div>
</article>
"@)
    }

    $summaryBlocks = $sheetCards -join "`n"
    $html = @"
<!DOCTYPE html>
<html lang="uk">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Pet Balance Content Plan</title>
  <style>
    :root {
      --bg: #f5efe6;
      --paper: rgba(255, 252, 246, 0.92);
      --paper-strong: #fffaf2;
      --text: #2f241f;
      --muted: #77635a;
      --line: rgba(122, 93, 73, 0.16);
      --accent: #d96f32;
      --accent-soft: rgba(217, 111, 50, 0.14);
      --accent-2: #3f7d6b;
      --shadow: 0 24px 70px rgba(78, 52, 38, 0.12);
      --radius-lg: 28px;
      --radius-md: 18px;
      --radius-sm: 12px;
    }

    * {
      box-sizing: border-box;
    }

    html, body {
      margin: 0;
      padding: 0;
      background:
        radial-gradient(circle at top left, rgba(217, 111, 50, 0.20), transparent 28%),
        radial-gradient(circle at top right, rgba(63, 125, 107, 0.20), transparent 22%),
        linear-gradient(180deg, #f7f1e7 0%, #f2ebdf 100%);
      color: var(--text);
      font-family: "Segoe UI", "Trebuchet MS", sans-serif;
    }

    body {
      padding: 40px 24px 56px;
    }

    .page {
      max-width: 1400px;
      margin: 0 auto;
    }

    .hero {
      background: linear-gradient(135deg, rgba(255,255,255,0.78), rgba(255,248,239,0.96));
      border: 1px solid rgba(255,255,255,0.9);
      box-shadow: var(--shadow);
      border-radius: var(--radius-lg);
      padding: 28px 30px;
      margin-bottom: 24px;
      backdrop-filter: blur(10px);
    }

    .eyebrow {
      display: inline-flex;
      align-items: center;
      gap: 10px;
      padding: 8px 14px;
      border-radius: 999px;
      background: var(--accent-soft);
      color: var(--accent);
      font-size: 13px;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.08em;
    }

    h1 {
      margin: 16px 0 10px;
      font-size: clamp(32px, 5vw, 58px);
      line-height: 0.96;
      letter-spacing: -0.03em;
      max-width: 9ch;
    }

    .lead {
      max-width: 820px;
      margin: 0;
      color: var(--muted);
      font-size: 18px;
      line-height: 1.6;
    }

    .sheets {
      display: grid;
      gap: 22px;
    }

    .sheet-card {
      background: var(--paper);
      border: 1px solid rgba(255,255,255,0.9);
      box-shadow: var(--shadow);
      border-radius: var(--radius-lg);
      padding: 22px;
      overflow: hidden;
      backdrop-filter: blur(8px);
    }

    .sheet-card__meta {
      color: var(--accent);
      font-size: 12px;
      font-weight: 800;
      text-transform: uppercase;
      letter-spacing: 0.12em;
    }

    .sheet-card h2 {
      margin: 10px 0 6px;
      font-size: clamp(22px, 3vw, 34px);
      line-height: 1.05;
    }

    .sheet-card__stats {
      color: var(--muted);
      margin-bottom: 18px;
      font-size: 14px;
    }

    .table-wrap {
      overflow-x: auto;
      border-radius: var(--radius-md);
      border: 1px solid var(--line);
      background: var(--paper-strong);
    }

    table {
      width: 100%;
      border-collapse: separate;
      border-spacing: 0;
      min-width: 760px;
    }

    thead th {
      position: sticky;
      top: 0;
      z-index: 1;
      background: linear-gradient(180deg, #fff2e6, #ffe9d6);
      color: #6d3b1e;
      text-align: left;
      font-size: 13px;
      font-weight: 800;
      letter-spacing: 0.03em;
      text-transform: uppercase;
      padding: 14px 16px;
      border-bottom: 1px solid rgba(217, 111, 50, 0.22);
    }

    tbody td {
      padding: 14px 16px;
      border-bottom: 1px solid var(--line);
      vertical-align: top;
      font-size: 14px;
      line-height: 1.45;
    }

    tbody tr:nth-child(even) td {
      background: rgba(255, 248, 239, 0.72);
    }

    tbody tr:hover td {
      background: rgba(217, 111, 50, 0.08);
    }

    tbody tr:last-child td {
      border-bottom: none;
    }

    .cell-day {
      width: 74px;
      font-weight: 800;
      color: var(--accent-2);
      white-space: nowrap;
    }

    .table-link {
      color: var(--accent-2);
      font-weight: 700;
      text-decoration: none;
      border-bottom: 1px solid rgba(63, 125, 107, 0.35);
    }

    .table-link:hover {
      color: var(--accent);
      border-bottom-color: rgba(217, 111, 50, 0.5);
    }

    @media (max-width: 860px) {
      body {
        padding: 18px 14px 32px;
      }

      .hero,
      .sheet-card {
        padding: 18px;
        border-radius: 22px;
      }

      .lead {
        font-size: 16px;
      }
    }
  </style>
</head>
<body>
  <main class="page">
    <section class="hero">
      <div class="eyebrow">Pet Balance • Excel to HTML</div>
      <h1>Контент-план у зручному вигляді</h1>
      <p class="lead">Охайна локальна HTML-версія книги: окремі блоки по кожному листу, чиста типографіка, адаптивна ширина та зручне читання великих таблиць.</p>
    </section>

    <section class="sheets">
      $summaryBlocks
    </section>
  </main>
</body>
</html>
"@

    Set-Content -LiteralPath $OutputPath -Value $html -Encoding UTF8
}
finally {
    if ($workbook) {
        $workbook.Close($false)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
    }

    if ($excel) {
        $excel.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }

    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
