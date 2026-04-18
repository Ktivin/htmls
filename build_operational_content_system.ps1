param(
    [string]$InputPath = "D:\Pet Balance\2\petbalance_content_plan_ua.xlsx",
    [string]$OutputWorkbook = "D:\Pet Balance\2\petbalance_content_system_ua.xlsx",
    [string]$OutputHtml = "D:\Pet Balance\2\petbalance_content_system_ua.html"
)

$ErrorActionPreference = 'Stop'

function Escape-Html {
    param([string]$Text)

    if ($null -eq $Text) {
        return ""
    }

    return [System.Net.WebUtility]::HtmlEncode([string]$Text)
}

function Get-PostTypeKey {
    param([int]$Day)

    $map = @{
        1 = "symptoms-carousel"
        2 = "behavior-explainer"
        3 = "quick-tips"
        4 = "case-story"
        5 = "quick-tips"
        6 = "behavior-explainer"
        7 = "checklist"
        8 = "checklist"
        9 = "myth-fact"
        10 = "symptoms-carousel"
        11 = "behavior-explainer"
        12 = "symptoms-carousel"
        13 = "quick-tips"
        14 = "checklist"
        15 = "behavior-explainer"
        16 = "quick-tips"
        17 = "behavior-explainer"
        18 = "quick-tips"
        19 = "behavior-explainer"
        20 = "symptoms-carousel"
        21 = "quick-tips"
        22 = "quick-tips"
        23 = "case-story"
        24 = "checklist"
        25 = "quick-tips"
        26 = "behavior-explainer"
        27 = "checklist"
        28 = "quick-tips"
        29 = "behavior-explainer"
        30 = "quick-tips"
    }

    return $map[$Day]
}

function Get-PostPoints {
    param([int]$Day)

    $map = @{
        1 = @("Собака млява", "Втрата апетиту", "Блювання або діарея")
        2 = @("Стрес", "Алергія", "Нав'язлива звичка")
        3 = @("Не кричіть на цуценя", "Не карайте за кожну помилку", "Закріплюйте бажану поведінку")
        4 = @("Собака раптово відмовилась від їжі", "Власник звернувся по допомогу одразу", "План дій зменшив ризики та паніку")
        5 = @("Запитайте про головний симптом", "Зберіть відповіді у сторіс", "Переведіть у бот для консультації")
        6 = @("Перезбудження", "Страх або дискомфорт", "Неправильне читання сигналів кішки")
        7 = @("Агресія", "Сильний страх", "Повна відсутність контакту на прогулянці")
        8 = @("Шоколад", "Виноград", "Ксиліт")
        9 = @("Міф: стерилізація завжди шкодить", "Факт: рішення приймають з ветеринаром", "Факт: процедура може знижувати частину ризиків")
        10 = @("Облизування", "Тремтіння", "Уникання контакту")
        11 = @("Надлишок енергії", "Немає навички йти поруч", "Пес поспішає через збудження")
        12 = @("Кішка ховається", "Менше їсть", "Уникає дотику")
        13 = @("Поставте 3 швидкі питання", "Дайте миттєвий результат", "Запропонуйте перейти у бот")
        14 = @("Судоми", "Кровотеча", "Різка апатія")
        15 = @("Оцінка стану після травми", "Поступове навантаження", "Контроль відновлення зі спеціалістом")
        16 = @("Не змішуйте хаотично різні корми", "Не перегодовуйте", "Слідкуйте за реакцією та вагою")
        17 = @("Дивіться на сигнали тіла", "Оцінюйте контекст ситуації", "Поясніть, що робити власнику далі")
        18 = @("Перевіряйте досвід спеціаліста", "Дивіться на пояснення, а не обіцянки", "Обирайте того, хто дає план дій")
        19 = @("Стрес", "Проблеми зі здоров'ям", "Лоток або наповнювач не підходять")
        20 = @("Постійне напруження", "Надмірна реакція на звуки", "Неможливість розслабитись")
        21 = @("Відповідайте коротко й по суті", "Пояснюйте без страшилок", "Ведіть до консультації, якщо потрібна діагностика")
        22 = @("Непослідовність команд", "Завищені очікування", "Покарання замість навчання")
        23 = @("Собака боялась виходити на вулицю", "Знайшли тригер страху", "Поступово повернули спокій")
        24 = @("Різка зміна поведінки", "Симптоми повторюються", "Стан погіршується кілька днів")
        25 = @("Тримайте режим прогулянок", "Додавайте нюхальні паузи", "Завершуйте прогулянку спокійно")
        26 = @("Нудьга вночі", "Збитий режим", "Брак активності ввечері")
        27 = @("Побутова хімія", "Дрібні предмети", "Небезпечні рослини")
        28 = @("Попросіть відповісти одним словом", "Дайте варіанти у сторіс", "Переведіть у бот після реакції")
        29 = @("1 хвилина на заявку", "Короткі питання по симптомах", "Швидкий перехід на консультацію")
        30 = @("Коли не варто чекати", "Чому швидкість відповіді важлива", "Де знайти бот у шапці профілю")
    }

    return $map[$Day]
}

function Get-Cta {
    param([string]$Goal)

    switch ($Goal) {
        "Збереження" { return "Збережіть пост і відкрийте бот у шапці профілю, якщо впізнали симптом" }
        "Охоплення" { return "Надішліть цей пост знайомому власнику тварини й переходьте в бот за консультацією" }
        "Довіра" { return "Напишіть «ДОПОМОГА» у директ або переходьте в бот у шапці профілю" }
        "Залучення" { return "Напишіть у коментарях свою ситуацію й переходьте в бот у шапці профілю" }
        "Ліди" { return "Запишіться на консультацію через бот у шапці профілю" }
        "Продажі" { return "Спробуйте запис через бот у шапці профілю вже зараз" }
        "Конверсія" { return "Коли потрібна допомога швидко, переходьте в бот у шапці профілю" }
        "Експертність" { return "Поставте запитання в боті та отримайте маршрут дій від спеціаліста" }
        default { return "Запишіться на консультацію через бот у шапці профілю" }
    }
}

$postTypes = [ordered]@{
    "symptoms-carousel" = @{
        Name = "Symptoms Carousel"
        Label = "Symptoms Carousel"
        Anchor = "symptoms-carousel"
        UseCase = "Симптоми, сигнали болю, ознаки стресу"
        Structure = @("Слайд 1: назва проблеми", "Слайд 2: симптом 1", "Слайд 3: симптом 2", "Слайд 4: симптом 3", "Слайд 5: CTA")
        Cta = "Збережіть пост і переходьте в бот у шапці профілю"
    }
    "myth-fact" = @{
        Name = "Myth / Fact"
        Label = "Myth / Fact"
        Anchor = "myth-fact"
        UseCase = "Розбір популярних міфів, хибних порад, інтернет-страшилок"
        Structure = @("Кадр 1: провокаційний хук", "Кадр 2: МІФ", "Кадр 3: ФАКТ", "Кадр 4: коротке пояснення", "Кадр 5: CTA")
        Cta = "Надішліть цей розбір знайомому власнику й переходьте в бот"
    }
    "behavior-explainer" = @{
        Name = "Behavior Explainer"
        Label = "Behavior Explainer"
        Anchor = "behavior-explainer"
        UseCase = "Пояснення поведінки, причин, тригерів, логіки дій тварини"
        Structure = @("Хук", "Проблема", "3 причини", "Що робити власнику", "CTA")
        Cta = "Перейдіть у бот і отримайте підказку, що робити далі"
    }
    "checklist" = @{
        Name = "Checklist"
        Label = "Checklist"
        Anchor = "checklist"
        UseCase = "Термінові симптоми, списки ризиків, перевірки перед дією"
        Structure = @("Заголовок", "Пункт 1", "Пункт 2", "Пункт 3", "CTA")
        Cta = "Збережіть чеклист і запишіться через бот, якщо впізнали ситуацію"
    }
    "case-story" = @{
        Name = "Case Story"
        Label = "Case Story"
        Anchor = "case-story"
        UseCase = "Реальні консультації, історії трансформації, довіра"
        Structure = @("Проблема", "Що помітив власник", "Що виявили", "Що допомогло", "CTA")
        Cta = "Напишіть «КЕЙС» у директ або переходьте в бот"
    }
    "quick-tips" = @{
        Name = "Quick Tips"
        Label = "Quick Tips"
        Anchor = "quick-tips"
        UseCase = "Поради, добірки, FAQ, сторіс-інтерактив, легкий експертний контент"
        Structure = @("Хук", "Порада 1", "Порада 2", "Порада 3", "CTA")
        Cta = "Збережіть добірку і переходьте в бот у шапці профілю"
    }
}

function Get-ScriptBlocks {
    param(
        [hashtable]$Type,
        [string]$Topic,
        [string]$Hook,
        [string[]]$Points,
        [string]$Cta
    )

    switch ($Type.Name) {
        "Symptoms Carousel" {
            return @(
                "Слайд 1: $Topic",
                "Слайд 2: $($Points[0])",
                "Слайд 3: $($Points[1])",
                "Слайд 4: $($Points[2])",
                "Слайд 5: $Cta"
            )
        }
        "Myth / Fact" {
            return @(
                "Кадр 1: $Hook",
                "Кадр 2: МІФ — $($Points[0])",
                "Кадр 3: ФАКТ — $($Points[1])",
                "Кадр 4: Пояснення — $($Points[2])",
                "Кадр 5: $Cta"
            )
        }
        "Behavior Explainer" {
            return @(
                "Хук: $Hook",
                "Проблема: $Topic",
                "Причина 1: $($Points[0])",
                "Причина 2: $($Points[1])",
                "Причина 3: $($Points[2])",
                "Що робити: коротко пояснити наступний безпечний крок для власника",
                "CTA: $Cta"
            )
        }
        "Checklist" {
            return @(
                "Заголовок: $Topic",
                "Пункт 1: $($Points[0])",
                "Пункт 2: $($Points[1])",
                "Пункт 3: $($Points[2])",
                "CTA: $Cta"
            )
        }
        "Case Story" {
            return @(
                "Зав'язка: $Hook",
                "Ситуація: $($Points[0])",
                "Що зробив власник: $($Points[1])",
                "Результат або висновок: $($Points[2])",
                "CTA: $Cta"
            )
        }
        default {
            return @(
                "Хук: $Hook",
                "Порада 1: $($Points[0])",
                "Порада 2: $($Points[1])",
                "Порада 3: $($Points[2])",
                "CTA: $Cta"
            )
        }
    }
}

function New-ScriptHtml {
    param(
        [int]$Day,
        [string]$Topic,
        [string]$Idea,
        [string]$Hook,
        [string]$Format,
        [string]$Goal,
        [hashtable]$Type,
        [string[]]$Points,
        [string]$Cta,
        [string]$OutputPath
    )

    $blocks = Get-ScriptBlocks -Type $Type -Topic $Topic -Hook $Hook -Points $Points -Cta $Cta
    $blockHtml = ($blocks | ForEach-Object { "<li>$(Escape-Html $_)</li>" }) -join "`n        "
    $pointHtml = ($Points | ForEach-Object { "<li>$(Escape-Html $_)</li>" }) -join "`n        "

    $caption = "Гачок: $Hook`n`nТема: $Topic.`nКоротко поясніть суть через формат $($Type.Name), дайте 3 конкретні тези й заверште CTA: $Cta"
    $captionHtml = Escape-Html $caption

    $html = @"
<!DOCTYPE html>
<html lang="uk">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Day $Day Script</title>
  <style>
    body { margin: 0; background: #f6efe7; color: #30231d; font-family: "Segoe UI", sans-serif; }
    main { max-width: 920px; margin: 0 auto; padding: 28px 18px 44px; }
    .card { background: #fffaf4; border: 1px solid #ead8c8; border-radius: 24px; padding: 24px; box-shadow: 0 22px 54px rgba(86, 58, 39, 0.10); }
    .eyebrow { color: #c8642f; font-weight: 800; font-size: 12px; text-transform: uppercase; letter-spacing: 0.10em; }
    h1 { margin: 10px 0 8px; font-size: 40px; line-height: 1.0; }
    .meta { color: #735e54; margin-bottom: 18px; }
    .grid { display: grid; gap: 18px; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); margin-top: 20px; }
    .box { background: #fff; border: 1px solid #ead8c8; border-radius: 18px; padding: 18px; }
    h2 { margin: 0 0 10px; font-size: 18px; }
    ul, ol { margin: 0; padding-left: 20px; }
    li { margin-bottom: 8px; line-height: 1.45; }
    pre { white-space: pre-wrap; margin: 0; font-family: inherit; line-height: 1.55; }
  </style>
</head>
<body>
  <main>
    <section class="card">
      <div class="eyebrow">Day $Day • $(Escape-Html $Type.Name)</div>
      <h1>$(Escape-Html $Topic)</h1>
      <div class="meta">Формат: $(Escape-Html $Format) • Ціль: $(Escape-Html $Goal) • Ідея: $(Escape-Html $Idea)</div>

      <div class="grid">
        <div class="box">
          <h2>Сценарна структура</h2>
          <ol>
            $blockHtml
          </ol>
        </div>
        <div class="box">
          <h2>Ключові тези</h2>
          <ul>
            $pointHtml
          </ul>
        </div>
        <div class="box">
          <h2>Hook</h2>
          <pre>$(Escape-Html $Hook)</pre>
        </div>
        <div class="box">
          <h2>CTA</h2>
          <pre>$(Escape-Html $Cta)</pre>
        </div>
        <div class="box" style="grid-column: 1 / -1;">
          <h2>Caption Draft</h2>
          <pre>$captionHtml</pre>
        </div>
      </div>
    </section>
  </main>
</body>
</html>
"@

    Set-Content -LiteralPath $OutputPath -Value $html -Encoding UTF8
}

function New-VisualLibraryHtml {
    param(
        [hashtable]$Types,
        [string]$OutputPath
    )

    $cards = New-Object System.Collections.Generic.List[string]
    foreach ($entry in $Types.GetEnumerator()) {
        $type = $entry.Value
        $structureHtml = ($type.Structure | ForEach-Object { "<li>$(Escape-Html $_)</li>" }) -join "`n          "
        $cards.Add(@"
<section class='card' id='$($type.Anchor)'>
  <div class='eyebrow'>Template</div>
  <h2>$(Escape-Html $type.Name)</h2>
  <p class='use-case'>$(Escape-Html $type.UseCase)</p>
  <ol>
    $structureHtml
  </ol>
  <div class='cta'>Default CTA: $(Escape-Html $type.Cta)</div>
</section>
"@)
    }

    $html = @"
<!DOCTYPE html>
<html lang="uk">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Pet Balance Visual Templates</title>
  <style>
    body { margin: 0; background: linear-gradient(180deg, #f7f0e7, #f1e6db); color: #2d221d; font-family: "Segoe UI", sans-serif; }
    main { max-width: 1100px; margin: 0 auto; padding: 28px 18px 40px; }
    .hero { background: rgba(255, 250, 243, 0.92); border: 1px solid rgba(255,255,255,0.9); border-radius: 28px; padding: 26px; box-shadow: 0 20px 60px rgba(75, 47, 34, 0.12); margin-bottom: 24px; }
    h1 { margin: 8px 0 10px; font-size: 48px; line-height: 1.0; }
    .lead { color: #745f54; max-width: 780px; line-height: 1.6; }
    .eyebrow { color: #cf6731; text-transform: uppercase; font-weight: 800; font-size: 12px; letter-spacing: 0.10em; }
    .grid { display: grid; gap: 18px; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); }
    .card { background: #fffaf4; border: 1px solid #ecd9c8; border-radius: 22px; padding: 20px; box-shadow: 0 16px 40px rgba(75, 47, 34, 0.08); }
    h2 { margin: 8px 0 8px; font-size: 26px; }
    .use-case, .cta { color: #6d584f; line-height: 1.5; }
    ol { padding-left: 20px; margin: 14px 0 0; }
    li { margin-bottom: 8px; line-height: 1.45; }
  </style>
</head>
<body>
  <main>
    <section class="hero">
      <div class="eyebrow">Pet Balance Content System</div>
      <h1>Visual Template Library</h1>
      <p class="lead">Шість базових шаблонів для швидкої збірки контенту: один взгляд на структуру, тип застосування і CTA, щоб команда не збирала кожен пост з нуля.</p>
    </section>
    <section class="grid">
      $($cards -join "`n      ")
    </section>
  </main>
</body>
</html>
"@

    Set-Content -LiteralPath $OutputPath -Value $html -Encoding UTF8
}

if (-not (Test-Path -LiteralPath $InputPath)) {
    throw "Input workbook not found: $InputPath"
}

$baseDir = Split-Path -Parent $OutputWorkbook
$systemDir = Join-Path $baseDir "content_system"
$scriptsDir = Join-Path $systemDir "scripts"
$visualLibraryPath = Join-Path $systemDir "visual_templates.html"

New-Item -ItemType Directory -Path $systemDir -Force | Out-Null
New-Item -ItemType Directory -Path $scriptsDir -Force | Out-Null

Copy-Item -LiteralPath $InputPath -Destination $OutputWorkbook -Force
New-VisualLibraryHtml -Types $postTypes -OutputPath $visualLibraryPath

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $workbook = $excel.Workbooks.Open($OutputWorkbook)
    $sheet = $workbook.Worksheets.Item("Контент план 30 днів")

    $headers = @("Тип поста", "Visual Link", "Script Link", "CTA")
    for ($i = 0; $i -lt $headers.Count; $i++) {
        $sheet.Cells.Item(1, 7 + $i).Value2 = $headers[$i]
    }

    for ($row = 2; $row -le 31; $row++) {
        $day = [int]$sheet.Cells.Item($row, 1).Value2
        $topic = [string]$sheet.Cells.Item($row, 2).Text
        $idea = [string]$sheet.Cells.Item($row, 3).Text
        $hook = [string]$sheet.Cells.Item($row, 4).Text
        $format = [string]$sheet.Cells.Item($row, 5).Text
        $goal = [string]$sheet.Cells.Item($row, 6).Text

        $postTypeKey = Get-PostTypeKey -Day $day
        $type = $postTypes[$postTypeKey]
        $points = Get-PostPoints -Day $day
        $cta = Get-Cta -Goal $goal

        $scriptPath = Join-Path $scriptsDir ("day-{0:d2}.html" -f $day)
        New-ScriptHtml -Day $day -Topic $topic -Idea $idea -Hook $hook -Format $format -Goal $goal -Type $type -Points $points -Cta $cta -OutputPath $scriptPath

        $sheet.Cells.Item($row, 7).Value2 = $type.Label
        $sheet.Cells.Item($row, 10).Value2 = $cta

        $visualCell = $sheet.Cells.Item($row, 8)
        $scriptCell = $sheet.Cells.Item($row, 9)

        if ($visualCell.Hyperlinks.Count -gt 0) { $visualCell.Hyperlinks.Delete() }
        if ($scriptCell.Hyperlinks.Count -gt 0) { $scriptCell.Hyperlinks.Delete() }

        [void]$sheet.Hyperlinks.Add($visualCell, $visualLibraryPath, $type.Anchor, "Open template", "Template")
        [void]$sheet.Hyperlinks.Add($scriptCell, $scriptPath, "", "Open script", "Script")
    }

    $librarySheet = $null
    foreach ($ws in $workbook.Worksheets) {
        if ($ws.Name -eq "Post Types Library") {
            $librarySheet = $ws
        }
    }

    if ($librarySheet -eq $null) {
        $librarySheet = $workbook.Worksheets.Add()
        $librarySheet.Name = "Post Types Library"
    }

    $librarySheet.Cells.Clear() | Out-Null
    $librarySheet.Cells.Item(1, 1).Value2 = "Template / Post Type"
    $librarySheet.Cells.Item(1, 2).Value2 = "Use Case"
    $librarySheet.Cells.Item(1, 3).Value2 = "Structure"
    $librarySheet.Cells.Item(1, 4).Value2 = "Default CTA"
    $librarySheet.Cells.Item(1, 5).Value2 = "Visual"

    $libraryRow = 2
    foreach ($entry in $postTypes.GetEnumerator()) {
        $type = $entry.Value
        $librarySheet.Cells.Item($libraryRow, 1).Value2 = $type.Name
        $librarySheet.Cells.Item($libraryRow, 2).Value2 = $type.UseCase
        $librarySheet.Cells.Item($libraryRow, 3).Value2 = ($type.Structure -join " | ")
        $librarySheet.Cells.Item($libraryRow, 4).Value2 = $type.Cta
        [void]$librarySheet.Hyperlinks.Add($librarySheet.Cells.Item($libraryRow, 5), $visualLibraryPath, $type.Anchor, "Open template", "Open")
        $libraryRow++
    }

    $headerRange = $sheet.Range("A1:J1")
    $headerRange.Font.Bold = $true
    $headerRange.Interior.Color = 0xD6E8FF
    $sheet.Range("A1:J31").Borders.LineStyle = 1
    $sheet.Range("A1:J31").EntireColumn.AutoFit() | Out-Null
    $sheet.Range("A1:J31").VerticalAlignment = -4160
    $sheet.Range("A2:A31").Font.Bold = $true
    $sheet.Range("G2:G31").Interior.Color = 0xEAF6E2
    $sheet.Range("J2:J31").Interior.Color = 0xFCE4D6
    $sheet.Activate() | Out-Null
    $excel.ActiveWindow.SplitRow = 1
    $excel.ActiveWindow.FreezePanes = $true

    $libraryHeader = $librarySheet.Range("A1:E1")
    $libraryHeader.Font.Bold = $true
    $libraryHeader.Interior.Color = 0xF7D7C4
    $librarySheet.Range("A1:E7").Borders.LineStyle = 1
    $librarySheet.Range("A1:E7").EntireColumn.AutoFit() | Out-Null

    $workbook.Save()
    & "D:\Pet Balance\2\generate_pretty_table.ps1" -InputPath $OutputWorkbook -OutputPath $OutputHtml
}
finally {
    if ($workbook) {
        $workbook.Close($true)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
    }

    if ($excel) {
        $excel.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }

    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
