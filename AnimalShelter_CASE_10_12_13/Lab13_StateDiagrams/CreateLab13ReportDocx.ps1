$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression.FileSystem

$outPath = Join-Path $PSScriptRoot "Отчет_ЛР13_StateDiagrams_Приют_Кузнецова.docx"
$tmpRoot = Join-Path $PSScriptRoot "WeekReportDocxTemp"

if (Test-Path -LiteralPath $tmpRoot) {
    Remove-Item -LiteralPath $tmpRoot -Recurse -Force
}

New-Item -ItemType Directory -Force -Path (Join-Path $tmpRoot "_rels") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tmpRoot "word") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tmpRoot "word\_rels") | Out-Null

function XmlEscape([string]$text) {
    return [System.Security.SecurityElement]::Escape($text)
}

function RunText([string]$text, [string]$style = "") {
    $escaped = XmlEscape $text
    if ($style -eq "bold") {
        return "<w:r><w:rPr><w:b/></w:rPr><w:t xml:space=`"preserve`">$escaped</w:t></w:r>"
    }
    if ($style -eq "italic") {
        return "<w:r><w:rPr><w:i/></w:rPr><w:t xml:space=`"preserve`">$escaped</w:t></w:r>"
    }
    return "<w:r><w:t xml:space=`"preserve`">$escaped</w:t></w:r>"
}

function Para([string]$text, [string]$style = "Normal", [string]$align = "") {
    $pPr = ""
    if ($style -ne "Normal" -or $align -ne "") {
        $pPr = "<w:pPr>"
        if ($style -ne "Normal") { $pPr += "<w:pStyle w:val=`"$style`"/>" }
        if ($align -ne "") { $pPr += "<w:jc w:val=`"$align`"/>" }
        $pPr += "</w:pPr>"
    }
    return "<w:p>$pPr$(RunText $text)</w:p>"
}

function TitlePara([string]$text) {
    return "<w:p><w:pPr><w:jc w:val=`"center`"/><w:spacing w:after=`"160`"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val=`"32`"/></w:rPr><w:t xml:space=`"preserve`">$(XmlEscape $text)</w:t></w:r></w:p>"
}

function Heading([string]$text, [int]$level = 1) {
    $style = if ($level -eq 1) { "Heading1" } else { "Heading2" }
    return Para $text $style
}

function PageBreak() {
    return "<w:p><w:r><w:br w:type=`"page`"/></w:r></w:p>"
}

function ScreenshotBox([string]$number, [string]$caption, [string]$note) {
    $text = "[МЕСТО ДЛЯ СКРИНШОТА $number] $caption"
    $escapedText = XmlEscape $text
    $escapedNote = XmlEscape "Сноска: $note"
    return @"
<w:p>
  <w:pPr><w:spacing w:before="120" w:after="60"/></w:pPr>
  <w:r>
    <w:rPr><w:b/><w:color w:val="2F7D4A"/><w:shd w:fill="EAF4EC"/></w:rPr>
    <w:t xml:space="preserve">$escapedText</w:t>
  </w:r>
</w:p>
<w:p>
  <w:pPr><w:spacing w:after="120"/></w:pPr>
  <w:r>
    <w:rPr><w:i/><w:color w:val="666666"/></w:rPr>
    <w:t xml:space="preserve">$escapedNote</w:t>
  </w:r>
</w:p>
"@
}

function Bullet([string]$text) {
    return "<w:p><w:pPr><w:pStyle w:val=`"ListParagraph`"/><w:ind w:left=`"720`" w:hanging=`"360`"/></w:pPr><w:r><w:t xml:space=`"preserve`">- $(XmlEscape $text)</w:t></w:r></w:p>"
}

function Table([string[][]]$rows) {
    $xml = "<w:tbl><w:tblPr><w:tblStyle w:val=`"TableGrid`"/><w:tblW w:w=`"0`" w:type=`"auto`"/></w:tblPr>"
    foreach ($row in $rows) {
        $xml += "<w:tr>"
        foreach ($cell in $row) {
            $xml += "<w:tc><w:tcPr><w:tcW w:w=`"2400`" w:type=`"dxa`"/></w:tcPr><w:p><w:r><w:t xml:space=`"preserve`">$(XmlEscape $cell)</w:t></w:r></w:p></w:tc>"
        }
        $xml += "</w:tr>"
    }
    $xml += "</w:tbl>"
    return $xml
}

$body = New-Object System.Collections.Generic.List[string]

$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((TitlePara "ОТЧЕТ"))
$body.Add((TitlePara "по лабораторной работе №13"))
$body.Add((Para "Тема: диаграммы состояний" "Normal" "center"))
$body.Add((Para "Предметная область: информационная система приюта для животных" "Normal" "center"))
$body.Add((Para "Объекты: животное и заявка на усыновление" "Normal" "center"))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para "Выполнила: студентка группы ИСПП-242" "Normal" "right"))
$body.Add((Para "Кузнецова Вероника Борисовна" "Normal" "right"))
$body.Add((Para "Проверила: Гороховская Н.А." "Normal" "right"))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para "Улан-Удэ, 2026" "Normal" "center"))
$body.Add((PageBreak))

$body.Add((Heading "Цель работы" 1))
$body.Add((Para "Цель лабораторной работы - изучить диаграммы состояний UML и применить их для описания жизненного цикла объектов информационной системы приюта для животных."))

$body.Add((Heading "Задание" 1))
$body.Add((Para "Необходимо выбрать объекты системы, определить их возможные состояния, описать события переходов между состояниями и построить диаграммы состояний для предметной области «приют для животных»."))

$body.Add((Heading "Оборудование и программное обеспечение" 1))
$body.Add((Bullet "персональный компьютер;"))
$body.Add((Bullet "операционная система Windows;"))
$body.Add((Bullet "браузер;"))
$body.Add((Bullet "персональный компьютер;"))
$body.Add((Bullet "Visual Studio Code;"))
$body.Add((Bullet "расширение PlantUML;"))
$body.Add((Bullet "Java Runtime для отображения PlantUML;"))
$body.Add((Bullet "файл animal_state_diagram.puml;"))
$body.Add((Bullet "файл application_state_diagram.puml."))

$body.Add((Heading "Теоретические сведения" 1))
$body.Add((Para "Диаграмма состояний UML описывает возможные состояния объекта и переходы между ними при наступлении событий. Такая диаграмма удобна для объектов, состояние которых меняется в процессе работы системы."))
$body.Add((Para "Основными элементами диаграммы состояний являются начальное состояние, конечное состояние, обычные состояния и переходы. Переходы подписываются событиями, которые вызывают смену состояния объекта."))

$body.Add((Heading "Ход выполнения работы" 1))

$body.Add((Heading "1. Выбор объектов для моделирования" 2))
$body.Add((Para "Для построения диаграмм состояний выбраны два класса: «Животное» и «Заявка на усыновление». Эти объекты выбраны потому, что их состояние меняется в процессе работы системы и влияет на доступные действия пользователей."))
$body.Add((Table @(
    @("Параметр", "Описание"),
    @("Объект 1", "Животное"),
    @("Объект 2", "Заявка на усыновление"),
    @("Причина выбора", "Состояния объектов меняются во время работы системы"),
    @("Результат", "Построены две диаграммы состояний")
)))
$body.Add((ScreenshotBox "1" "Выбор объектов для моделирования." "Вставь скриншот раздела отчета, где указаны объекты «Животное» и «Заявка на усыновление»."))

$body.Add((Heading "2. Определение состояний объекта «Животное»" 2))
$body.Add((Para "Объект «Животное» проходит несколько состояний: регистрация в системе, карантин, лечение, доступность для усыновления, резервирование, усыновление и архив. Эти состояния отражают жизненный цикл животного в приюте."))
$body.Add((Table @(
    @("Состояние", "Описание"),
    @("Зарегистрировано", "Животное добавлено в систему"),
    @("Карантин", "Животное проходит первичное наблюдение"),
    @("Лечение", "Проводится лечение"),
    @("Доступно для усыновления", "Животное видно в каталоге"),
    @("Зарезервировано", "По животному одобрена заявка"),
    @("Усыновлено", "Животное передано владельцу"),
    @("Архив", "Карточка закрыта")
)))
$body.Add((ScreenshotBox "2" "Состояния животного." "Вставь скриншот таблицы состояний животного или фрагмента кода animal_state_diagram.puml."))

$body.Add((Heading "3. Построение диаграммы состояний животного" 2))
$body.Add((Para "Диаграмма состояний объекта «Животное» подготовлена в файле animal_state_diagram.puml. Она показывает переходы от регистрации животного до архивации карточки."))
$body.Add((Table @(
    @("Переход", "Событие"),
    @("Зарегистрировано -> Карантин", "первичный осмотр"),
    @("Карантин -> Лечение", "выявлены заболевания"),
    @("Карантин -> Доступно", "животное здорово"),
    @("Лечение -> Доступно", "лечение завершено"),
    @("Доступно -> Зарезервировано", "заявка одобрена"),
    @("Зарезервировано -> Усыновлено", "договор подписан")
)))
$body.Add((ScreenshotBox "3" "Диаграмма состояний животного." "Вставь скриншот кода animal_state_diagram.puml или готовой диаграммы в PlantUML Preview."))

$body.Add((Heading "4. Определение состояний объекта «Заявка на усыновление»" 2))
$body.Add((Para "Объект «Заявка на усыновление» отражает административный процесс обработки анкеты. Заявка может быть создана, проверена, отправлена на уточнение, одобрена, отклонена, отменена или закрыта."))
$body.Add((ScreenshotBox "4" "Состояния заявки на усыновление." "Вставь скриншот таблицы состояний заявки или фрагмента кода application_state_diagram.puml."))

$body.Add((Heading "5. Построение диаграммы состояний заявки" 2))
$body.Add((Para "Диаграмма состояний заявки подготовлена в файле application_state_diagram.puml. Она показывает движение заявки от отправки анкеты до закрытия процесса обработки."))
$body.Add((Table @(
    @("Переход", "Событие"),
    @("Создана -> На проверке", "сотрудник открыл заявку"),
    @("На проверке -> Требует уточнения", "данных недостаточно"),
    @("На проверке -> Встреча назначена", "анкета одобрена"),
    @("На проверке -> Отклонена", "отказ по анкете"),
    @("Встреча назначена -> Встреча проведена", "встреча состоялась"),
    @("Одобрена -> Закрыта", "животное передано")
)))
$body.Add((ScreenshotBox "5" "Диаграмма состояний заявки." "Вставь скриншот готовой диаграммы заявки в PlantUML Preview."))

$body.Add((Heading "6. Характеристика поведения объектов" 2))
$body.Add((Para "Объект «Животное» меняет состояние в зависимости от медицинских процедур и результата усыновления. Пока животное находится в карантине или на лечении, оно не должно отображаться как доступное для усыновления. Объект «Заявка на усыновление» отражает процесс обработки анкеты сотрудником приюта."))
$body.Add((Table @(
    @("Объект", "Особенность поведения"),
    @("Животное", "После лечения может стать доступным для усыновления"),
    @("Животное", "После подписания договора переходит в состояние усыновлено"),
    @("Заявка", "Может быть одобрена, отклонена или отменена"),
    @("Заявка", "После закрытия больше не изменяется")
)))
$body.Add((ScreenshotBox "6" "Сравнение жизненных циклов объектов." "Вставь скриншот двух диаграмм рядом или раздела отчета с характеристикой поведения объектов."))

$body.Add((Heading "7. Проверка и сохранение результата" 2))
$body.Add((Para "После построения диаграмм была проверена логика переходов, наличие начального и конечного состояния, а также корректность подписей событий. Диаграммы сохранены в файлах animal_state_diagram.puml и application_state_diagram.puml."))
$body.Add((ScreenshotBox "7" "Файлы диаграмм в проекте." "Вставь скриншот папки Lab13_StateDiagrams или VS Code, где видны оба puml-файла и отчет."))

$body.Add((Heading "Выводы по выполненным шагам" 1))
$body.Add((Para "В ходе выполнения лабораторной работы были выбраны два класса информационной системы приюта: «Животное» и «Заявка на усыновление». Для каждого класса были определены состояния и события переходов."))

$body.Add((Heading "Заключение" 1))
$body.Add((Para "В результате работы были построены диаграммы состояний, которые показывают жизненный цикл животного в приюте и процесс обработки заявки на усыновление. Такие диаграммы помогают понять, какие действия доступны на каждом этапе и какие события переводят объект в новое состояние."))
$body.Add((Para "Для улучшения модели можно добавить дополнительные состояния, например «На передержке», «Ожидает вакцинации», «Договор подготовлен» и «Ожидает подписи». Также можно добавить условные переходы и действия, выполняемые при входе в состояние."))

$body.Add((Heading "Список скриншотов для вставки" 1))
$body.Add((Table @(
    @("№", "Куда вставить", "Что должно быть на скриншоте"),
    @("1", "После раздела 1", "Выбор объектов для моделирования"),
    @("2", "После раздела 2", "Состояния объекта «Животное»"),
    @("3", "После раздела 3", "Диаграмма состояний животного"),
    @("4", "После раздела 4", "Состояния заявки на усыновление"),
    @("5", "После раздела 5", "Диаграмма состояний заявки"),
    @("6", "После раздела 6", "Сравнение жизненных циклов объектов"),
    @("7", "После раздела 7", "Файлы диаграмм в папке проекта")
)))

$documentXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    $($body -join "`n")
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>
"@

$stylesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="28"/><w:lang w:val="ru-RU"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:spacing w:before="240" w:after="120"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="32"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:spacing w:before="180" w:after="100"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="28"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="ListParagraph">
    <w:name w:val="List Paragraph"/>
    <w:basedOn w:val="Normal"/>
    <w:qFormat/>
  </w:style>
  <w:style w:type="table" w:styleId="TableGrid">
    <w:name w:val="Table Grid"/>
    <w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr>
  </w:style>
</w:styles>
"@

$contentTypesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>
"@

$relsXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"@

$docRelsXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
"@

[System.IO.File]::WriteAllText((Join-Path $tmpRoot "[Content_Types].xml"), $contentTypesXml, [System.Text.UTF8Encoding]::new($false))
[System.IO.File]::WriteAllText((Join-Path $tmpRoot "_rels\.rels"), $relsXml, [System.Text.UTF8Encoding]::new($false))
[System.IO.File]::WriteAllText((Join-Path $tmpRoot "word\document.xml"), $documentXml, [System.Text.UTF8Encoding]::new($false))
[System.IO.File]::WriteAllText((Join-Path $tmpRoot "word\styles.xml"), $stylesXml, [System.Text.UTF8Encoding]::new($false))
[System.IO.File]::WriteAllText((Join-Path $tmpRoot "word\_rels\document.xml.rels"), $docRelsXml, [System.Text.UTF8Encoding]::new($false))

if (Test-Path -LiteralPath $outPath) {
    Remove-Item -LiteralPath $outPath -Force
}

[System.IO.Compression.ZipFile]::CreateFromDirectory($tmpRoot, $outPath)
Remove-Item -LiteralPath $tmpRoot -Recurse -Force

Write-Output $outPath
