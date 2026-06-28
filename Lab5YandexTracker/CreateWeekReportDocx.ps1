$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression.FileSystem

$outPath = Join-Path $PSScriptRoot "Отчет_WEEK_Яндекс_Трекер_Кузнецова_исправленный.docx"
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
$body.Add((TitlePara "по лабораторной работе"))
$body.Add((Para "Тема: Работа с Яндекс Трекером" "Normal" "center"))
$body.Add((Para "Система управления задачами: WEEK" "Normal" "center"))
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
$body.Add((Para "Цель лабораторной работы - изучить возможности системы управления задачами WEEK, создать учебный проект, настроить задачи, исполнителей, сроки и статусы, а также оценить удобство использования системы для планирования и контроля выполнения работ."))

$body.Add((Heading "Оборудование и программное обеспечение" 1))
$body.Add((Bullet "персональный компьютер с доступом к интернету;"))
$body.Add((Bullet "браузер;"))
$body.Add((Bullet "учетная запись для входа в сервис;"))
$body.Add((Bullet "система управления задачами WEEK."))

$body.Add((Heading "Ход выполнения работы" 1))

$body.Add((Heading "1. Вход в систему WEEK" 2))
$body.Add((Para "Для начала работы был открыт сайт сервиса WEEK. После авторизации стал доступен рабочий интерфейс, в котором можно создавать проекты, задачи, настраивать статусы и отслеживать ход выполнения работы."))
$body.Add((ScreenshotBox "1" "Главная страница WEEK или экран входа после авторизации." "Вставь скриншот, где видно, что ты вошла в WEEK. Подойдет главная страница, рабочее пространство или стартовый экран сервиса."))

$body.Add((Heading "2. Создание рабочего пространства или проекта" 2))
$body.Add((Para "В системе был создан учебный проект для выполнения лабораторной работы. Проект используется для хранения задач, контроля сроков и фиксации этапов выполнения."))
$body.Add((Table @(
    @("Поле", "Значение"),
    @("Название проекта", "Лабораторная работа в WEEK"),
    @("Назначение", "Организация и контроль учебных задач"),
    @("Исполнитель", "Кузнецова Вероника Борисовна"),
    @("Группа", "ИСПП-242")
)))
$body.Add((ScreenshotBox "2" "Созданный проект или рабочее пространство." "Вставь скриншот страницы проекта, где видно название проекта или доску задач."))

$body.Add((Heading "3. Создание задач" 2))
$body.Add((Para "В проект были добавлены задачи разного типа. Для каждой задачи были указаны название, описание, приоритет, срок выполнения и ответственный исполнитель. Это позволяет структурировать работу и видеть общий объем задач."))
$body.Add((Table @(
    @("№", "Название задачи", "Приоритет", "Статус"),
    @("1", "Написать функцию суммы двух чисел", "Высокий", "Выполнена"),
    @("2", "Исправить ошибку вывода результата", "Средний", "Выполнена"),
    @("3", "Предложить оптимизацию кода", "Низкий", "Выполнена")
)))
$body.Add((ScreenshotBox "3" "Список созданных задач." "Вставь скриншот доски или списка, где видны все созданные задачи. Лучше, если будут видны названия и статусы."))

$body.Add((Heading "4. Настройка карточки задачи" 2))
$body.Add((Para "После создания задачи была открыта ее карточка. В карточке были заполнены основные поля: описание, исполнитель, срок, приоритет и комментарии. Карточка задачи помогает хранить всю информацию по конкретной работе в одном месте."))
$body.Add((ScreenshotBox "4" "Открытая карточка одной задачи." "Вставь скриншот карточки задачи. На нем должны быть видны название задачи, описание, исполнитель, срок или приоритет."))

$body.Add((Heading "5. Управление статусами" 2))
$body.Add((Para "Для контроля выполнения задачи были переведены по этапам: создана, в работе, выполнена и закрыта. Изменение статусов позволяет видеть, на каком этапе находится каждая задача, и быстрее оценивать состояние проекта."))
$body.Add((Table @(
    @("Этап", "Статус", "Действие"),
    @("1", "Создана", "Задача добавлена в проект"),
    @("2", "В работе", "Начато выполнение задачи"),
    @("3", "Выполнена", "Работа завершена"),
    @("4", "Закрыта", "Результат проверен")
)))
$body.Add((ScreenshotBox "5" "Доска задач со статусами." "Вставь скриншот доски WEEK, где видно несколько колонок или статусов задач."))

$body.Add((Heading "6. Комментарии и история работы" 2))
$body.Add((Para "В карточки задач были добавлены комментарии о ходе выполнения. Комментарии помогают фиксировать изменения, пояснять выполненные действия и сохранять историю обсуждения задачи."))
$body.Add((Bullet "Задача создана и назначена исполнителю."))
$body.Add((Bullet "Начата работа над реализацией."))
$body.Add((Bullet "Ошибка воспроизведена и исправлена."))
$body.Add((Bullet "Результат проверен, задача завершена."))
$body.Add((ScreenshotBox "6" "Комментарии в карточке задачи." "Вставь скриншот нижней части карточки задачи, где видны комментарии или история изменений."))

$body.Add((Heading "7. Просмотр результатов и отчетности" 2))
$body.Add((Para "После выполнения задач был просмотрен общий результат проекта. По списку задач видно, какие работы были завершены, какие сроки установлены и какие статусы назначены. Это помогает анализировать эффективность выполнения работы."))
$body.Add((ScreenshotBox "7" "Итоговый вид проекта или отчет по задачам." "Вставь скриншот, где видно завершенные задачи, общий список задач или аналитику/отчет WEEK, если такой раздел есть."))

$body.Add((Heading "Выводы по выполненным шагам" 1))
$body.Add((Para "В ходе работы были изучены основные действия в системе WEEK: вход в сервис, создание проекта, добавление задач, настройка параметров задач, изменение статусов и использование комментариев. Система позволяет удобно организовать учебный проект и контролировать ход выполнения работ."))

$body.Add((Heading "Заключение" 1))
$body.Add((Para "В результате выполнения лабораторной работы была создана структура проекта в WEEK и настроен набор учебных задач. Полученные результаты показывают, что система удобна для планирования, распределения ответственности и отслеживания выполнения задач. Наличие статусов, сроков, приоритетов и комментариев делает работу более прозрачной и помогает вовремя замечать задержки."))
$body.Add((Para "Для улучшения системы можно предложить добавить больше готовых шаблонов учебных проектов, сделать подсказки для новых пользователей более заметными, упростить настройку отчетов и добавить быстрый режим экспорта списка задач в таблицу. Эти улучшения позволили бы быстрее начинать работу и удобнее готовить отчетные материалы."))

$body.Add((Heading "Список скриншотов для вставки" 1))
$body.Add((Table @(
    @("№", "Куда вставить", "Что должно быть на скриншоте"),
    @("1", "После раздела 1", "Главная страница WEEK или экран после входа"),
    @("2", "После раздела 2", "Созданный проект или рабочее пространство"),
    @("3", "После раздела 3", "Список всех созданных задач"),
    @("4", "После раздела 4", "Открытая карточка задачи с полями"),
    @("5", "После раздела 5", "Доска со статусами задач"),
    @("6", "После раздела 6", "Комментарии или история изменений"),
    @("7", "После раздела 7", "Итоговый список, отчет или выполненные задачи")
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
