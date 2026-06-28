$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression.FileSystem

$outPath = Join-Path $PSScriptRoot "Отчет_ЛР12_Interaction_Приют_Кузнецова.docx"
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
$body.Add((TitlePara "по лабораторной работе №12"))
$body.Add((Para "Тема: диаграммы взаимодействия" "Normal" "center"))
$body.Add((Para "Предметная область: информационная система приюта для животных" "Normal" "center"))
$body.Add((Para "Сценарий: подача заявки на усыновление животного" "Normal" "center"))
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
$body.Add((Para "Цель лабораторной работы - изучить диаграммы взаимодействия UML и применить их для проектирования поведения информационной системы приюта для животных."))

$body.Add((Heading "Задание" 1))
$body.Add((Para "Необходимо выбрать один вариант использования, определить объекты, участвующие в сценарии, построить диаграмму последовательности и кооперативную диаграмму, а также сравнить их назначение и удобство применения."))

$body.Add((Heading "Оборудование и программное обеспечение" 1))
$body.Add((Bullet "персональный компьютер;"))
$body.Add((Bullet "операционная система Windows;"))
$body.Add((Bullet "браузер;"))
$body.Add((Bullet "персональный компьютер;"))
$body.Add((Bullet "Visual Studio Code;"))
$body.Add((Bullet "расширение PlantUML;"))
$body.Add((Bullet "Java Runtime для отображения PlantUML;"))
$body.Add((Bullet "файл sequence_adoption_application.puml;"))
$body.Add((Bullet "файл collaboration_adoption_application.puml."))

$body.Add((Heading "Теоретические сведения" 1))
$body.Add((Para "Диаграммы взаимодействия UML описывают обмен сообщениями между объектами системы при выполнении конкретного сценария. Они помогают понять, какие объекты участвуют в процессе и в каком порядке они обмениваются сообщениями."))
$body.Add((Para "К основным видам диаграмм взаимодействия относятся диаграмма последовательности и кооперативная диаграмма. Диаграмма последовательности делает акцент на времени и порядке сообщений, а кооперативная диаграмма показывает связи между объектами и номера сообщений."))

$body.Add((Heading "Ход выполнения работы" 1))

$body.Add((Heading "1. Выбор варианта использования" 2))
$body.Add((Para "Для построения диаграмм взаимодействия выбран вариант использования «Подать заявку на усыновление животного». Этот сценарий является важным для системы приюта, потому что связывает потенциального усыновителя, каталог животных, базу заявок и сотрудника приюта."))
$body.Add((Table @(
    @("Параметр", "Описание"),
    @("Вариант использования", "Подать заявку на усыновление животного"),
    @("Основной актор", "Потенциальный усыновитель"),
    @("Результат", "Заявка сохранена и передана сотруднику"),
    @("Альтернативный результат", "Отказ, если животное недоступно")
)))
$body.Add((ScreenshotBox "1" "Выбранный вариант использования." "Вставь скриншот раздела отчета или use case-диаграммы, где видно вариант «Подать заявку на усыновление»."))

$body.Add((Heading "2. Определение участников взаимодействия" 2))
$body.Add((Para "Для выбранного сценария были выделены объекты, которые участвуют в обмене сообщениями: потенциальный усыновитель, веб-интерфейс, сервис заявок, база данных животных, база данных заявок, сервис уведомлений и сотрудник приюта."))
$body.Add((Table @(
    @("Объект", "Назначение"),
    @("Потенциальный усыновитель", "Выбирает животное и заполняет анкету"),
    @("Веб-интерфейс", "Принимает действия пользователя"),
    @("Сервис заявок", "Проверяет данные и создает заявку"),
    @("БД животных", "Хранит карточки животных и статусы"),
    @("БД заявок", "Хранит заявки на усыновление"),
    @("Сервис уведомлений", "Отправляет уведомление сотруднику"),
    @("Сотрудник приюта", "Получает и проверяет заявку")
)))
$body.Add((ScreenshotBox "2" "Участники взаимодействия." "Вставь скриншот таблицы участников или начало PlantUML-кода, где объявлены actor, boundary, control и database."))

$body.Add((Heading "3. Описание основного сценария" 2))
$body.Add((Para "Основной сценарий начинается с выбора животного в каталоге. После открытия карточки пользователь заполняет анкету усыновителя. Сервис заявок проверяет доступность животного, сохраняет заявку и отправляет уведомление сотруднику приюта."))
$body.Add((Table @(
    @("Шаг", "Действие"),
    @("1", "Усыновитель выбирает животное"),
    @("2", "Система показывает карточку животного"),
    @("3", "Усыновитель заполняет анкету"),
    @("4", "Сервис проверяет доступность животного"),
    @("5", "Заявка сохраняется в базе"),
    @("6", "Сотрудник получает уведомление")
)))
$body.Add((ScreenshotBox "3" "Основной сценарий взаимодействия." "Вставь скриншот текста сценария или фрагмента диаграммы, где видны первые сообщения между объектами."))

$body.Add((Heading "4. Построение диаграммы последовательности" 2))
$body.Add((Para "Диаграмма последовательности была подготовлена в файле sequence_adoption_application.puml. Она показывает порядок сообщений во времени: выбор животного, получение карточки, заполнение анкеты, создание заявки, проверку доступности и уведомление сотрудника."))
$body.Add((ScreenshotBox "4" "Код диаграммы последовательности." "Вставь скриншот файла sequence_adoption_application.puml в VS Code, где видны участники и сообщения."))

$body.Add((Heading "5. Альтернативная ветвь сценария" 2))
$body.Add((Para "В диаграмме последовательности используется блок alt. Если животное доступно, заявка сохраняется и пользователь получает номер заявки. Если животное уже зарезервировано или усыновлено, система отказывает в создании заявки и показывает сообщение о недоступности."))
$body.Add((Table @(
    @("Условие", "Результат"),
    @("Животное доступно", "Заявка сохраняется, сотрудник получает уведомление"),
    @("Животное недоступно", "Заявка не создается, пользователь видит отказ")
)))
$body.Add((ScreenshotBox "5" "Готовая диаграмма последовательности." "Вставь скриншот отрисованной sequence-диаграммы в PlantUML Preview. Желательно, чтобы был виден блок alt."))

$body.Add((Heading "6. Построение кооперативной диаграммы" 2))
$body.Add((Para "Кооперативная диаграмма была подготовлена в файле collaboration_adoption_application.puml. Она показывает те же объекты, но делает акцент не на вертикальной временной шкале, а на связях между объектами и номерах сообщений."))
$body.Add((Table @(
    @("Сообщение", "Смысл"),
    @("1", "Пользователь выбирает животное"),
    @("2", "Пользователь заполняет анкету"),
    @("2.1", "Интерфейс передает заявку сервису"),
    @("2.3", "Сервис сохраняет заявку"),
    @("2.5", "Сервис уведомляет сотрудника")
)))
$body.Add((ScreenshotBox "6" "Кооперативная диаграмма." "Вставь скриншот файла collaboration_adoption_application.puml или готовой кооперативной диаграммы."))

$body.Add((Heading "7. Проверка и сохранение результата" 2))
$body.Add((Para "После построения диаграмм была проверена логика сообщений, наличие альтернативной ветви и соответствие выбранному варианту использования. Диаграммы сохранены в файлах sequence_adoption_application.puml и collaboration_adoption_application.puml."))
$body.Add((ScreenshotBox "7" "Файлы диаграмм в проекте." "Вставь скриншот папки Lab12_Interaction или VS Code, где видны оба puml-файла и отчет."))

$body.Add((Heading "Выводы по выполненным шагам" 1))
$body.Add((Para "В ходе выполнения лабораторной работы был выбран сценарий подачи заявки на усыновление животного. Для него были определены участники взаимодействия, построена диаграмма последовательности и кооперативная диаграмма."))

$body.Add((Heading "Заключение" 1))
$body.Add((Para "В результате работы была получена модель поведения системы при создании заявки на усыновление. Диаграмма последовательности наглядно показывает порядок сообщений во времени, а кооперативная диаграмма помогает увидеть связи между объектами."))
$body.Add((Para "Для улучшения модели можно добавить сценарии редактирования заявки, отмены заявки пользователем, назначения встречи с животным и проверки анкеты сотрудником приюта. Также можно расширить альтернативные ветви обработки ошибок."))

$body.Add((Heading "Список скриншотов для вставки" 1))
$body.Add((Table @(
    @("№", "Куда вставить", "Что должно быть на скриншоте"),
    @("1", "После раздела 1", "Выбранный вариант использования"),
    @("2", "После раздела 2", "Участники взаимодействия"),
    @("3", "После раздела 3", "Основной сценарий или первые сообщения"),
    @("4", "После раздела 4", "Код sequence_adoption_application.puml"),
    @("5", "После раздела 5", "Готовая диаграмма последовательности"),
    @("6", "После раздела 6", "Кооперативная диаграмма или ее код"),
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
