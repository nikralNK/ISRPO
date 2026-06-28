$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression.FileSystem

$outPath = Join-Path $PSScriptRoot "Отчет_ЛР10_UseCase_Приют_Кузнецова.docx"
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
$body.Add((TitlePara "по лабораторной работе №10"))
$body.Add((Para "Тема: диаграммы вариантов использования" "Normal" "center"))
$body.Add((Para "Предметная область: информационная система приюта для животных" "Normal" "center"))
$body.Add((Para "Тип диаграммы: UML Use Case Diagram" "Normal" "center"))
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
$body.Add((Para "Цель лабораторной работы - изучить назначение диаграмм вариантов использования UML и применить их для постановки функциональных требований к информационной системе приюта для животных."))

$body.Add((Heading "Задание" 1))
$body.Add((Para "Необходимо определить действующих лиц системы, выделить основные варианты использования, описать связи между акторами и функциями, а также построить диаграмму вариантов использования для предметной области «приют для животных»."))

$body.Add((Heading "Оборудование и программное обеспечение" 1))
$body.Add((Bullet "персональный компьютер;"))
$body.Add((Bullet "операционная система Windows;"))
$body.Add((Bullet "браузер;"))
$body.Add((Bullet "персональный компьютер;"))
$body.Add((Bullet "Visual Studio Code;"))
$body.Add((Bullet "расширение PlantUML;"))
$body.Add((Bullet "Java Runtime для отображения PlantUML;"))
$body.Add((Bullet "файл диаграммы use_case_diagram.puml."))

$body.Add((Heading "Теоретические сведения" 1))
$body.Add((Para "Диаграмма вариантов использования UML показывает, какие пользователи или внешние системы взаимодействуют с разрабатываемой системой и какие функции им доступны. Она применяется на этапе анализа требований и помогает понять границы системы."))
$body.Add((Para "Основными элементами диаграммы являются акторы, варианты использования, граница системы и связи. Актор обозначает внешнюю роль, вариант использования описывает функцию системы, а связи показывают участие акторов в выполнении функций."))

$body.Add((Heading "Ход выполнения работы" 1))

$body.Add((Heading "1. Описание моделируемой системы" 2))
$body.Add((Para "Разрабатываемая информационная система предназначена для автоматизации работы приюта для животных. Система хранит сведения о животных, заявках на усыновление, медицинских осмотрах, волонтерах, пожертвованиях и пользователях."))
$body.Add((Table @(
    @("Объект учета", "Назначение"),
    @("Животные", "Хранение карточек питомцев"),
    @("Заявки", "Обработка заявок на усыновление"),
    @("Медицинские карты", "Фиксация осмотров и лечения"),
    @("Волонтеры", "Учет заявок на помощь"),
    @("Пожертвования", "Регистрация финансовой помощи"),
    @("Пользователи", "Разграничение ролей и доступа")
)))
$body.Add((ScreenshotBox "1" "Описание предметной области." "Вставь скриншот документа или рабочего файла, где видно описание системы приюта и ее основных функций."))

$body.Add((Heading "2. Определение действующих лиц" 2))
$body.Add((Para "На основе предметной области были выделены основные действующие лица: посетитель сайта, потенциальный усыновитель, сотрудник приюта, ветеринар, волонтер, администратор и внешняя платежная система."))
$body.Add((Table @(
    @("Действующее лицо", "Роль в системе"),
    @("Посетитель сайта", "Просматривает информацию и может сделать пожертвование"),
    @("Потенциальный усыновитель", "Выбирает животное и подает заявку"),
    @("Сотрудник приюта", "Обрабатывает заявки и ведет учет животных"),
    @("Ветеринар", "Ведет медицинские карты"),
    @("Волонтер", "Подает заявку на помощь"),
    @("Администратор", "Управляет пользователями и отчетами")
)))
$body.Add((ScreenshotBox "2" "Список акторов." "Вставь скриншот таблицы или части диаграммы, где видны действующие лица системы."))

$body.Add((Heading "3. Определение вариантов использования" 2))
$body.Add((Para "Для каждого действующего лица были определены функции системы. Варианты использования отражают действия, которые пользователь выполняет для достижения конкретной цели."))
$body.Add((Table @(
    @("№", "Вариант использования", "Основной участник"),
    @("1", "Просмотреть каталог животных", "Посетитель, усыновитель"),
    @("2", "Подать заявку на усыновление", "Потенциальный усыновитель"),
    @("3", "Проверить анкету усыновителя", "Сотрудник приюта"),
    @("4", "Оформить передачу животного", "Сотрудник приюта"),
    @("5", "Вести медицинскую карту", "Ветеринар"),
    @("6", "Принять пожертвование", "Посетитель, платежная система")
)))
$body.Add((ScreenshotBox "3" "Список вариантов использования." "Вставь скриншот таблицы функций или фрагмента PlantUML-кода с usecase-элементами."))

$body.Add((Heading "4. Построение диаграммы вариантов использования" 2))
$body.Add((Para "Диаграмма была подготовлена в формате PlantUML в файле use_case_diagram.puml. Внутри границы системы размещены варианты использования, а за пределами системы расположены акторы. Связи показывают, какие роли взаимодействуют с конкретными функциями."))
$body.Add((ScreenshotBox "4" "Код PlantUML диаграммы." "Вставь скриншот файла use_case_diagram.puml в VS Code, где видны actor, rectangle и usecase."))

$body.Add((Heading "5. Описание связей на диаграмме" 2))
$body.Add((Para "На диаграмме показаны связи между действующими лицами и вариантами использования. Посетитель может просматривать каталог и делать пожертвования, потенциальный усыновитель может выбирать животное и подавать заявку, сотрудник приюта обрабатывает заявки и оформляет передачу животного, ветеринар ведет медицинские карты, а администратор управляет пользователями и отчетами."))
$body.Add((Table @(
    @("Связь", "Смысл"),
    @("Adopter --> Подать заявку", "Усыновитель отправляет анкету"),
    @("Staff --> Проверить анкету", "Сотрудник рассматривает заявку"),
    @("Vet --> Вести медицинскую карту", "Ветеринар фиксирует лечение"),
    @("Admin --> Управлять пользователями", "Администратор назначает роли"),
    @("Payment --> Принять пожертвование", "Платежная система обрабатывает оплату")
)))
$body.Add((ScreenshotBox "5" "Готовая диаграмма вариантов использования." "Вставь скриншот отрисованной use case-диаграммы в PlantUML Preview или другом редакторе."))

$body.Add((Heading "6. Описание выбранного варианта использования" 2))
$body.Add((Para "В качестве одного из ключевых сценариев выбран вариант использования «Подать заявку на усыновление». Он отражает основной пользовательский путь: выбор животного, открытие карточки, заполнение анкеты, проверка обязательных полей, сохранение заявки и уведомление сотрудника приюта."))
$body.Add((Table @(
    @("Параметр", "Описание"),
    @("Актор", "Потенциальный усыновитель"),
    @("Предусловие", "Пользователь выбрал животное из каталога"),
    @("Результат", "Заявка сохранена и передана сотруднику"),
    @("Основная цель", "Начать процесс усыновления животного")
)))
$body.Add((ScreenshotBox "6" "Описание сценария использования." "Вставь скриншот раздела отчета с описанием варианта «Подать заявку на усыновление» или отдельной таблицы сценария."))

$body.Add((Heading "7. Проверка и сохранение результата" 2))
$body.Add((Para "После построения диаграммы была проверена корректность связей между акторами и вариантами использования. Диаграмма сохранена в файле use_case_diagram.puml и может быть открыта через PlantUML Preview в Visual Studio Code."))
$body.Add((ScreenshotBox "7" "Файл диаграммы в проекте." "Вставь скриншот папки Lab10_UseCases или VS Code, где видны REPORT.md и use_case_diagram.puml."))

$body.Add((Heading "Выводы по выполненным шагам" 1))
$body.Add((Para "В ходе выполнения лабораторной работы были выделены основные функции информационной системы приюта для животных, определены действующие лица и построена диаграмма вариантов использования. Диаграмма показывает, какие пользователи взаимодействуют с системой и какие задачи они решают."))

$body.Add((Heading "Заключение" 1))
$body.Add((Para "В результате работы была получена модель требований к системе приюта. Диаграмма вариантов использования помогает увидеть границы системы, участников процесса и основные функции, которые должны быть реализованы в будущем программном продукте."))
$body.Add((Para "Для улучшения модели можно подробнее описать сценарии каждого варианта использования, добавить отношения include и extend, уточнить права доступа для ролей и дополнить диаграмму отдельными сценариями обработки ошибок, отказа заявки и возврата животного."))

$body.Add((Heading "Список скриншотов для вставки" 1))
$body.Add((Table @(
    @("№", "Куда вставить", "Что должно быть на скриншоте"),
    @("1", "После раздела 1", "Описание предметной области приюта"),
    @("2", "После раздела 2", "Список акторов"),
    @("3", "После раздела 3", "Список вариантов использования или PlantUML-код"),
    @("4", "После раздела 4", "Код use_case_diagram.puml"),
    @("5", "После раздела 5", "Готовая use case-диаграмма"),
    @("6", "После раздела 6", "Описание сценария подачи заявки"),
    @("7", "После раздела 7", "Файл диаграммы в папке проекта")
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
