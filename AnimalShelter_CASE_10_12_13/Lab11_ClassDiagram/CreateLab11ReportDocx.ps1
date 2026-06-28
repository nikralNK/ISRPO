$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression.FileSystem

$outPath = Join-Path $PSScriptRoot "Отчет_ЛР11_ClassDiagram_Приют_Кузнецова.docx"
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
$body.Add((TitlePara "по лабораторной работе №11"))
$body.Add((Para "Тема: диаграмма классов" "Normal" "center"))
$body.Add((Para "Предметная область: информационная система приюта для животных" "Normal" "center"))
$body.Add((Para "Тип диаграммы: UML Class Diagram" "Normal" "center"))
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
$body.Add((Para "Цель лабораторной работы - изучить назначение диаграмм классов UML и применить их для описания структуры информационной системы приюта для животных."))

$body.Add((Heading "Задание" 1))
$body.Add((Para "Необходимо определить основные классы системы, их атрибуты, методы и связи, а также построить диаграмму классов для предметной области «приют для животных»."))

$body.Add((Heading "Оборудование и программное обеспечение" 1))
$body.Add((Bullet "персональный компьютер;"))
$body.Add((Bullet "операционная система Windows;"))
$body.Add((Bullet "браузер;"))
$body.Add((Bullet "персональный компьютер;"))
$body.Add((Bullet "Visual Studio Code;"))
$body.Add((Bullet "расширение PlantUML;"))
$body.Add((Bullet "Java Runtime для отображения PlantUML;"))
$body.Add((Bullet "файл диаграммы class_diagram.puml."))

$body.Add((Heading "Теоретические сведения" 1))
$body.Add((Para "Диаграмма классов UML описывает статическую структуру системы: классы, их поля, методы и отношения между объектами. Такая диаграмма помогает понять, из каких сущностей состоит система и как они связаны между собой."))
$body.Add((Para "Основными элементами диаграммы классов являются классы, атрибуты, операции, ассоциации, агрегации, композиции, наследование и перечисления. Для системы приюта классы отражают животных, пользователей, заявки, медицинские карты и пожертвования."))

$body.Add((Heading "Ход выполнения работы" 1))

$body.Add((Heading "1. Описание моделируемой системы" 2))
$body.Add((Para "Информационная система приюта для животных предназначена для учета питомцев, заявок на усыновление, медицинских записей, пользователей, волонтеров и пожертвований. Для построения диаграммы классов были выделены основные сущности, которые должны храниться и обрабатываться в системе."))
$body.Add((Table @(
    @("Объект учета", "Назначение"),
    @("Животные", "Хранение карточек питомцев"),
    @("Заявки", "Обработка заявок на усыновление"),
    @("Медицинские карты", "Фиксация осмотров и лечения"),
    @("Волонтеры", "Учет заявок на помощь"),
    @("Пожертвования", "Регистрация финансовой помощи"),
    @("Пользователи", "Разграничение ролей и доступа")
)))
$body.Add((ScreenshotBox "1" "Описание предметной области." "Вставь скриншот документа или рабочего файла, где видно описание системы приюта и основные объекты учета."))

$body.Add((Heading "2. Определение основных классов" 2))
$body.Add((Para "На основе предметной области были определены основные классы: Animal, MedicalRecord, AdoptionApplication, User, Adopter, Staff, Veterinarian, Volunteer, Donation и Shelter. Эти классы описывают ключевые объекты системы и их ответственность."))
$body.Add((Table @(
    @("Класс", "Назначение"),
    @("Animal", "Хранит сведения о животном"),
    @("MedicalRecord", "Описывает медицинскую карту"),
    @("AdoptionApplication", "Хранит заявку на усыновление"),
    @("User", "Базовый класс пользователя"),
    @("Donation", "Описывает пожертвование"),
    @("Shelter", "Описывает приют как организацию")
)))
$body.Add((ScreenshotBox "2" "Список основных классов." "Вставь скриншот таблицы классов или фрагмента PlantUML-кода, где объявлены классы Animal, User, AdoptionApplication и другие."))

$body.Add((Heading "3. Определение атрибутов и методов" 2))
$body.Add((Para "Для каждого класса были определены основные атрибуты и методы. Атрибуты хранят состояние объекта, а методы описывают действия, которые объект может выполнять в системе."))
$body.Add((Table @(
    @("Класс", "Примеры атрибутов", "Примеры методов"),
    @("Animal", "name, species, age, status", "updateStatus(), getShortInfo()"),
    @("AdoptionApplication", "createdAt, status, comment", "submit(), approve(), reject()"),
    @("MedicalRecord", "diagnosis, treatment, nextVisitDate", "addVisit(), updateTreatment()"),
    @("User", "fullName, phone, email", "updateContacts()"),
    @("Donation", "amount, date, status", "confirmPayment()")
)))
$body.Add((ScreenshotBox "3" "Атрибуты и методы классов." "Вставь скриншот PlantUML-кода, где видны поля и методы классов."))

$body.Add((Heading "4. Построение диаграммы классов" 2))
$body.Add((Para "Диаграмма была подготовлена в формате PlantUML в файле class_diagram.puml. В ней показаны классы предметной области, их поля, методы, перечисления статусов и связи между объектами системы."))
$body.Add((ScreenshotBox "4" "Код PlantUML диаграммы классов." "Вставь скриншот файла class_diagram.puml в VS Code, где видны объявления class и enum."))

$body.Add((Heading "5. Описание связей между классами" 2))
$body.Add((Para "На диаграмме показаны связи между классами. Класс Shelter агрегирует множество объектов Animal, каждое животное связано с медицинской картой, заявка на усыновление относится к конкретному животному и создается усыновителем, а сотрудники и ветеринары работают с заявками и медицинскими записями."))
$body.Add((Table @(
    @("Связь", "Смысл"),
    @("User <|-- Adopter", "Усыновитель является разновидностью пользователя"),
    @("Shelter o-- Animal", "Приют содержит множество животных"),
    @("Animal o-- MedicalRecord", "Животное имеет медицинскую карту"),
    @("Adopter --> AdoptionApplication", "Усыновитель создает заявки"),
    @("AdoptionApplication --> Animal", "Заявка относится к выбранному животному")
)))
$body.Add((ScreenshotBox "5" "Готовая диаграмма классов." "Вставь скриншот отрисованной class-диаграммы в PlantUML Preview или другом редакторе."))

$body.Add((Heading "6. Описание выбранного класса" 2))
$body.Add((Para "В качестве ключевого класса рассмотрен AdoptionApplication. Он описывает заявку на усыновление животного и связывает потенциального усыновителя с выбранным животным. Через статус заявки можно отслеживать этап обработки: черновик, отправлена, на рассмотрении, одобрена, отклонена или закрыта."))
$body.Add((Table @(
    @("Параметр", "Описание"),
    @("Класс", "AdoptionApplication"),
    @("Назначение", "Хранение заявки на усыновление"),
    @("Основные поля", "id, createdAt, status, comment"),
    @("Основные методы", "submit(), approve(), reject()"),
    @("Связи", "Adopter, Animal, Staff")
)))
$body.Add((ScreenshotBox "6" "Описание класса AdoptionApplication." "Вставь скриншот фрагмента диаграммы или кода, где виден класс AdoptionApplication и его связи."))

$body.Add((Heading "7. Проверка и сохранение результата" 2))
$body.Add((Para "После построения диаграммы была проверена корректность связей, названий классов, атрибутов и методов. Диаграмма сохранена в файле class_diagram.puml и может быть открыта через PlantUML Preview в Visual Studio Code."))
$body.Add((ScreenshotBox "7" "Файл диаграммы в проекте." "Вставь скриншот папки Lab11_ClassDiagram или VS Code, где видны class_diagram.puml и файл отчета."))

$body.Add((Heading "Выводы по выполненным шагам" 1))
$body.Add((Para "В ходе выполнения лабораторной работы были выделены основные классы информационной системы приюта для животных, определены их атрибуты, методы и связи. Построенная диаграмма показывает статическую структуру будущей системы."))

$body.Add((Heading "Заключение" 1))
$body.Add((Para "В результате работы была получена структурная модель системы приюта. Диаграмма классов помогает понять, какие сущности необходимо реализовать в программе, какие данные они хранят и какие операции выполняют."))
$body.Add((Para "Для улучшения модели можно добавить классы для встреч с животными, договоров передачи, уведомлений, платежных транзакций и отчетов. Также можно уточнить типы данных, видимость полей и ограничения связей между объектами."))

$body.Add((Heading "Список скриншотов для вставки" 1))
$body.Add((Table @(
    @("№", "Куда вставить", "Что должно быть на скриншоте"),
    @("1", "После раздела 1", "Описание предметной области приюта"),
    @("2", "После раздела 2", "Список основных классов"),
    @("3", "После раздела 3", "Атрибуты и методы классов"),
    @("4", "После раздела 4", "Код class_diagram.puml"),
    @("5", "После раздела 5", "Готовая диаграмма классов"),
    @("6", "После раздела 6", "Фрагмент класса AdoptionApplication"),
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
