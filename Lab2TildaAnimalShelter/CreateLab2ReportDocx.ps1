$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression.FileSystem

$outPath = Join-Path $PSScriptRoot "Отчет_ЛР2_Tilda_Приют_Кузнецова.docx"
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
$body.Add((TitlePara "по лабораторной работе №2"))
$body.Add((Para "Тема: создание сайта на Tilda" "Normal" "center"))
$body.Add((Para "Проект: сайт приюта для животных" "Normal" "center"))
$body.Add((Para "Название сайта: Добрые лапы" "Normal" "center"))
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
$body.Add((Para "Цель лабораторной работы - освоить создание сайта в конструкторе Tilda, разработать структуру одностраничного сайта, подобрать блоки, подготовить тексты, визуальное оформление и форму заявки для проекта приюта для животных."))

$body.Add((Heading "Задание" 1))
$body.Add((Para "Создать прототип сайта на Tilda. В качестве темы выбран сайт приюта для животных «Добрые лапы». Сайт должен содержать первый экран, информацию о приюте, карточки питомцев, способы помощи, форму заявки, истории спасения и контакты."))

$body.Add((Heading "Оборудование и программное обеспечение" 1))
$body.Add((Bullet "персональный компьютер;"))
$body.Add((Bullet "операционная система Windows;"))
$body.Add((Bullet "браузер;"))
$body.Add((Bullet "конструктор сайтов Tilda;"))
$body.Add((Bullet "подготовленные изображения животных и волонтеров;"))
$body.Add((Bullet "текстовые материалы для блоков сайта."))

$body.Add((Heading "Теоретические сведения" 1))
$body.Add((Para "Tilda - это онлайн-конструктор сайтов, который позволяет создавать страницы из готовых блоков без ручного программирования. Пользователь выбирает структуру страницы, добавляет текст, изображения, кнопки, формы и настраивает внешний вид сайта."))
$body.Add((Para "Одностраничный сайт должен иметь логичную структуру: первый экран привлекает внимание, основные блоки раскрывают содержание проекта, форма собирает заявки, а контакты помогают посетителю связаться с организацией. Для сайта приюта важно использовать понятные кнопки, доброжелательный визуальный стиль и реальные фотографии животных."))

$body.Add((Heading "Ход выполнения работы" 1))

$body.Add((Heading "1. Создание проекта в Tilda" 2))
$body.Add((Para "В конструкторе Tilda был создан новый проект для сайта приюта «Добрые лапы». Проект предназначен для информирования посетителей о работе приюта, демонстрации питомцев и сбора заявок от людей, которые хотят помочь или взять животное домой."))
$body.Add((ScreenshotBox "1" "Созданный проект в Tilda." "Вставь скриншот личного кабинета Tilda или списка проектов, где видно проект сайта приюта."))

$body.Add((Heading "2. Разработка структуры сайта" 2))
$body.Add((Para "Для сайта была выбрана структура одностраничной страницы. Она включает первый экран, рассказ о приюте, блок с результатами работы, карточки питомцев, способы помощи, форму заявки, истории спасения и контакты. Такая структура позволяет посетителю быстро понять назначение сайта и перейти к нужному действию."))
$body.Add((Table @(
    @("Блок сайта", "Назначение"),
    @("Первый экран", "Представляет приют и содержит основные кнопки"),
    @("О приюте", "Рассказывает о деятельности и целях проекта"),
    @("Питомцы", "Показывает животных, которым нужен дом"),
    @("Как помочь", "Объясняет способы поддержки приюта"),
    @("Форма заявки", "Собирает контакты волонтеров и будущих хозяев"),
    @("Контакты", "Показывает адрес, телефон и график работы")
)))
$body.Add((ScreenshotBox "2" "Структура страницы или список блоков." "Вставь скриншот редактора Tilda, где видны добавленные блоки страницы или общий вид структуры сайта."))

$body.Add((Heading "3. Создание первого экрана" 2))
$body.Add((Para "На первом экране размещены название сайта «Добрые лапы», меню, крупный заголовок, подзаголовок и кнопки «Выбрать питомца» и «Помочь приюту». Для фона или иллюстрации рекомендуется использовать фотографию собаки, кошки или волонтера с животным."))
$body.Add((Table @(
    @("Элемент", "Содержание"),
    @("Логотип", "Добрые лапы"),
    @("Меню", "Питомцы, Как помочь, Волонтерство, Контакты"),
    @("Главная кнопка", "Выбрать питомца"),
    @("Дополнительная кнопка", "Помочь приюту")
)))
$body.Add((ScreenshotBox "3" "Первый экран сайта." "Вставь скриншот верхней части сайта: логотип, меню, заголовок, кнопки и главное изображение."))

$body.Add((Heading "4. Добавление карточек питомцев" 2))
$body.Add((Para "Для блока «Питомцы ищут дом» были подготовлены карточки животных. В каждой карточке указывается имя, вид, возраст, характер и кнопка для знакомства. Такой блок помогает посетителю выбрать животное и перейти к заявке."))
$body.Add((ScreenshotBox "4" "Карточки животных на сайте." "Вставь скриншот блока с питомцами. Должны быть видны фотографии животных, имена, краткое описание и кнопки."))

$body.Add((Heading "5. Добавление блока «Как помочь»" 2))
$body.Add((Para "На сайте был добавлен блок со способами помощи приюту. Посетитель может забрать животное домой, стать волонтером, привезти корм или лекарства, а также сделать пожертвование. Для каждого способа помощи используется отдельная карточка с коротким описанием."))
$body.Add((Table @(
    @("Способ помощи", "Описание"),
    @("Взять питомца", "Подарить животному дом"),
    @("Стать волонтером", "Помогать с уходом и прогулками"),
    @("Привезти корм", "Передать корм, лекарства или вещи"),
    @("Сделать пожертвование", "Поддержать приют финансово")
)))
$body.Add((ScreenshotBox "5" "Блок «Как помочь»." "Вставь скриншот блока со способами помощи приюту."))

$body.Add((Heading "6. Добавление формы заявки" 2))
$body.Add((Para "Для сбора обращений была добавлена форма заявки. В ней посетитель может указать имя, телефон и выбрать, как он хочет помочь: взять питомца, стать волонтером, привезти корм или задать вопрос."))
$body.Add((ScreenshotBox "6" "Форма заявки на сайте." "Вставь скриншот формы. Желательно, чтобы были видны поля имени, телефона, выбора типа помощи и кнопка отправки."))

$body.Add((Heading "7. Настройка контактов и мобильной версии" 2))
$body.Add((Para "В конце страницы был добавлен блок контактов: адрес, телефон, график работы и кнопка связи. После создания основных блоков была проверена мобильная версия сайта, чтобы текст, кнопки и изображения корректно отображались на небольшом экране."))
$body.Add((ScreenshotBox "7" "Контакты и мобильная версия." "Вставь один или два скриншота: блок контактов и предпросмотр мобильной версии сайта в Tilda."))

$body.Add((Heading "8. Предпросмотр и публикация сайта" 2))
$body.Add((Para "После настройки страницы был открыт предпросмотр сайта. На этом этапе проверяется порядок блоков, работа кнопок, внешний вид изображений, форма заявки и адаптация страницы. При необходимости сайт можно опубликовать или оставить в режиме предпросмотра для проверки преподавателем."))
$body.Add((ScreenshotBox "8" "Предпросмотр или опубликованная страница." "Вставь скриншот предпросмотра сайта или страницы публикации в Tilda. Если сайт опубликован, можно также вставить скрин с адресом страницы."))

$body.Add((Heading "Выводы по выполненным шагам" 1))
$body.Add((Para "В ходе выполнения лабораторной работы была разработана структура сайта приюта для животных «Добрые лапы» в конструкторе Tilda. Были подготовлены основные блоки страницы, тексты, карточки питомцев, способы помощи, форма заявки и контактная информация."))

$body.Add((Heading "Заключение" 1))
$body.Add((Para "В результате работы был создан прототип сайта, который помогает посетителям узнать о приюте, выбрать питомца, стать волонтером или оказать помощь. Использование Tilda позволило быстро собрать страницу из готовых блоков и настроить ее визуальное оформление без программирования."))
$body.Add((Para "Для улучшения сайта можно добавить больше фотографий животных, подключить онлайн-форму с уведомлениями, добавить карту проезда, раздел с отчетами о помощи и отдельные страницы для каждого питомца. Эти улучшения сделают сайт более информативным и удобным для посетителей."))

$body.Add((Heading "Список скриншотов для вставки" 1))
$body.Add((Table @(
    @("№", "Куда вставить", "Что должно быть на скриншоте"),
    @("1", "После раздела 1", "Проект сайта в личном кабинете Tilda"),
    @("2", "После раздела 2", "Структура страницы или список блоков"),
    @("3", "После раздела 3", "Первый экран сайта"),
    @("4", "После раздела 4", "Карточки питомцев"),
    @("5", "После раздела 5", "Блок способов помощи"),
    @("6", "После раздела 6", "Форма заявки"),
    @("7", "После раздела 7", "Контакты и мобильная версия"),
    @("8", "После раздела 8", "Предпросмотр или опубликованная страница")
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
