$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression.FileSystem

$outPath = Join-Path $PSScriptRoot "Отчет_ЛР4_Figma_Кузнецова.docx"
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
$body.Add((TitlePara "по лабораторной работе №4"))
$body.Add((Para "Тема: создание прототипа сайта в Figma" "Normal" "center"))
$body.Add((Para "Основа прототипа: сайт YouTravel.me" "Normal" "center"))
$body.Add((Para "Тип проекта: туристический web-интерфейс" "Normal" "center"))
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
$body.Add((Para "Цель лабораторной работы - освоить создание прототипов пользовательских web-интерфейсов с использованием Figma, разработать структуру экранов сайта и настроить базовые переходы между ними."))

$body.Add((Heading "Задание" 1))
$body.Add((Para "Необходимо разработать прототипы страниц сайта в Figma, основываясь на странице YouTravel.me. В прототипе должны быть представлены главная страница, каталог туров, карточка тура и мобильная версия главной страницы."))

$body.Add((Heading "Оборудование и программное обеспечение" 1))
$body.Add((Bullet "персональный компьютер;"))
$body.Add((Bullet "операционная система Windows;"))
$body.Add((Bullet "браузер;"))
$body.Add((Bullet "браузер;"))
$body.Add((Bullet "Figma;"))
$body.Add((Bullet "сайт-образец YouTravel.me;"))
$body.Add((Bullet "изображения туристических направлений;"))
$body.Add((Bullet "подготовленная структура будущего прототипа."))

$body.Add((Heading "Теоретические сведения" 1))
$body.Add((Para "Figma - это инструмент для проектирования интерфейсов, создания макетов сайтов и приложений, прототипирования пользовательских сценариев и совместной работы над дизайном. В Figma можно создавать фреймы, компоненты, стили, сетки, интерактивные переходы и демонстрационные прототипы."))
$body.Add((Para "Прототип сайта помогает заранее продумать структуру страниц, расположение блоков, навигацию и поведение пользователя до этапа программной реализации. Это снижает риск ошибок и облегчает согласование будущего интерфейса."))

$body.Add((Heading "Ход выполнения работы" 1))

$body.Add((Heading "1. Анализ сайта-образца" 2))
$body.Add((Para "Перед созданием прототипа был проанализирован сайт YouTravel.me. На главной странице используются шапка сайта, первый экран с поиском тура, блок преимуществ, каталог направлений, карточки туров, журнал и подвал с дополнительными ссылками."))
$body.Add((Table @(
    @("Блок", "Назначение"),
    @("Шапка", "Логотип, навигация, вход, кнопка подбора тура"),
    @("Первый экран", "Объясняет назначение сервиса и ведет к поиску"),
    @("Преимущества", "Показывает надежность и удобство сервиса"),
    @("Каталог", "Содержит направления и подборки туров"),
    @("Карточка тура", "Показывает фото, цену, длительность и детали"),
    @("Подвал", "Содержит контакты и служебные ссылки")
)))
$body.Add((ScreenshotBox "1" "Сайт-образец YouTravel.me." "Вставь скриншот главной страницы YouTravel.me или похожего туристического сайта, на основе которого делался анализ."))

$body.Add((Heading "2. Создание файла в Figma" 2))
$body.Add((Para "В Figma был создан новый design file для лабораторной работы. Для удобства была создана отдельная страница с названием «Lab 4 - YouTravel prototype». На этой странице размещаются все фреймы будущего прототипа."))
$body.Add((Table @(
    @("Параметр", "Значение"),
    @("Инструмент", "Figma"),
    @("Страница", "Lab 4 - YouTravel prototype"),
    @("Основной формат", "Desktop 1440 px"),
    @("Дополнительный формат", "Mobile 390 px")
)))
$body.Add((ScreenshotBox "2" "Рабочее окно Figma." "Вставь скриншот Figma, где видна созданная страница или пустые фреймы прототипа."))

$body.Add((Heading "3. Создание фреймов прототипа" 2))
$body.Add((Para "Для прототипа были подготовлены основные фреймы: главная страница, каталог туров, детальная страница тура и мобильная версия главной страницы. Такой набор экранов показывает основной пользовательский путь: просмотр главной страницы, переход в каталог и открытие конкретного тура."))
$body.Add((Table @(
    @("Название фрейма", "Размер", "Содержание"),
    @("Home / Desktop", "1440 x 1200", "Главная страница"),
    @("Catalog / Desktop", "1440 x 1000", "Каталог и фильтры"),
    @("Tour Detail / Desktop", "1440 x 900", "Карточка тура"),
    @("Home / Mobile", "390 x 1200", "Мобильная версия")
)))
$body.Add((ScreenshotBox "3" "Фреймы прототипа." "Вставь скриншот рабочей области Figma, где видны фреймы Home / Desktop, Catalog / Desktop, Tour Detail / Desktop и Home / Mobile."))

$body.Add((Heading "4. Разработка главной страницы" 2))
$body.Add((Para "На главной странице были размещены шапка сайта, навигация, крупный hero-блок, форма поиска тура и блок преимуществ. Главная страница должна быстро объяснять назначение сервиса и направлять пользователя к поиску подходящего тура."))
$body.Add((ScreenshotBox "4" "Главная страница прототипа." "Вставь скриншот фрейма Home / Desktop: шапка, первый экран, форма поиска и преимущества."))

$body.Add((Heading "5. Разработка каталога и карточки тура" 2))
$body.Add((Para "На экране каталога были размещены фильтры, вкладки категорий и карточки популярных туров. Для детальной страницы тура добавлены крупное изображение, название, описание, параметры поездки и кнопка бронирования."))
$body.Add((Table @(
    @("Экран", "Основные элементы"),
    @("Каталог", "Фильтры, категории, карточки туров"),
    @("Карточка тура", "Фото, описание, длительность, цена, кнопка"),
    @("Мобильная версия", "Адаптированная главная страница")
)))
$body.Add((ScreenshotBox "5" "Каталог и карточка тура." "Вставь скриншот фреймов Catalog / Desktop и Tour Detail / Desktop."))

$body.Add((Heading "6. Настройка прототипирования" 2))
$body.Add((Para "Во вкладке Prototype были настроены переходы между экранами. Кнопка «Найти туры» ведет на каталог, ссылка «Подробнее» в карточке тура открывает детальную страницу, кнопка «Забронировать» может открывать модальное окно, а логотип возвращает пользователя на главную страницу."))
$body.Add((Table @(
    @("Элемент", "Триггер", "Действие"),
    @("Найти туры", "On Click", "Navigate to Catalog / Desktop"),
    @("Подробнее", "On Click", "Navigate to Tour Detail / Desktop"),
    @("Забронировать", "On Click", "Open overlay Booking Modal"),
    @("Логотип", "On Click", "Navigate to Home / Desktop")
)))
$body.Add((ScreenshotBox "6" "Связи во вкладке Prototype." "Вставь скриншот вкладки Prototype в Figma, где видны стрелки переходов между фреймами."))

$body.Add((Heading "7. Запуск предпросмотра прототипа" 2))
$body.Add((Para "После настройки переходов прототип был запущен через кнопку Present. В режиме презентации можно проверить, как пользователь переходит с главной страницы в каталог и затем на страницу тура."))
$body.Add((ScreenshotBox "7" "Режим Present в Figma." "Вставь скриншот запущенного предпросмотра прототипа или демонстрации одного из экранов."))

$body.Add((Heading "Выводы по выполненным шагам" 1))
$body.Add((Para "В ходе выполнения лабораторной работы были изучены возможности Figma для создания прототипов сайтов. На основе сервиса YouTravel.me была разработана структура туристического web-интерфейса: главная страница, каталог туров, карточка тура и мобильная версия."))

$body.Add((Heading "Заключение" 1))
$body.Add((Para "В результате работы был подготовлен прототип, который демонстрирует основные экраны туристического сервиса и пользовательские переходы между ними. Использование Figma позволяет заранее проверить структуру интерфейса и удобство навигации до этапа разработки сайта."))
$body.Add((Para "Для улучшения прототипа можно добавить больше состояний интерфейса, отдельное модальное окно бронирования, адаптивные версии для планшета, компоненты карточек туров и более подробный интерактивный сценарий оформления заявки."))

$body.Add((Heading "Список скриншотов для вставки" 1))
$body.Add((Table @(
    @("№", "Куда вставить", "Что должно быть на скриншоте"),
    @("1", "После раздела 1", "Главная страница сайта-образца YouTravel.me"),
    @("2", "После раздела 2", "Рабочее окно Figma или созданная страница"),
    @("3", "После раздела 3", "Фреймы прототипа"),
    @("4", "После раздела 4", "Главная страница прототипа"),
    @("5", "После раздела 5", "Каталог и карточка тура"),
    @("6", "После раздела 6", "Стрелки переходов во вкладке Prototype"),
    @("7", "После раздела 7", "Запуск прототипа через Present")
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
