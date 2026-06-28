$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression.FileSystem

$outPath = Join-Path $PSScriptRoot "Отчет_ЛР13_Заявка_по_скриншоту_Кузнецова.docx"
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
$body.Add((TitlePara "по лабораторной работе №3"))
$body.Add((Para "Тема: выбор среды разработки (IDE)" "Normal" "center"))
$body.Add((Para "Дисциплина: инструментальные средства разработки программного обеспечения" "Normal" "center"))
$body.Add((Para "Практическое задание: консольная программа на Java" "Normal" "center"))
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
$body.Add((Para "Цель лабораторной работы - приобрести практические навыки выбора подходящей интегрированной среды разработки для конкретного языка программирования и типа проекта, а также проверить работу выбранной среды на примере простой консольной программы."))

$body.Add((Heading "Задание" 1))
$body.Add((Para "Необходимо сравнить несколько сред разработки, выбрать одну IDE для практической работы, выполнить ее настройку и создать тестовое приложение. Для практической части была выбрана Visual Studio Code, а программа была написана на языке Java."))

$body.Add((Heading "Оборудование и программное обеспечение" 1))
$body.Add((Bullet "персональный компьютер;"))
$body.Add((Bullet "операционная система Windows;"))
$body.Add((Bullet "браузер;"))
$body.Add((Bullet "Visual Studio Code;"))
$body.Add((Bullet "Java Development Kit;"))
$body.Add((Bullet "расширение Extension Pack for Java;"))
$body.Add((Bullet "встроенный терминал среды разработки."))

$body.Add((Heading "Теоретические сведения" 1))
$body.Add((Para "IDE - это интегрированная среда разработки, объединяющая редактор кода, инструменты запуска, отладчик, подсветку синтаксиса, автодополнение, навигацию по проекту и средства работы с системами контроля версий."))
$body.Add((Para "При выборе IDE важно учитывать поддерживаемые языки программирования, удобство интерфейса, наличие отладчика, работу с Git, расширяемость, производительность и совместимость с операционной системой."))

$body.Add((Heading "Ход выполнения работы" 1))

$body.Add((Heading "1. Сравнение сред разработки" 2))
$body.Add((Para "Для исследования были выбраны три среды разработки: PyCharm, Visual Studio Code и IntelliJ IDEA. Они отличаются назначением, набором встроенных инструментов, поддержкой языков программирования и требованиями к ресурсам компьютера."))
$body.Add((Table @(
    @("Критерий", "PyCharm", "Visual Studio Code", "IntelliJ IDEA"),
    @("Языки", "Python, HTML, CSS, JavaScript", "Java, C#, Python, JavaScript и другие через расширения", "Java, Kotlin, Scala, Groovy"),
    @("Автодополнение", "Интеллектуальные подсказки, анализ импортов", "Подсказки через расширения и встроенный IntelliSense", "Очень развитое автодополнение и рефакторинг"),
    @("VCS интеграция", "Git, GitHub, GitLab, Mercurial", "Встроенная поддержка Git, расширения GitHub", "Git, GitHub, GitLab, Mercurial"),
    @("Дебаггер", "Встроенный отладчик Python", "Debug-панель, настройка через расширения", "Мощный встроенный отладчик Java"),
    @("Платформа поддержки", "Windows, Linux, macOS", "Windows, Linux, macOS", "Windows, Linux, macOS"),
    @("Расширяемость", "Плагины JetBrains Marketplace", "Большой маркетплейс расширений", "Плагины JetBrains Marketplace")
)))
$body.Add((ScreenshotBox "1" "Таблица сравнения IDE." "Вставь скриншот таблицы сравнения IDE из отчета или документа, где видны PyCharm, Visual Studio Code и IntelliJ IDEA."))

$body.Add((Heading "2. Выбор среды разработки" 2))
$body.Add((Para "Для практической части была выбрана Visual Studio Code. Эта среда подходит для учебных проектов, быстро запускается, поддерживает расширения для разных языков и имеет встроенный терминал. Для Java-разработки используется расширение Extension Pack for Java."))
$body.Add((Table @(
    @("Параметр", "Значение"),
    @("Выбранная IDE", "Visual Studio Code"),
    @("Язык программирования", "Java"),
    @("Причина выбора", "Универсальность, простота, встроенный терминал"),
    @("Расширение", "Extension Pack for Java")
)))
$body.Add((ScreenshotBox "2" "Окно Visual Studio Code." "Вставь скриншот открытой среды Visual Studio Code с папкой проекта GreetingApp."))

$body.Add((Heading "3. Настройка Java-разработки" 2))
$body.Add((Para "Для работы с Java в Visual Studio Code необходимо установить Java Development Kit и расширение Extension Pack for Java. После настройки среда получает подсветку синтаксиса, автодополнение, запуск и отладку Java-программ."))
$body.Add((Table @(
    @("Компонент", "Назначение"),
    @("JDK", "Компиляция и запуск Java-программ"),
    @("Extension Pack for Java", "Поддержка Java в VS Code"),
    @("Terminal", "Запуск команд javac и java"),
    @("Run/Debug", "Запуск и отладка программы")
)))
$body.Add((ScreenshotBox "3" "Расширение Java или проверка JDK." "Вставь скриншот установленного Extension Pack for Java или терминала с проверкой команд javac/java."))

$body.Add((Heading "4. Создание проекта GreetingApp" 2))
$body.Add((Para "В рабочей папке был создан учебный проект GreetingApp. В проекте создан файл Main.java, содержащий простую консольную программу, которая запрашивает имя пользователя и выводит приветствие."))
$body.Add((ScreenshotBox "4" "Структура проекта GreetingApp." "Вставь скриншот проводника VS Code, где видны папка GreetingApp и файл Main.java."))

$body.Add((Heading "5. Написание программы" 2))
$body.Add((Para "Программа использует класс Scanner для чтения имени пользователя из консоли. После ввода имени программа выводит сообщение: «Привет, [имя], добро пожаловать в мир программирования!»."))
$body.Add((Table @(
    @("Часть программы", "Назначение"),
    @("import java.util.Scanner", "Подключение класса для ввода данных"),
    @("Scanner scanner", "Создание объекта для чтения ввода"),
    @("scanner.nextLine()", "Получение имени пользователя"),
    @("System.out.println", "Вывод приветствия")
)))
$body.Add((ScreenshotBox "5" "Код файла Main.java." "Вставь скриншот кода Main.java в редакторе VS Code."))

$body.Add((Heading "6. Компиляция и запуск программы" 2))
$body.Add((Para "После написания кода программа была скомпилирована и запущена через терминал. При запуске пользователь вводит имя, после чего программа выводит приветственное сообщение."))
$body.Add((ScreenshotBox "6" "Запуск программы в терминале." "Вставь скриншот терминала VS Code, где виден запуск программы, ввод имени и итоговое приветствие."))

$body.Add((Heading "7. Анализ результатов" 2))
$body.Add((Para "Visual Studio Code оказался удобной средой для выполнения небольшой учебной программы. Среда предоставляет подсветку синтаксиса, встроенный терминал, поддержку расширений и возможность запуска проекта без переключения между разными приложениями."))
$body.Add((ScreenshotBox "7" "Итоговый вид проекта." "Вставь скриншот VS Code после выполнения работы: открыт код, снизу виден терминал с результатом запуска."))

$body.Add((Heading "Выводы по выполненным шагам" 1))
$body.Add((Para "В ходе выполнения лабораторной работы были рассмотрены возможности PyCharm, Visual Studio Code и IntelliJ IDEA. Для практического задания была выбрана Visual Studio Code, создан проект GreetingApp и написана простая консольная программа на Java."))

$body.Add((Heading "Заключение" 1))
$body.Add((Para "В результате работы были закреплены навыки анализа инструментов разработки и выбора IDE под конкретную задачу. Visual Studio Code показал себя удобным вариантом для небольших учебных проектов, так как он быстро запускается, поддерживает расширения и позволяет использовать встроенный терминал."))
$body.Add((Para "Для улучшения процесса разработки можно заранее установить необходимые расширения, настроить форматирование кода, подключить Git и использовать встроенный отладчик. Для крупных Java-проектов можно рассмотреть IntelliJ IDEA, так как она предоставляет больше специализированных инструментов для рефакторинга и анализа кода."))

$body.Add((Heading "Список скриншотов для вставки" 1))
$body.Add((Table @(
    @("№", "Куда вставить", "Что должно быть на скриншоте"),
    @("1", "После раздела 1", "Таблица сравнения PyCharm, VS Code и IntelliJ IDEA"),
    @("2", "После раздела 2", "Окно Visual Studio Code с проектом"),
    @("3", "После раздела 3", "Расширение Java или проверка JDK"),
    @("4", "После раздела 4", "Структура проекта GreetingApp"),
    @("5", "После раздела 5", "Код Main.java"),
    @("6", "После раздела 6", "Запуск программы в терминале"),
    @("7", "После раздела 7", "Итоговый вид проекта в VS Code")
)))

$body.Clear()

$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((Para " " ))
$body.Add((TitlePara "ОТЧЕТ"))
$body.Add((TitlePara "по лабораторной работе №13"))
$body.Add((Para "Тема: диаграмма состояний" "Normal" "center"))
$body.Add((Para "Предметная область: информационная система приюта для животных" "Normal" "center"))
$body.Add((Para "Объект моделирования: заявка на усыновление животного" "Normal" "center"))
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
$body.Add((Para "Цель лабораторной работы - изучить диаграммы состояний UML и применить их для описания жизненного цикла заявки на усыновление животного в информационной системе приюта."))

$body.Add((Heading "Задание" 1))
$body.Add((Para "Необходимо построить диаграмму состояний для объекта «Заявка на усыновление животного». Диаграмма должна показывать все этапы прохождения заявки: создание черновика, отправку, рассмотрение, уточнение данных, собеседование, проверку условий содержания, одобрение или отклонение заявки, подписание договора и передачу животного новому владельцу."))

$body.Add((Heading "Оборудование и программное обеспечение" 1))
$body.Add((Bullet "персональный компьютер;"))
$body.Add((Bullet "операционная система Windows;"))
$body.Add((Bullet "Visual Studio Code;"))
$body.Add((Bullet "расширение PlantUML;"))
$body.Add((Bullet "Java Runtime для отображения PlantUML;"))
$body.Add((Bullet "файл application_state_diagram_screenshot.puml."))

$body.Add((Heading "Теоретические сведения" 1))
$body.Add((Para "Диаграмма состояний UML описывает возможные состояния объекта и переходы между ними. Она применяется, когда важно показать жизненный цикл объекта и события, которые переводят объект из одного состояния в другое."))
$body.Add((Para "На диаграмме состояний используются начальное состояние, конечное состояние, обычные состояния, переходы и условия выбора. В данной работе условный переход используется при проверке условий содержания животного: если условия подходят, заявка одобряется, если нет - отклоняется."))

$body.Add((Heading "Ход выполнения работы" 1))

$body.Add((Heading "1. Выбор объекта моделирования" 2))
$body.Add((Para "Для моделирования выбран объект «Заявка на усыновление животного». Этот объект проходит несколько этапов обработки: пользователь создает заявку, сотрудник приюта рассматривает ее, запрашивает уточнения, назначает собеседование, проверяет условия содержания и принимает итоговое решение."))
$body.Add((Table @(
    @("Параметр", "Описание"),
    @("Объект", "Заявка на усыновление животного"),
    @("Начальное состояние", "Черновик заявки"),
    @("Основной результат", "Животное передано новому владельцу"),
    @("Альтернативные результаты", "Заявка отклонена или отменена пользователем")
)))
$body.Add((ScreenshotBox "1" "Исходная диаграмма со скриншота." "Вставь скриншот диаграммы, который был дан в задании или создан по образцу."))

$body.Add((Heading "2. Определение состояний заявки" 2))
$body.Add((Para "По скриншоту были выделены основные состояния заявки. Они отражают этапы, через которые проходит заявка от заполнения анкеты до финального завершения процесса."))
$body.Add((Table @(
    @("Состояние", "Описание"),
    @("Черновик заявки", "Пользователь начал заполнение анкеты"),
    @("Заявка отправлена", "Анкета отправлена в систему"),
    @("Заявка на рассмотрении", "Сотрудник изучает заявку"),
    @("Требуется уточнение данных", "Пользователь должен исправить или дополнить данные"),
    @("Ожидание собеседования", "Сотрудник готовит этап собеседования"),
    @("Собеседование назначено", "Дата и время собеседования определены"),
    @("Проверка условий содержания", "Сотрудник оценивает условия проживания животного"),
    @("Заявка одобрена", "Принято положительное решение"),
    @("Заявка отклонена", "Принято отрицательное решение")
)))
$body.Add((ScreenshotBox "2" "Список состояний заявки." "Вставь скриншот таблицы состояний или фрагмент диаграммы с зелеными блоками состояний."))

$body.Add((Heading "3. Описание переходов между состояниями" 2))
$body.Add((Para "Переходы между состояниями подписаны событиями. Например, пользователь заполняет анкету и нажимает кнопку отправки, сотрудник начинает рассмотрение, запрашивает уточнение данных, назначает собеседование, проверяет условия содержания и принимает решение."))
$body.Add((Table @(
    @("Переход", "Событие"),
    @("Черновик заявки -> Заявка отправлена", "пользователь заполняет анкету и нажимает кнопку"),
    @("Заявка отправлена -> Заявка на рассмотрении", "сотрудник начинает рассмотрение"),
    @("Заявка на рассмотрении -> Требуется уточнение данных", "сотрудник запрашивает уточнение данных"),
    @("Требуется уточнение данных -> Заявка на рассмотрении", "пользователь исправляет данные"),
    @("Заявка на рассмотрении -> Ожидание собеседования", "сотрудник назначает собеседование"),
    @("Собеседование назначено -> Проверка условий содержания", "пользователь проходит собеседование")
)))
$body.Add((ScreenshotBox "3" "Переходы между состояниями." "Вставь скриншот части диаграммы, где видны стрелки между состояниями и подписи переходов."))

$body.Add((Heading "4. Условный переход «Условия подходят?»" 2))
$body.Add((Para "После проверки условий содержания на диаграмме используется условный переход. Если условия подходят для животного, заявка переходит в состояние «Заявка одобрена». Если условия не подходят, заявка переходит в состояние «Заявка отклонена»."))
$body.Add((Table @(
    @("Условие", "Переход"),
    @("Да", "Проверка условий содержания -> Заявка одобрена"),
    @("Нет", "Проверка условий содержания -> Заявка отклонена")
)))
$body.Add((ScreenshotBox "4" "Условный блок «Условия подходят?»." "Вставь скриншот ромба с вопросом «Условия подходят?» и переходами «да» и «нет»."))

$body.Add((Heading "5. Финальные состояния процесса" 2))
$body.Add((Para "Финальная часть диаграммы показывает завершение процесса. Если заявка одобрена, пользователь подписывает договор, после чего сотрудник передает животное новому владельцу. Если заявка отклонена или отменена пользователем, процесс также завершается."))
$body.Add((Table @(
    @("Финальный путь", "Описание"),
    @("Заявка одобрена -> Договор подписан", "пользователь подписывает договор"),
    @("Договор подписан -> Животное передано новому владельцу", "сотрудник передает животное"),
    @("Заявка отклонена -> Конец", "заявка закрыта с отказом"),
    @("Заявка отменена пользователем -> Конец", "пользователь отменил процесс")
)))
$body.Add((ScreenshotBox "5" "Финальные состояния диаграммы." "Вставь скриншот нижней части диаграммы: договор подписан, животное передано новому владельцу, заявка отклонена и конец."))

$body.Add((Heading "6. Реализация диаграммы в PlantUML" 2))
$body.Add((Para "По изображению была подготовлена PlantUML-диаграмма в файле application_state_diagram_screenshot.puml. В файле описаны состояния заявки, переходы между ними, начальное и конечное состояние."))
$body.Add((ScreenshotBox "6" "Код PlantUML диаграммы." "Вставь скриншот файла application_state_diagram_screenshot.puml в Visual Studio Code."))

$body.Add((Heading "7. Проверка результата" 2))
$body.Add((Para "После построения диаграммы была проверена логика переходов: заявка начинается с черновика, может быть отправлена, уточнена, рассмотрена, одобрена, отклонена или отменена. Все ветви приводят к конечному состоянию."))
$body.Add((ScreenshotBox "7" "Готовая диаграмма состояний." "Вставь скриншот готовой отрисованной диаграммы в PlantUML Preview или другом редакторе."))

$body.Add((Heading "Выводы по выполненным шагам" 1))
$body.Add((Para "В ходе выполнения лабораторной работы была построена диаграмма состояний заявки на усыновление животного. Были определены основные состояния заявки, события переходов и финальные варианты завершения процесса."))

$body.Add((Heading "Заключение" 1))
$body.Add((Para "Диаграмма состояний позволяет наглядно описать жизненный цикл заявки и понять, какие действия выполняются на каждом этапе. Такая модель полезна при проектировании информационной системы приюта, так как помогает определить бизнес-логику обработки заявок и возможные сценарии завершения процесса."))
$body.Add((Para "Для улучшения модели можно добавить дополнительные состояния: «Договор подготовлен», «Ожидает подписи», «Повторная проверка условий» и «Заявка возвращена на доработку». Также можно добавить действия при входе в состояние, например отправку уведомлений пользователю и сотруднику приюта."))

$body.Add((Heading "Список скриншотов для вставки" 1))
$body.Add((Table @(
    @("№", "Куда вставить", "Что должно быть на скриншоте"),
    @("1", "После раздела 1", "Исходная диаграмма со скриншота"),
    @("2", "После раздела 2", "Состояния заявки"),
    @("3", "После раздела 3", "Переходы между состояниями"),
    @("4", "После раздела 4", "Условие «Условия подходят?»"),
    @("5", "После раздела 5", "Финальные состояния"),
    @("6", "После раздела 6", "Код PlantUML"),
    @("7", "После раздела 7", "Готовая диаграмма в предпросмотре")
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
