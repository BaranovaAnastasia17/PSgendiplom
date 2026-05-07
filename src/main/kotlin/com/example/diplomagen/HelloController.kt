package com.example.diplomagen

import javafx.collections.FXCollections
import javafx.beans.property.SimpleStringProperty
import javafx.event.ActionEvent
import javafx.fxml.FXML
import javafx.scene.control.*
import javafx.scene.control.cell.ComboBoxTableCell
import javafx.stage.FileChooser
import javafx.stage.Stage
import org.apache.poi.ss.usermodel.*
import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.xssf.usermodel.XSSFCell
import org.apache.poi.xssf.usermodel.XSSFWorkbook
import org.apache.poi.xwpf.usermodel.*
import java.io.*
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTDocument1
import java.text.SimpleDateFormat
import java.time.LocalDate
import java.time.format.DateTimeFormatter
import java.time.format.DateTimeParseException
import java.util.*
import javafx.scene.control.ProgressIndicator
import javafx.scene.control.Label
import javafx.application.Platform
import javafx.concurrent.Task

class HelloController {

    @FXML
    private lateinit var progressIndicator: ProgressIndicator

    @FXML
    private lateinit var statusLabel: Label

    @FXML
    private lateinit var certNumb: TextField  // Текстовое поле, где показываем numberCert
    @FXML
    private lateinit var overflowSbjct: TextField  // Текстовое поле, где показываем numberCert
    @FXML
    private lateinit var matchingTableView: TableView<MatchingSubject>
    @FXML
    private lateinit var docxSubjectCol: TableColumn<MatchingSubject, String>
    @FXML
    private lateinit var xlsxSubjectCol: TableColumn<MatchingSubject, String>

    @FXML
    private lateinit var unmatchedTableView: TableView<Errors> // в эту таблицу выведем unmatched предметы
    @FXML
    private lateinit var docxPathTextField: TextField
    @FXML
    private lateinit var docxPathTextField2: TextField
    @FXML
    private lateinit var educationPlanPathTextField: TextField

    @FXML
    private lateinit var xlsxPathTextField: TextField

    // ------------------------------------------------------------------------
    // Вспомогательные поля
    // ------------------------------------------------------------------------

    // Храним текущее значение "номера сертификата"
    private var numberCert: Int? = null
    private var isBachelor: Boolean = true
    // Список, который отображается в matchingTableView для ручного сопоставления
    private val manualMatchingList = FXCollections.observableArrayList<MatchingSubject>()

    // Автоматически совпавшие предметы (docx -> xlsx)
    private val autoMapping = mutableMapOf<String, String>()
    @FXML
    fun onChooseDocxFile(event: ActionEvent) {
        val fileChooser = FileChooser()
        fileChooser.title = "выберите DOCX файл"
        fileChooser.extensionFilters.add(FileChooser.ExtensionFilter("DOCX файлы", "*.docx"))
        val stage = (event.source as Button).scene.window as Stage
        val file = fileChooser.showOpenDialog(stage)
        file?.let {
            docxPathTextField.text = it.absolutePath
        }
    }
    @FXML
    fun onChooseDocxFile2(event: ActionEvent) {
        val fileChooser = FileChooser()
        fileChooser.title = "выберите DOCX файл"
        fileChooser.extensionFilters.add(FileChooser.ExtensionFilter("DOCX файлы", "*.docx"))
        val stage = (event.source as Button).scene.window as Stage
        val file = fileChooser.showOpenDialog(stage)
        file?.let {
            docxPathTextField2.text = it.absolutePath
        }
    }
    @FXML
    fun onChooseEduPlanFile(event: ActionEvent) {
        val fileChooser = FileChooser()
        fileChooser.title = "выберите учебный план"
        fileChooser.extensionFilters.add(FileChooser.ExtensionFilter("xlsx файлы", "*.xlsx"))
        val stage = (event.source as Button).scene.window as Stage
        val file = fileChooser.showOpenDialog(stage)
        file?.let {
            educationPlanPathTextField.text = it.absolutePath
        }
    }
    @FXML
    fun onChooseXlsxFile(event: ActionEvent) {
        val fileChooser = FileChooser()
        fileChooser.title = "Select XLSX File"
        fileChooser.extensionFilters.add(FileChooser.ExtensionFilter("Excel files", "*.xlsx"))
        val stage = (event.source as Button).scene.window as Stage
        val file = fileChooser.showOpenDialog(stage)
        file?.let {
            xlsxPathTextField.text = it.absolutePath
        }
    }
    // ------------------------------------------------------------------------
    // Инициализация контроллера (вызывается после FXML-загрузки)
    // ------------------------------------------------------------------------
    @FXML
    fun initialize() {
        // Инициализация таблицы «ручного сопоставления»
        initMatchingTable()

        // Читаем начальное число сертификатов из файла
        val file = File("numberOfCertificate.txt")
        if (file.exists()) {
            val reader = BufferedReader(FileReader(file))
            numberCert = reader.readLine().toIntOrNull()
            reader.close()
        }
        // Если в файле нет данных или что-то пошло не так - начнём с 1
        if (numberCert == null) {
            numberCert = 1
        }

        // Показать это значение в TextField
        certNumb.text = numberCert.toString()

        // По желанию, можем сразу сделать автоматическое чтение предметов
        // и формирование «unmatched» для ручного сопоставления
        compareSubjects()
        progressIndicator.isVisible = false
        statusLabel.isVisible = false
    }

    // ------------------------------------------------------------------------
    // Настройка matchingTableView
    // ------------------------------------------------------------------------
    private fun initMatchingTable() {
        matchingTableView.isEditable = true  // Таблица должна быть редактируемой

        // Колонка 1: предмет из docx (read-only)
        docxSubjectCol.setCellValueFactory { cellData ->
            SimpleStringProperty(cellData.value.docxSubject)
        }

        // Колонка 2: предмет из xlsx (ComboBox)
        xlsxSubjectCol.setCellValueFactory { cellData ->
            SimpleStringProperty(cellData.value.xlsxSubject ?: "")
        }

        // Пока оставим фабрику пустую, мы её обновим позже (fillComboBoxInTable)


        // Когда пользователь выбрал значение в ComboBox, фиксируем в модели
        xlsxSubjectCol.setOnEditCommit { event ->
            val rowIndex = event.tablePosition.row
            val newValue = event.newValue
            manualMatchingList[rowIndex].xlsxSubject = newValue
        }
    }

    /**
     * Заполняет ComboBox в колонке "xlsxSubjectCol" списком возможных предметов
     * (обычно unmatchedXlsx).
     */
    private fun fillComboBoxInTable(xlsxVariants: List<String>) {
        xlsxSubjectCol.cellFactory = ComboBoxTableCell.forTableColumn(*xlsxVariants.toTypedArray())
    }

    // ------------------------------------------------------------------------
    // Сравнение предметов из docx и xlsx: автосопоставление + ручное
    // ------------------------------------------------------------------------
    fun compareSubjects() {
        val docxFilePath = docxPathTextField.text
        val xlsxFilePath = xlsxPathTextField.text

        // Проверим, что пользователь выбрал файлы
        if (docxFilePath.isNullOrBlank() || xlsxFilePath.isNullOrBlank()) {
            println("Please choose both DOCX and XLSX files first.")
            return
        }

        val docxSubjects = getDocxSubjects(docxFilePath)
        val xlsxSubjects = getXlsxSubjects(xlsxFilePath)

        // 1) Ищем пересечение (автоматическое совпадение)
        val matched = docxSubjects.intersect(xlsxSubjects)

        // 2) Заполняем autoMapping для совпавших
        autoMapping.clear()
        autoMapping.putAll(matched.associateWith { it }) // docx->xlsx такое же название

        // 3) Оставшиеся в docx (unmatched) и оставшиеся в xlsx (unmatched)
        val unmatchedDocx = docxSubjects - matched
        val unmatchedXlsx = xlsxSubjects - matched

        // 4) Формируем manualMatchingList для таблицы
        manualMatchingList.clear()
        unmatchedDocx.forEach { docSubj ->
            manualMatchingList.add(MatchingSubject(docxSubject = docSubj, xlsxSubject = null))
        }
        matchingTableView.items = manualMatchingList

        // Заполняем ComboBox списком предметов unmatchedXlsx
        fillComboBoxInTable(unmatchedXlsx.toList())
    }

    /**
     * Собираем итоговую карту docxSubject -> xlsxSubject
     * с учётом и autoMapping, и ручного сопоставления.
     */
    private fun getFinalMapping(): Map<String, String> {
        // 1) Копируем «автоматические» пары
        val result = autoMapping.toMutableMap()

        // 2) Добавляем то, что выбрал пользователь вручную
        for (ms in manualMatchingList) {
            val docx = ms.docxSubject
            val xlsx = ms.xlsxSubject
            if (!xlsx.isNullOrBlank()) {
                result[docx] = xlsx
            }
        }
        return result
    }

    // ------------------------------------------------------------------------
    // Кнопка выбора файла (примерно как у вас)
    // ------------------------------------------------------------------------
    @FXML
    fun onFileChooseButtonClick(event: ActionEvent) {
        val fileChooser = FileChooser()
        val extFilter = FileChooser.ExtensionFilter("Текстовые файлы", "*.txt", "*.csv")
        fileChooser.extensionFilters.add(extFilter)

        val stage = (event.source as Button).scene.window as Stage
        val selectedFile: File? = fileChooser.showOpenDialog(stage)
        selectedFile?.let {
            certNumb.text = it.absolutePath
        }
    }

    // ------------------------------------------------------------------------
    // Кнопка "Hello" - генерируем дипломы
    // ------------------------------------------------------------------------
    fun normalizeTopic(topic: String?): String {
        if (topic == null) return ""

        val trimmed = topic.trimEnd('.')
        val sentenceCase = if (trimmed == trimmed.uppercase()) {
            trimmed.lowercase().replaceFirstChar { it.uppercase() }
        } else trimmed

        return sentenceCase
    }
    @FXML
    fun onHelloButtonClick() {
//        // 1) Собираем итоговую карту предметов (docx->xlsx)
//        val finalMapping = getFinalMapping()
//        numberCert = certNumb.text.toInt()
//        // 2) Загружаем данные по студентам из Excel (оценки и зачетные единицы)
//        val excelFilePath = xlsxPathTextField.text
//        val studentData = loadStudentData(excelFilePath)
//
//        val templatePath = docxPathTextField.text
//        val templateAddPath = docxPathTextField2.text
//        // Глобальный список "не найденных" предметов (если даже после сопоставления что-то не нашлось)
//        val globalUnmatchedSubjects = mutableSetOf<String>()
//
//        // 3) Генерируем для каждого студента документ
//        studentData.forEach { student ->
//            val studentName = student["ФИО"] as String
//            val avgGrade = student["avg"] as String
//            @Suppress("UNCHECKED_CAST")
//            val grades = student["Grades"] as Map<String, List<String>>
//            @Suppress("UNCHECKED_CAST")
//            val creditUnits = student["CreditUnits"] as Map<String, Double>
//            val raw = student["Дата рождения"] as? String
//
//            val formattedDateOfBirth: String = raw
//                    // Проверяем, что raw не null и не пустая/состоящая только из пробелов строка
//                    ?.takeIf { it.isNotBlank() }
//                    ?.let { str ->
//                        try {
//                            // Парсим входную строку. Обратите внимание: шаблон "dd.MM.yyyy" ожидает две цифры для дня и месяца.
//                            val parser = DateTimeFormatter.ofPattern("dd.MM.yyyy", Locale.getDefault())
//                            val date = LocalDate.parse(str.trim(), parser)
//
//                            // Форматируем "дд месяц_словом_в_родительном_падеже yyyy"
//                            val formatter = DateTimeFormatter.ofPattern("dd MMMM yyyy", Locale("ru"))
//                            date.format(formatter)  // вернёт, например, "01 января 2003"
//                        } catch (e: DateTimeParseException) {
//                            // Если строка не соответствует ожидаемому формату, возвращаем пустую строку
//                            ""
//                        }
//                    } ?: "01 сентября 2003"
//
//            val diplomaTopic = normalizeTopic(student["Тема дипломной работы"] as String)
//            val firstCourseTopic = normalizeTopic(student["Тема первой курсовой работы"] as String)
//            val secondCourseTopic = normalizeTopic(student["Тема второй курсовой работы"] as String)
//            if (studentName != "") {
//                // Создаём папку для студента
//                val studentFolder = File("data/${studentName.replace(" ", "_")}")
//                if (!studentFolder.exists()) {
//                    studentFolder.mkdir()
//                }
//
//                var fixedDocPath = "${studentFolder.path}/шапка_${studentName.replace(" ", "_")}.docx"
//                FileInputStream(templateAddPath).use { fis ->
//                    XWPFDocument(fis).use { document ->
//                        // Заполняем ФИО/сертификат
//                        replacePlaceholdersApp(document, studentName,formattedDateOfBirth)
//
//                        println(fixedDocPath)
//                        // Сохраняем изменённый документ
//                        FileOutputStream(fixedDocPath).use { fos ->
//                            document.write(fos)
//                        }
//                    }
//                }
//
//                fixedDocPath = "${studentFolder.path}/приложение_${studentName.replace(" ", "_")}.docx"
//                FileInputStream(templatePath).use { fis ->
//                    XWPFDocument(fis).use { document2 ->
//                        // Заполняем ФИО/сертификат
//                        // Собираем локальный unmatched
//                        val unmatchedSubjects = mutableListOf<String>()
//
//                        // Заполняем оценки в таблицах документа
//                        updateGradesInDocument(document2, grades, unmatchedSubjects, finalMapping, creditUnits)
//                        replacePlaceholders(document2, studentName, formattedDateOfBirth, firstCourseTopic, secondCourseTopic, diplomaTopic)
//                        // Сохраняем изменённый документ
//                        FileOutputStream(fixedDocPath).use { fos ->
//                            document2.write(fos)
//                        }
//
//                        // Добавляем в глобальный список
//                        globalUnmatchedSubjects.addAll(unmatchedSubjects)
//                    }
//                }
//            }
//        }
//
//        // 4) Покажем «не нашедшиеся» в отдельной таблице (unmatchedTableView)
//        val errorsList = globalUnmatchedSubjects.map { Errors(it) }
//        //unmatchedTableView.items = FXCollections.observableArrayList(errorsList)
//
//        // (опционально) Можно вывести сообщение, что дипломы сгенерированы
//        // println("Diplomas generated. Unmatched: $globalUnmatchedSubjects")
        // показываем индикатор и статус
        progressIndicator.isVisible = true
        statusLabel.isVisible = true
        statusLabel.text = "Идёт генерация документов. Пожалуйста, дождитесь завершения обработки."

        val task = object : Task<Unit>() {
            override fun call() {
                generateDiplomasInternal()
            }
        }

        task.setOnSucceeded {
            progressIndicator.isVisible = false
            statusLabel.text = "Генерация завершена. Диплом и приложение сохранены в папке data."
        }

        task.setOnFailed {
            progressIndicator.isVisible = false
            val errorMessage = task.exception?.message ?: "Неизвестная ошибка"
            statusLabel.text = "Ошибка при генерации документов. Проверьте входные файлы и повторите запуск."
            println("Ошибка генерации документов: $errorMessage")
            task.exception.printStackTrace()
        }

        // запускаем задачу в отдельном потоке
        Thread(task).start()
    }
    private fun generateDiplomasInternal() {
        // 👉 СЮДА перенеси ВСЁ, что сейчас внутри onHelloButtonClick()
        // начиная с:
        //   val finalMapping = getFinalMapping()
        //   numberCert = certNumb.text.toInt()
        //   val excelFilePath = xlsxPathTextField.text
        //   ...
        // и до самого конца метода
        // 1) Собираем итоговую карту предметов (docx->xlsx)
        val finalMapping = getFinalMapping()
        numberCert = certNumb.text.toInt()
        // 2) Загружаем данные по студентам из Excel (оценки и зачетные единицы)
        val excelFilePath = xlsxPathTextField.text
        val studentData = loadStudentData(excelFilePath)

        val templatePath = docxPathTextField.text
        val templateAddPath = docxPathTextField2.text
        // Глобальный список "не найденных" предметов (если даже после сопоставления что-то не нашлось)
        val globalUnmatchedSubjects = mutableSetOf<String>()

        // 3) Генерируем для каждого студента документ
        studentData.forEach { student ->
            val studentName = student["ФИО"] as String
            val avgGrade = student["avg"] as String
            @Suppress("UNCHECKED_CAST")
            val grades = student["Grades"] as Map<String, List<String>>
            @Suppress("UNCHECKED_CAST")
            val creditUnits = student["CreditUnits"] as Map<String, Double>
            val raw = student["Дата рождения"] as? String

            val formattedDateOfBirth: String = raw
                // Проверяем, что raw не null и не пустая/состоящая только из пробелов строка
                ?.takeIf { it.isNotBlank() }
                ?.let { str ->
                    try {
                        // Парсим входную строку. Обратите внимание: шаблон "dd.MM.yyyy" ожидает две цифры для дня и месяца.
                        val parser = DateTimeFormatter.ofPattern("dd.MM.yyyy", Locale.getDefault())
                        val date = LocalDate.parse(str.trim(), parser)

                        // Форматируем "дд месяц_словом_в_родительном_падеже yyyy"
                        val formatter = DateTimeFormatter.ofPattern("dd MMMM yyyy", Locale("ru"))
                        date.format(formatter)  // вернёт, например, "01 января 2003"
                    } catch (e: DateTimeParseException) {
                        // Если строка не соответствует ожидаемому формату, возвращаем пустую строку
                        ""
                    }
                } ?: "01 сентября 2003"

            val diplomaTopic = normalizeTopic(student["Тема дипломной работы"] as String)
            val firstCourseTopic = normalizeTopic(student["Тема первой курсовой работы"] as String)
            val secondCourseTopic = normalizeTopic(student["Тема второй курсовой работы"] as String)
            if (studentName != "") {
                // Создаём папку для студента
                val studentFolder = File("data/${studentName.replace(" ", "_")}")
                if (!studentFolder.exists()) {
                    studentFolder.mkdir()
                }

                var fixedDocPath = "${studentFolder.path}/шапка_${studentName.replace(" ", "_")}.docx"
                FileInputStream(templateAddPath).use { fis ->
                    XWPFDocument(fis).use { document ->
                        // Заполняем ФИО/сертификат
                        replacePlaceholdersApp(document, studentName,formattedDateOfBirth)

                        println(fixedDocPath)
                        // Сохраняем изменённый документ
                        FileOutputStream(fixedDocPath).use { fos ->
                            document.write(fos)
                        }
                    }
                }

                fixedDocPath = "${studentFolder.path}/приложение_${studentName.replace(" ", "_")}.docx"
                FileInputStream(templatePath).use { fis ->
                    XWPFDocument(fis).use { document2 ->
                        // Заполняем ФИО/сертификат
                        // Собираем локальный unmatched
                        val unmatchedSubjects = mutableListOf<String>()

                        // Заполняем оценки в таблицах документа
                        updateGradesInDocument(document2, grades, unmatchedSubjects, finalMapping, creditUnits)
                        replacePlaceholders(document2, studentName, formattedDateOfBirth, firstCourseTopic, secondCourseTopic, diplomaTopic)
                        // Сохраняем изменённый документ
                        FileOutputStream(fixedDocPath).use { fos ->
                            document2.write(fos)
                        }

                        // Добавляем в глобальный список
                        globalUnmatchedSubjects.addAll(unmatchedSubjects)
                    }
                }
            }
        }

        // 4) Покажем «не нашедшиеся» в отдельной таблице (unmatchedTableView)
        val errorsList = globalUnmatchedSubjects.map { Errors(it) }
        //unmatchedTableView.items = FXCollections.observableArrayList(errorsList)

        // (опционально) Можно вывести сообщение, что дипломы сгенерированы
        // println("Diplomas generated. Unmatched: $globalUnmatchedSubjects")
    }


    // ------------------------------------------------------------------------
    // ЧТЕНИЕ / ПАРСИНГ ШАБЛОНА DOCX (предметы)
    // ------------------------------------------------------------------------
    private fun getDocxSubjects(templatePath: String): Set<String> {
        val subjects = mutableSetOf<String>()
        FileInputStream(templatePath).use { fis ->
            XWPFDocument(fis).use { document ->
                // Предположим, что предметы - в 0-й ячейке каждой строки
                for (table in document.tables) {
                    for (row in table.rows) {
                        val cell0 = row.getCell(0)
                        val text = cell0?.text?.trim() ?: ""
                        if (text.isNotBlank()) {
                            subjects.add(text)
                        }
                    }
                }
            }
        }
        return subjects
    }

    // ------------------------------------------------------------------------
    // ЧТЕНИЕ / ПАРСИНГ EXCEL (предметы)
    // ------------------------------------------------------------------------
    private fun getXlsxSubjects(filePath: String): Set<String> {
        val result = mutableSetOf<String>()
        FileInputStream(filePath).use { fis ->
            XSSFWorkbook(fis).use { workbook ->
                val sheet = workbook.getSheetAt(0)

                // Поиск строки с нужным текстом
                var headerRowIndex: Int? = null
                for (rowIndex in 0..sheet.lastRowNum) {
                    val row = sheet.getRow(rowIndex)
                    if (row != null) {
                        for (cellIndex in 0 until row.lastCellNum) {
                            val cell = row.getCell(cellIndex)
                            val cellValue = getCellValueAsString(cell).trim()
                            if (cellValue == "Защита магистерской диссертации" || cellValue == "Защита дипломной работы") {
                                headerRowIndex = rowIndex
                                break
                            }
                        }
                    }
                    if (headerRowIndex != null) break
                }

                if (headerRowIndex == null) {
                    throw IllegalArgumentException("Не удалось найти строку с необходимым текстом.")
                }

                // Получение предметов из найденной строки
                val headerRow = sheet.getRow(headerRowIndex)
                for (cellIndex in 0 until headerRow.lastCellNum) {
                    val subjectCell = headerRow.getCell(cellIndex)
                    val subject = getCellValueAsString(subjectCell).trim()
                    if (subject.isNotBlank()) {
                        result.add(subject)
                    }
                }
            }
        }
        return result
    }

    // ------------------------------------------------------------------------
    // ЗАГРУЗКА ВСЕХ СТУДЕНТОВ И ИХ ОЦЕНОК из EXCEL
    // ------------------------------------------------------------------------

    private fun loadStudentData(filePath: String): List<Map<String, Any>> {
        val studentData = mutableListOf<Map<String, Any>>()

        FileInputStream(filePath).use { fis ->
            XSSFWorkbook(fis).use { workbook ->
                val sheet = workbook.getSheetAt(0)
                var headerRowIndex: Int? = null
                var headerRowIndexPlusOne: Int? = null
                var headerCellIndexFio: Int? = null  // Объявляем индекс для "ФИО"

                // Находим строку с "Защита магистерской диссертации" или "Защита дипломной работы"
                for (rowIndex in 0..sheet.lastRowNum) {
                    val row = sheet.getRow(rowIndex)
                    if (row != null) {
                        for (cellIndex in 0 until row.lastCellNum) {
                            val cell = row.getCell(cellIndex)
                            val cellValue = getCellValueAsString(cell).trim()
                            if (cellValue == "Защита магистерской диссертации" || cellValue == "Защита дипломной работы") {
                                headerRowIndex = rowIndex
                                headerRowIndexPlusOne = rowIndex + 1
                                if (cellValue == "Защита дипломной работы") isBachelor = true
                                break
                            }
                        }
                    }
                    if (headerRowIndex != null) break
                }

                if (headerRowIndex == null || headerRowIndexPlusOne == null) {
                    throw IllegalArgumentException("Не удалось найти строку с необходимым текстом.")
                }

                // Теперь ищем индекс столбца с "ФИО"
                val headerRow = sheet.getRow(headerRowIndex)
                val headerRowMinusOne = sheet.getRow(headerRowIndex-1)
                for (cellIndex in 0 until headerRow.lastCellNum) {
                    val cell = headerRowMinusOne.getCell(cellIndex)
                    val cellValue = getCellValueAsString(cell).trim()
                    if (cellValue == "ФИО") {
                        headerCellIndexFio = cellIndex
                        break
                    }
                }

                if (headerCellIndexFio == null) {
                    throw IllegalArgumentException("Не удалось найти столбец с текстом 'ФИО'.")
                }

                // Создаём мапу для зачетных единиц
                val creditUnitsMap = mutableMapOf<String, Double>()
                val headerRowPlusOne = sheet.getRow(headerRowIndexPlusOne!!)
                for (cellIndex in 0 until headerRow.lastCellNum) {
                    val subject = getCellValueAsString(headerRow.getCell(cellIndex)).trim()
                    if (subject.isNotBlank()) {
                        val creditUnitsCell = headerRowPlusOne.getCell(cellIndex)
                        val creditUnits = getCellValueAsString(creditUnitsCell).toDoubleOrNull() ?: 0.0
                        creditUnitsMap[subject] = (creditUnitsMap[subject] ?: 0.0) + creditUnits
                    }
                }

                // Процесс сбора данных по студентам
                for (rowNum in (headerRowIndex + 3)..sheet.lastRowNum) {
                    val row = sheet.getRow(rowNum) ?: continue
                    val studentName = getCellValueAsString(row.getCell(headerCellIndexFio)).trim()
                    // если ФИО пустое — считаем, что студенты кончились
                    if (studentName.isEmpty()) break

                    val avgGrade = getCellValueAsString(row.getCell(headerCellIndexFio + 2)).trim()
                    val gradesMap = mutableMapOf<String, MutableList<String>>()

                    for (cellIndex in 0 until headerRow.lastCellNum) {
                        val subject = getCellValueAsString(headerRow.getCell(cellIndex)).trim()
                        if (subject.isNotBlank()) {
                            val grade = getCellValueAsString(row.getCell(cellIndex))
                            gradesMap.computeIfAbsent(subject) { mutableListOf() }.add(grade)
                        }
                    }

                    val studentAdditionalData = getAdditionalStudentData(studentName)
                    studentData.add(
                            mapOf(
                                    "ФИО" to studentName,
                                    "Grades" to gradesMap,
                                    "CreditUnits" to creditUnitsMap,
                                    "avg" to avgGrade,
                                    "Тема первой курсовой работы" to studentAdditionalData.firstCourseTopic,
                                    "Тема второй курсовой работы" to studentAdditionalData.secondCourseTopic,
                                    "Тема дипломной работы" to studentAdditionalData.diplomaTopic,
                                    "Дата рождения" to studentAdditionalData.birthDate,
                                    "Группа" to studentAdditionalData.group
                            )
                    )
                }

            }
        }
        return studentData
    }

    /**
     * Открывает файл grad.xlsx и возвращает данные для конкретного студента.
     */
    private fun getAdditionalStudentData(studentName: String): StudentAdditionalData {
        val gradFilePath = "grad.xlsx"
        FileInputStream(gradFilePath).use { fis ->
            XSSFWorkbook(fis).use { workbook ->
                val sheet = workbook.getSheetAt(0)

                // Проходим по строкам и ищем студента
                for (rowIndex in 1..sheet.lastRowNum) {
                    val row = sheet.getRow(rowIndex)
                    if (row != null) {
                        val fioCell = row.getCell(1)
                        val studentFio = getCellValueAsString(fioCell).trim()

                        if (studentFio == studentName) {
                            val firstCourseTopic = getCellValueAsString(row.getCell(3)).trim()
                            val secondCourseTopic = getCellValueAsString(row.getCell(4)).trim()
                            val diplomaTopic = getCellValueAsString(row.getCell(5)).trim()
                            val birthDate = getCellValueAsString(row.getCell(2)).trim()
                            val group = getCellValueAsString(row.getCell(6)).trim()

                            return StudentAdditionalData(firstCourseTopic, secondCourseTopic, diplomaTopic, birthDate, group)
                        }
                    }
                }
            }
        }
        // Возвращаем пустые значения, если не нашли
        return StudentAdditionalData("", "", "", "", "")
    }

    data class StudentAdditionalData(
        val firstCourseTopic: String,
        val secondCourseTopic: String,
        val diplomaTopic: String,
        val birthDate: String,
        val group: String
    )

    // ------------------------------------------------------------------------
    // ЗАМЕНА ПЛЕЙСХОЛДЕРОВ В DOCX (ФИО, номер сертификата и пр.)
    // ------------------------------------------------------------------------

    private fun replacePlaceholders(
        document: XWPFDocument,
        studentName: String,
        birthDate: String,
        firstCourseTopic: String,
        secondCourseTopic: String,
        diplomaTopic: String
    ) {
        // Считываем текущее numberCert
        val file = File("numberOfCertificate.txt")
        if (file.exists()) {
            val rd = BufferedReader(FileReader(file))
            rd.close()
        } else {
            numberCert = 1
        }

        // Разбиваем ФИО
        val parts = studentName.split(" ")
        val lastName = parts.getOrElse(0) { "" }
        val firstName = parts.getOrElse(1) { "" }
        val patronymicAndOther = parts.drop(2).joinToString(" ")

        // Преобразуем дату рождения в нужный формат
        val formattedBirthDate = formatBirthDate(birthDate)
        val normalizedFirstCourseTopic = normalizeTopic(firstCourseTopic)
        val normalizedSecondCourseTopic = normalizeTopic(secondCourseTopic)
        val normalizedDiplomaTopic = normalizeTopic(diplomaTopic)
        // Ищем «Фамилия», «Имя», «Отчество», «нмрдп», «ДР», курсовые и диплом в тексте параграфов
        document.paragraphs.forEach { paragraph ->
            paragraph.runs.forEach { run ->
                val original = run.text()
                // Заменяем плейсхолдеры в параграфах
                if (original.contains("Фамилия")) {
                    run.setText(original.replace("Фамилия", lastName), 0)
                }
                if (original.contains("Имя")) {
                    run.setText(run.text().replace("Имя", firstName), 0)
                }
                if (original.contains("Отчество")) {
                    run.setText(run.text().replace("Отчество", patronymicAndOther), 0)
                }
                if (original.contains("нмрдп")) {
                    run.setText(run.text().replace("нмрдп", numberCert.toString()), 0)
                }
                if (original.contains("ДР")) {
                    run.setText(run.text().replace("ДР", formattedBirthDate), 0)
                }
                if (original.contains("курсовая1")) {
                    run.setText(run.text().replace("курсовая1", "«$normalizedFirstCourseTopic»"), 0)
                }
                if (original.contains("курсовая2")) {
                    run.setText(run.text().replace("курсовая2", "«$normalizedSecondCourseTopic»"), 0)
                }
                if (original.contains("Защита дипломной работы")) {
                    run.setText(run.text().replace("Защита дипломной работы", "«$normalizedDiplomaTopic»"), 0)
                }
                if (original.contains("Защита магистерской диссертации")) {
                    run.setText(run.text().replace("Защита магистерской диссертации", "«$normalizedDiplomaTopic»"), 0)
                }
            }
        }

        // Ищем плейсхолдеры внутри таблиц
        document.tables.forEach { table ->
            table.rows.forEach { row ->
                // Перебираем ячейки строки
                for (cellIndex in 0 until row.tableCells.size) {
                    val cell = row.getCell(cellIndex)
                    cell.paragraphs.forEach { paragraph ->
                        paragraph.runs.forEach { run ->
                            val original = run.text()
                            // Заменяем плейсхолдеры в таблицах
                            if (original.contains("курсовая1")) {
                                run.setText(run.text().replace("курсовая1", "«$firstCourseTopic»"), 0)
                            }
                            if (original.contains("курсовая2")) {
                                run.setText(run.text().replace("курсовая2", "«$secondCourseTopic»"), 0)
                            }
                            if (original.contains("Защита дипломной работы")) {
                                run.setText(run.text().replace("Защита дипломной работы", "«$diplomaTopic»"), 0)
                            }
                            if (original.contains("Защита магистерской диссертации")) {
                                run.setText(run.text().replace("Защита магистерской диссертации", "«$diplomaTopic»"), 0)
                            }
                        }
                    }
                }
            }
        }

        // Инкрементируем
        numberCert = (numberCert ?: 1) + 1

        // Пишем обратно в файл
        BufferedWriter(FileWriter(file)).use { writer ->
            writer.write(numberCert.toString())
        }

        // Обновляем на UI (TextField)
        //certNumb.text = numberCert.toString()
        Platform.runLater {
            certNumb.text = numberCert.toString()
        }
    }  /**
     * Преобразует дату в формате "дд.мм.гггг" в формат "дд месяц гггг года".
     */
    private fun formatBirthDate(birthDate: String): String {
//        val inputDateFormat = SimpleDateFormat("dd.MM.yyyy", Locale.getDefault())
//        val outputDateFormat = SimpleDateFormat("d MMMM yyyy года", Locale("ru", "RU"))
//
//        try {
//            val date = inputDateFormat.parse(birthDate)
//            return outputDateFormat.format(date)
//        } catch (e: Exception) {
//            e.printStackTrace()
//            return birthDate // если формат неверный, просто возвращаем как есть
//        }
        val inputDateFormat = SimpleDateFormat("dd.MM.yyyy", Locale.getDefault())
        val outputDateFormat = SimpleDateFormat("d MMMM yyyy", Locale("ru", "RU"))

        return try {
            val date = inputDateFormat.parse(birthDate)
            outputDateFormat.format(date)       // например, "1 сентября 2003"
        } catch (e: Exception) {
            // если формат неожиданно другой — просто вернём как есть
            birthDate
        }
    }


    fun replacePlaceholdersApp(document: XWPFDocument, studentName: String, birthDate: String) {
        // 1) Считываем текущее numberCert


        // 2) Разбиваем ФИО
        val parts = studentName.split(" ")
        val lastName = parts.getOrElse(0) { "" }
        val firstName = parts.getOrElse(1) { "" }
        val patronymicAndOther = parts.drop(2).joinToString(" ")
        // Преобразуем дату рождения в нужный формат
        val formattedBirthDate = formatBirthDate(birthDate)
        // 3) Готовим словарь замен



        val placeholders = mapOf(
                "Фамилия"  to lastName,
                "Имя"      to firstName,
                "Отчество" to patronymicAndOther,
                "нмрдп"    to numberCert.toString(),
                "ДР"       to formattedBirthDate
        )

        // 4) Делаем глобальный replace по всему XML
        replaceInFullXml(document, placeholders)
    }

    /**
     * Полная «грубая» замена: берём XML документа, делаем replace и записываем назад.
     */
    fun replaceInFullXml(document: XWPFDocument, placeholders: Map<String, String>) {
        // Получаем корневой объект XML
        val ctDoc = document.document

        // «Сырый» XML
        val originalXml = ctDoc.xmlText()

        // Пробегаемся по всем плейсхолдерам и делаем замену
        var newXml = originalXml
        for ((ph, value) in placeholders) {
            newXml = newXml.replace(ph, value)
        }

        // Парсим результат обратно в CTDocument
        val newCTDoc = CTDocument1.Factory.parse(newXml)

        // «Заливаем» обновлённый XML обратно в текущий документ
        ctDoc.set(newCTDoc)
    }

    fun loadSubjectOrderFromExcel(excelFile: File): List<String> {
        FileInputStream(excelFile).use { fis ->
            XSSFWorkbook(fis).use { wb ->
                val sheet = wb.getSheet("План") ?: return emptyList()

                // 1) Найти ячейку со строкой "Наименование"
                var headerRowIdx = -1
                var nameColIdx = -1
                for (rowIdx in 0..sheet.lastRowNum) {
                    val row = sheet.getRow(rowIdx) ?: continue
                    for (cell in row) {
                        if (cell.stringCellValue.trim().equals("Наименование", ignoreCase = true)) {
                            headerRowIdx = rowIdx
                            nameColIdx = cell.columnIndex
                            break
                        }
                    }
                    if (headerRowIdx >= 0) break
                }
                if (headerRowIdx < 0) return emptyList()

                // 2) Собирать предметы от headerRowIdx + 3 до последней строки
                val subjects = mutableListOf<String>()
                val startRow = headerRowIdx + 3
                for (rowIdx in startRow..sheet.lastRowNum) {
                    val row = sheet.getRow(rowIdx) ?: continue
                    val cell = row.getCell(nameColIdx) ?: continue
                    val subj = cell.stringCellValue.trim()
                    if (subj.isNotBlank()) {
                        subjects += subj
                    }
                    // если subj.isBlank() — просто пропускаем, но не прерываем цикл
                }

                return subjects
            }
        }
    }

    // ------------------------------------------------------------------------

    private fun updateGradesInDocument(
        document: XWPFDocument,
        grades: Map<String, List<String>>,
        unmatchedSubjects: MutableList<String>,
        finalMapping: Map<String, String>,
        creditUnitsMap: Map<String, Double>
    ) {
        // 1. Загружаем эталонные предметы из учебного плана
        val excelFile = File(educationPlanPathTextField.text)
        val planSubjects: List<String> = loadSubjectOrderFromExcel(excelFile)

        // 2. Строим карту vedomostSubject -> canonicalPlanSubject (если похожесть >= 0.9)
        val mapping = mutableMapOf<String, String>()
        val vedomostSubjects = grades.keys

        val THRESHOLD = 0.9

        for (vedSubj in vedomostSubjects) {
            var bestMatch: String? = null
            var bestScore = 0.0

            for (planSubj in planSubjects) {
                val score = stringSimilarity(vedSubj, planSubj)
                if (score > bestScore) {
                    bestScore = score
                    bestMatch = planSubj
                }
            }

            if (bestMatch != null && bestScore >= THRESHOLD) {
                // считаем, что этот предмет соответствует эталону из учебного плана
                mapping[vedSubj] = bestMatch!!
            } else {
                // не нашли достойного совпадения — запоминаем как unmatched
                unmatchedSubjects.add(vedSubj)
            }
        }

        // 3. Нормализуем карты grades и creditUnits под канонические имена
        val normalizedGrades = mutableMapOf<String, MutableList<String>>()
        val normalizedCredits = mutableMapOf<String, Double>()

        for ((vedSubj, gradeList) in grades) {
            val canonical = mapping[vedSubj] ?: vedSubj  // если нет совпадения >= 90% — оставляем как есть

            val dstGrades = normalizedGrades.getOrPut(canonical) { mutableListOf() }
            dstGrades.addAll(gradeList)

            val cu = creditUnitsMap[vedSubj] ?: 0.0
            normalizedCredits[canonical] = (normalizedCredits[canonical] ?: 0.0) + cu
        }

        // 4. Собираем orderedGrades в порядке учебного плана, затем — хвост
        val orderedGrades = LinkedHashMap<String, List<String>>().apply {
            // сначала — предметы, которые есть в плане и в нормализованных оценках
            for (subject in planSubjects) {
                normalizedGrades[subject]?.let { put(subject, it) }
            }
            // затем — все остальные (которых нет в плане, но есть в ведомости)
            for ((subject, list) in normalizedGrades) {
                if (subject !in this) {
                    put(subject, list)
                }
            }
        }
        // Переиспользуем одно имя для удобства
        val canonicalCreditUnitsMap = normalizedCredits

        // !!! ВАЖНО: дальше по функции вместо старого creditUnitsMap
        // нужно использовать normalizedCredits как источник зачётных единиц
        // ...

        // Ищем таблицы по первой ячейке
        var table1: XWPFTable? = null
        var table2: XWPFTable? = null
        for (table in document.tables) {
            val firstCellText = table.getRow(0)?.getCell(0)?.text?.trim()
            when (firstCellText) {
                "Таблица1" -> table1 = table
                "Таблица2" -> table2 = table
            }
        }
        if (table1 == null) {
            // Если таблица "Таблица1" не найдена, выходим
            return
        }

        // Сортируем предметы по категориям
        val category1 = mutableListOf<String>()
        val category2 = mutableListOf<String>()
        val category3 = mutableListOf<String>()
        val nonCategorySubjects = mutableListOf<String>() // Для предметов, не попадающих в категории

        var totalCategory1Credits = 0.0
        var totalCategory2Credits = 0.0
        var totalCategory3Credits = 0.0
        var totalCredits = 0.0

        orderedGrades.keys.forEach { subject ->
            val creditUnits = creditUnitsMap[subject] ?: 0.0
            totalCredits += creditUnits

            when {
                // Проверка на категории только для бакалавров
                isBachelor && subject.contains("практика (") -> {
                    category1.add(subject)
                    totalCategory1Credits += creditUnits
                }
                isBachelor && (subject == "Государственный экзамен" || subject == "Защита дипломной работы" || subject == "Защита магистерской диссертации" || subject=="Государственная итоговая аттестация") -> {
                    category2.add(subject)
                    totalCategory2Credits += creditUnits
                }
                isBachelor && subject.startsWith("Курсовая работа") -> {
                    category3.add(subject)
                    totalCategory3Credits += creditUnits
                }
                isBachelor && subject==("в том числе объем контактной работы обучающихся во взаимодействии с преподавателем в академических часах") -> {
                    category3.add(subject)
                    totalCredits-=creditUnits
                }
                else -> {
                    nonCategorySubjects.add(subject) // Предметы, не попадающие в категории
                }
            }
        }

        // Заполняем таблицу 1 предметами без категорий (ограничение по 51)
        nonCategorySubjects.take(overflowSbjct.text.toIntOrNull()!!).forEach { subject ->
            val gradeList = orderedGrades[subject] ?: emptyList()
            val lastNumericGrade = gradeList.lastOrNull {
                it == "3" || it == "4" || it == "5" || it == "3.0" || it == "4.0" || it == "5.0"
            }
            val gradeText = if (lastNumericGrade != null) {
                when (lastNumericGrade) {
                    "5", "5.0" -> "отлично"
                    "4", "4.0" -> "хорошо"
                    "3", "3.0" -> "удовлетворительно"
                    else -> "неизвестно"
                }
            } else if (gradeList.contains("+")) {
                "зачтено"
            } else {
                "неизвестно"
            }

            val row = table1.createRow()
            setCellTextWithFormatting(row.getCell(0), subject, ParagraphAlignment.LEFT)
            setCellTextWithFormatting(row.getCell(1), "${creditUnitsMap[subject]?.toString()?.let { if (it.endsWith(".0")) it.dropLast(2) else it }} з.е.", ParagraphAlignment.CENTER)
            setCellTextWithFormatting(row.getCell(2), gradeText, ParagraphAlignment.CENTER)
        }

        // Если предметов больше 51, то добавляем оставшиеся в таблицу 2
        if (nonCategorySubjects.size > overflowSbjct.text.toIntOrNull()!!) {
            nonCategorySubjects.drop(overflowSbjct.text.toIntOrNull()!!).forEach { subject ->
                val gradeList = orderedGrades[subject] ?: emptyList()
                val lastNumericGrade = gradeList.lastOrNull {
                    it == "3" || it == "4" || it == "5" || it == "3.0" || it == "4.0" || it == "5.0"
                }
                val gradeText = if (lastNumericGrade != null) {
                    when (lastNumericGrade) {
                        "5", "5.0" -> "отлично"
                        "4", "4.0" -> "хорошо"
                        "3", "3.0" -> "удовлетворительно"
                        else -> "неизвестно"
                    }
                } else if (gradeList.contains("+")) {
                    "зачтено"
                } else {
                    "неизвестно"
                }

                val row = table2!!.createRow()
                setCellTextWithFormatting(row.getCell(0), subject, ParagraphAlignment.LEFT)
                setCellTextWithFormatting(row.getCell(1), "${creditUnitsMap[subject]?.toString()?.let { if (it.endsWith(".0")) it.dropLast(2) else it }} з.е.", ParagraphAlignment.CENTER)
                setCellTextWithFormatting(row.getCell(2), gradeText, ParagraphAlignment.CENTER)
            }
        }

        // Удаляем первую служебную строку после добавления всех новых строк


        // Вставляем категориальные предметы в конец таблицы с нужными шапками
        if (isBachelor) {
            // Категория 1 - добавление в таблицу 1 или 2
            if (nonCategorySubjects.size >= overflowSbjct.text.toIntOrNull()!!) {
                // Категория 1 в таблице 2
                val category1HeaderRow = table2!!.createRow()
                setCellTextWithFormatting(category1HeaderRow.getCell(0), "Практики", ParagraphAlignment.LEFT)
                setCellTextWithFormatting(
                    category1HeaderRow.getCell(1),
                    "${totalCategory1Credits?.toString()?.let { if (it.endsWith(".0")) it.dropLast(2) else it}} з.е.",
                    ParagraphAlignment.CENTER
                )
                setCellTextWithFormatting(category1HeaderRow.getCell(2), "x", ParagraphAlignment.CENTER)

                val category1DetailRow = table2.createRow()
                setCellTextWithFormatting(category1DetailRow.getCell(0), "в том числе:", ParagraphAlignment.LEFT)
                setCellTextWithFormatting(category1DetailRow.getCell(1), "", ParagraphAlignment.CENTER)
                setCellTextWithFormatting(category1DetailRow.getCell(2), "", ParagraphAlignment.CENTER)

                category1.forEach { subject ->
                    val creditUnits = creditUnitsMap[subject] ?: 0.0
                    val row = table2!!.createRow()
                    setCellTextWithFormatting(
                        row.getCell(0),
                        subject,
                        ParagraphAlignment.LEFT
                    )
                    setCellTextWithFormatting(row.getCell(1),  "${creditUnits?.toString()?.let { if (it.endsWith(".0")) it.dropLast(2) else it}} з.е.", ParagraphAlignment.CENTER)

                    val gradeList = orderedGrades[subject] ?: emptyList()
                    val lastNumericGrade = gradeList.lastOrNull {
                        it == "3" || it == "4" || it == "5" || it == "3.0" || it == "4.0" || it == "5.0"
                    }
                    val gradeText = if (lastNumericGrade != null) {
                        when (lastNumericGrade) {
                            "5", "5.0" -> "отлично"
                            "4", "4.0" -> "хорошо"
                            "3", "3.0" -> "удовлетворительно"
                            else -> "неизвестно"
                        }
                    } else if (gradeList.contains("+")) {
                        "зачтено"
                    } else {
                        "неизвестно"
                    }
                    setCellTextWithFormatting(row.getCell(2), "$gradeText", ParagraphAlignment.CENTER)
                }
            } else {
                val category1HeaderRow = table1!!.createRow()
                setCellTextWithFormatting(category1HeaderRow.getCell(0), "Практики", ParagraphAlignment.LEFT)
                setCellTextWithFormatting(
                    category1HeaderRow.getCell(1),
                    "${totalCategory1Credits?.toString()?.let { if (it.endsWith(".0")) it.dropLast(2) else it}} з.е.",
                    ParagraphAlignment.CENTER
                )
                setCellTextWithFormatting(category1HeaderRow.getCell(2), "x", ParagraphAlignment.CENTER)

                val category1DetailRow = table1.createRow()
                setCellTextWithFormatting(category1DetailRow.getCell(0), "в том числе:", ParagraphAlignment.LEFT)
                setCellTextWithFormatting(category1DetailRow.getCell(1), "", ParagraphAlignment.CENTER)
                setCellTextWithFormatting(category1DetailRow.getCell(2), "", ParagraphAlignment.CENTER)

                category1.forEach { subject ->
                    val creditUnits = creditUnitsMap[subject] ?: 0.0
                    val row = table1!!.createRow()
                    setCellTextWithFormatting(
                        row.getCell(0),
                        subject,
                        ParagraphAlignment.LEFT
                    )
                    setCellTextWithFormatting(row.getCell(1), "${creditUnits?.toString()?.let { if (it.endsWith(".0")) it.dropLast(2) else it}} з.е.", ParagraphAlignment.CENTER)

                    val gradeList = orderedGrades[subject] ?: emptyList()
                    val lastNumericGrade = gradeList.lastOrNull {
                        it == "3" || it == "4" || it == "5" || it == "3.0" || it == "4.0" || it == "5.0"
                    }
                    val gradeText = if (lastNumericGrade != null) {
                        when (lastNumericGrade) {
                            "5", "5.0" -> "отлично"
                            "4", "4.0" -> "хорошо"
                            "3", "3.0" -> "удовлетворительно"
                            else -> "неизвестно"
                        }
                    } else if (gradeList.contains("+")) {
                        "зачтено"
                    } else {
                        "неизвестно"
                    }
                    setCellTextWithFormatting(row.getCell(2), "$gradeText", ParagraphAlignment.CENTER)
                }
            }
            if (nonCategorySubjects.size >= overflowSbjct.text.toIntOrNull()!!) {
                // Категория 2 в таблице 2
                val category2HeaderRow = table2!!.createRow()
                setCellTextWithFormatting(
                    category2HeaderRow.getCell(0),
                    category2.last(),
                    ParagraphAlignment.LEFT
                )
                val creditUnits = creditUnitsMap[category2.last()] ?: 0.0
                setCellTextWithFormatting(
                    category2HeaderRow.getCell(1),
                    "${creditUnits?.toString()?.let { if (it.endsWith(".0")) it.dropLast(2) else it}} з.е.",
                    ParagraphAlignment.CENTER
                )
                setCellTextWithFormatting(category2HeaderRow.getCell(2), "x", ParagraphAlignment.CENTER)

                val category2DetailRow = table2.createRow()
                setCellTextWithFormatting(category2DetailRow.getCell(0), "в том числе:", ParagraphAlignment.LEFT)
                setCellTextWithFormatting(category2DetailRow.getCell(1), "", ParagraphAlignment.CENTER)
                setCellTextWithFormatting(category2DetailRow.getCell(2), "", ParagraphAlignment.CENTER)
                category2.removeAt(category2.size - 1)
                category2.forEach { subject ->
                    val gradeList = orderedGrades[subject] ?: emptyList()
                    val lastNumericGrade = gradeList.lastOrNull {
                        it == "3" || it == "4" || it == "5" || it == "3.0" || it == "4.0" || it == "5.0"
                    }
                    val gradeText = if (lastNumericGrade != null) {
                        when (lastNumericGrade) {
                            "5", "5.0" -> "отлично"
                            "4", "4.0" -> "хорошо"
                            "3", "3.0" -> "удовлетворительно"
                            else -> "неизвестно"
                        }
                    } else if (gradeList.contains("+")) {
                        "зачтено"
                    } else {
                        "неизвестно"
                    }

                    if(subject=="Защита дипломной работы"){
                        val row = table2.createRow()
                        setCellTextWithFormatting(row.getCell(0), "выпускная квалификационная работа (бакалаврская работа)", ParagraphAlignment.LEFT)
                        setCellTextWithFormatting(row.getCell(1), "", ParagraphAlignment.CENTER)
                        setCellTextWithFormatting(row.getCell(2), "", ParagraphAlignment.CENTER)
                    }
                    else{
                        if(subject=="Защита магистерской диссертации"){
                            val row = table2.createRow()
                            setCellTextWithFormatting(row.getCell(0), "выпускная квалификационная работа (магистерская диссертация)", ParagraphAlignment.LEFT)
                            setCellTextWithFormatting(row.getCell(1), "", ParagraphAlignment.CENTER)
                            setCellTextWithFormatting(row.getCell(2), "", ParagraphAlignment.CENTER)
                        }
                    }
                    val row = table2.createRow()
                    setCellTextWithFormatting(row.getCell(0), subject, ParagraphAlignment.LEFT)
                    setCellTextWithFormatting(row.getCell(1), "x", ParagraphAlignment.CENTER)
                    setCellTextWithFormatting(row.getCell(2), "$gradeText", ParagraphAlignment.CENTER)
                }
            } else {
                val category2HeaderRow = table1!!.createRow()
                setCellTextWithFormatting(
                    category2HeaderRow.getCell(0),
                    category2.last(),
                    ParagraphAlignment.LEFT
                )
                val creditUnits = creditUnitsMap[category2.last()] ?: 0.0
                setCellTextWithFormatting(
                    category2HeaderRow.getCell(1),
                    "${creditUnits?.toString()?.let { if (it.endsWith(".0")) it.dropLast(2) else it}} з.е.",
                    ParagraphAlignment.CENTER
                )
                setCellTextWithFormatting(category2HeaderRow.getCell(2), "x", ParagraphAlignment.CENTER)

                val category2DetailRow = table1.createRow()
                setCellTextWithFormatting(category2DetailRow.getCell(0), "в том числе:", ParagraphAlignment.LEFT)
                setCellTextWithFormatting(category2DetailRow.getCell(1), "", ParagraphAlignment.CENTER)
                setCellTextWithFormatting(category2DetailRow.getCell(2), "", ParagraphAlignment.CENTER)
                category2.removeAt(category2.size - 1)
                category2.forEach { subject ->
                    val gradeList = orderedGrades[subject] ?: emptyList()
                    val lastNumericGrade = gradeList.lastOrNull {
                        it == "3" || it == "4" || it == "5" || it == "3.0" || it == "4.0" || it == "5.0"
                    }
                    val gradeText = if (lastNumericGrade != null) {
                        when (lastNumericGrade) {
                            "5", "5.0" -> "отлично"
                            "4", "4.0" -> "хорошо"
                            "3", "3.0" -> "удовлетворительно"
                            else -> "неизвестно"
                        }
                    } else if (gradeList.contains("+")) {
                        "зачтено"
                    } else {
                        "неизвестно"
                    }
                    println("test" + subject)
                    if(subject=="Защита дипломной работы"){
                        val row = table1.createRow()
                        setCellTextWithFormatting(row.getCell(0), "выпускная квалификационная работа (бакалаврская работа)", ParagraphAlignment.LEFT)
                        setCellTextWithFormatting(row.getCell(1), "", ParagraphAlignment.CENTER)
                        setCellTextWithFormatting(row.getCell(2), "", ParagraphAlignment.CENTER)
                    }
                    else{
                        if(subject=="Защита магистерской диссертации"){
                            val row = table1.createRow()
                            setCellTextWithFormatting(row.getCell(0), "выпускная квалификационная работа (магистерская диссертация)", ParagraphAlignment.LEFT)
                            setCellTextWithFormatting(row.getCell(1), "", ParagraphAlignment.CENTER)
                            setCellTextWithFormatting(row.getCell(2), "", ParagraphAlignment.CENTER)
                        }
                    }
                    val row = table1.createRow()
                    setCellTextWithFormatting(row.getCell(0), subject, ParagraphAlignment.LEFT)
                    setCellTextWithFormatting(row.getCell(1), "x", ParagraphAlignment.CENTER)
                    setCellTextWithFormatting(row.getCell(2), "$gradeText", ParagraphAlignment.CENTER)
                }
            }

            // Категория 3 - добавление в таблицу 1 или 2
            if (nonCategorySubjects.size >= overflowSbjct.text.toIntOrNull()!!) {
                // Категория 3 в таблице 2
                val category3HeaderRow = table2!!.createRow()
                setCellTextWithFormatting(
                    category3HeaderRow.getCell(0),
                    "Объем образовательной программы",
                    ParagraphAlignment.LEFT
                )
                val formattedCredits = totalCredits
                        ?.let { String.format("%.1f", it) }        // округляем до 1 знака
                        ?.replace(Regex("[.,]0$"), "")              // убираем окончание ".0" или ",0"

                setCellTextWithFormatting(
                        category3HeaderRow.getCell(1),
                        "$formattedCredits з.е.",
                        ParagraphAlignment.CENTER
                )
                setCellTextWithFormatting(category3HeaderRow.getCell(2), "x", ParagraphAlignment.CENTER)

                val category3DetailRow = table2.createRow()
                setCellTextWithFormatting(
                    category3DetailRow.getCell(0),
                    "${category3.last()}",
                    ParagraphAlignment.LEFT
                )
                val creditUnits = creditUnitsMap[category3.last()] ?: 0.0
                setCellTextWithFormatting(category3DetailRow.getCell(1), "${creditUnits?.toString()?.let { if (it.endsWith(".0")) it.dropLast(2) else it.replace('.',',')}} ак. час.", ParagraphAlignment.CENTER)
                category3.removeAt(category3.size - 1)
                setCellTextWithFormatting(category3DetailRow.getCell(2), "x", ParagraphAlignment.CENTER)

                val category3HeaderRow2 = table2.createRow()
                setCellTextWithFormatting(
                    category3HeaderRow2.getCell(0),
                    "Курсовые работы (проекты):",
                    ParagraphAlignment.LEFT
                )
                setCellTextWithFormatting(category3HeaderRow2.getCell(1), "", ParagraphAlignment.CENTER)
                setCellTextWithFormatting(category3HeaderRow2.getCell(2), "", ParagraphAlignment.CENTER)

                // Заполняем список курсовых работ с корректировкой названия
                category3.forEachIndexed { index, subject ->
                    val adjustedSubject = if (subject.startsWith("Курсовая работа")) {
                        val newName = subject.split(" ").drop(1).drop(1).joinToString(" ")
                        "${newName} курсовая${index + 1}"
                    } else {
                        subject
                    }
                    val row = table2.createRow()
                    setCellTextWithFormatting(row.getCell(0), adjustedSubject, ParagraphAlignment.LEFT)
                    setCellTextWithFormatting(row.getCell(1), "", ParagraphAlignment.CENTER)

                    val gradeList = orderedGrades[subject] ?: emptyList()
                    val lastNumericGrade = gradeList.lastOrNull {
                        it == "3" || it == "4" || it == "5" || it == "3.0" || it == "4.0" || it == "5.0"
                    }
                    val gradeText = if (lastNumericGrade != null) {
                        when (lastNumericGrade) {
                            "5", "5.0" -> "отлично"
                            "4", "4.0" -> "хорошо"
                            "3", "3.0" -> "удовлетворительно"
                            else -> "неизвестно"
                        }
                    } else if (gradeList.contains("+")) {
                        "зачтено"
                    } else {
                        "неизвестно"
                    }
                    setCellTextWithFormatting(row.getCell(2), "$gradeText", ParagraphAlignment.CENTER)
                }
            } else {
                val category3HeaderRow = table1!!.createRow()
                setCellTextWithFormatting(
                    category3HeaderRow.getCell(0),
                    "Объем образовательной программы",
                    ParagraphAlignment.LEFT
                )
                val formattedCredits = totalCredits
                        ?.let { String.format("%.1f", it) }        // округляем до 1 знака
                        ?.replace(Regex("[.,]0$"), "")              // убираем окончание ".0" или ",0"

                setCellTextWithFormatting(
                        category3HeaderRow.getCell(1),
                        "$formattedCredits з.е.",
                        ParagraphAlignment.CENTER
                )
                setCellTextWithFormatting(category3HeaderRow.getCell(2), "x", ParagraphAlignment.CENTER)

                val category3DetailRow = table1.createRow()
                setCellTextWithFormatting(
                    category3DetailRow.getCell(0),
                    "${category3.last()}",
                    ParagraphAlignment.LEFT
                )
                val creditUnits = creditUnitsMap[category3.last()] ?: 0.0
                setCellTextWithFormatting(category3DetailRow.getCell(1), "${creditUnits?.toString()?.let { if (it.endsWith(".0")) it.dropLast(2) else it.replace('.',',')}} ак. час.", ParagraphAlignment.CENTER)
                category3.removeAt(category3.size - 1)
                setCellTextWithFormatting(category3DetailRow.getCell(2), "x", ParagraphAlignment.CENTER)

                val category3HeaderRow2 = table1.createRow()
                setCellTextWithFormatting(
                    category3HeaderRow2.getCell(0),
                    "Курсовые работы (проекты):",
                    ParagraphAlignment.LEFT
                )
                setCellTextWithFormatting(category3HeaderRow2.getCell(1), "", ParagraphAlignment.CENTER)
                setCellTextWithFormatting(category3HeaderRow2.getCell(2), "", ParagraphAlignment.CENTER)

                // Заполняем список курсовых работ с корректировкой названия
                category3.forEachIndexed { index, subject ->
                    val adjustedSubject = if (subject.startsWith("Курсовая работа")) {
                        val newName = subject.split(" ").drop(1).drop(1).joinToString(" ")
                        "${newName} курсовая${index + 1}"
                    } else {
                        subject
                    }
                    val row = table1.createRow()
                    setCellTextWithFormatting(row.getCell(0), adjustedSubject, ParagraphAlignment.LEFT)
                    setCellTextWithFormatting(row.getCell(1), "", ParagraphAlignment.CENTER)

                    val gradeList = orderedGrades[subject] ?: emptyList()
                    val lastNumericGrade = gradeList.lastOrNull {
                        it == "3" || it == "4" || it == "5" || it == "3.0" || it == "4.0" || it == "5.0"
                    }
                    val gradeText = if (lastNumericGrade != null) {
                        when (lastNumericGrade) {
                            "5", "5.0" -> "отлично"
                            "4", "4.0" -> "хорошо"
                            "3", "3.0" -> "удовлетворительно"
                            else -> "неизвестно"
                        }
                    } else if (gradeList.contains("+")) {
                        "зачтено"
                    } else {
                        "неизвестно"
                    }
                    setCellTextWithFormatting(row.getCell(2), "$gradeText", ParagraphAlignment.CENTER)
                }
            }
        }
        removeFirstRow(table1)
        if (table2 != null) {
            removeFirstRow(table2)
        }
    }

    /**
     * Удаляет первую строку таблицы.
     */
    private fun removeFirstRow(table: XWPFTable) {
        if (table.numberOfRows > 0) {
            table.removeRow(0)
        }
    }


    /**
     * Устанавливает текст в ячейке с форматированием: шрифт Times New Roman, размер 11, и заданным выравниванием.
     */
    private fun setCellTextWithFormatting(
        cell: XWPFTableCell,
        text: String,
        alignment: ParagraphAlignment = ParagraphAlignment.LEFT
    ) {
        while (cell.paragraphs.isNotEmpty()) {
            cell.removeParagraph(0)
        }
        val paragraph = cell.addParagraph()
        paragraph.alignment = alignment
        val run = paragraph.createRun()
        run.fontFamily = "Times New Roman"
        run.fontSize = 11
        run.setText(text)
    }

    /**
     * Удаляет заданную таблицу из документа.
     */
    private fun removeTableFromDocument(document: XWPFDocument, tableToRemove: XWPFTable) {
        val bodyElements = document.bodyElements
        for (i in bodyElements.indices) {
            if (bodyElements[i] is XWPFTable && bodyElements[i] == tableToRemove) {
                document.removeBodyElement(i)
                break
            }
        }
    }


    // Вспомогательный метод для замены текста
    private fun replaceTextInParagraph(paragraph: XWPFParagraph, textToReplace: String, replacementText: String) {
        paragraph.runs.forEach { run ->
            val runText = run.text()
            if (runText.contains(textToReplace)) {
                val newText = runText.replace(textToReplace, replacementText)
                run.setText(newText, 0)
            }
        }
    }

    // ----------------------------------------------
// Функции для оценки похожести строк
// ----------------------------------------------
    private fun levenshteinDistance(a: String, b: String): Int {
        if (a == b) return 0
        if (a.isEmpty()) return b.length
        if (b.isEmpty()) return a.length

        val v0 = IntArray(b.length + 1) { it }   // 0..lenB
        val v1 = IntArray(b.length + 1)

        for (i in a.indices) {
            v1[0] = i + 1
            for (j in b.indices) {
                val cost = if (a[i].equals(b[j], ignoreCase = true)) 0 else 1
                v1[j + 1] = minOf(
                    v1[j] + 1,        // вставка
                    v0[j + 1] + 1,    // удаление
                    v0[j] + cost      // замена
                )
            }
            // копируем v1 → v0
            for (j in 0..b.length) {
                v0[j] = v1[j]
            }
        }
        return v0[b.length]
    }

    /**
     * Нормализованная похожесть строк от 0.0 до 1.0
     * 1.0 — строки совпадают, 0.9 — «совпадают на 90%».
     */
    private fun stringSimilarity(a: String, b: String): Double {
        val aNorm = a.lowercase().trim()
        val bNorm = b.lowercase().trim()
        if (aNorm.isEmpty() && bNorm.isEmpty()) return 1.0
        if (aNorm.isEmpty() || bNorm.isEmpty()) return 0.0

        val dist = levenshteinDistance(aNorm, bNorm)
        val maxLen = maxOf(aNorm.length, bNorm.length)
        return 1.0 - dist.toDouble() / maxLen.toDouble()
    }

    // ------------------------------------------------------------------------
    // Универсальный метод для чтения значения ячейки Excel
    // ------------------------------------------------------------------------
    private fun getCellValueAsString(cell: Cell?): String {
        if (cell == null) return ""
        return when (cell.cellType) {
            CellType.STRING -> cell.stringCellValue ?: ""
            CellType.NUMERIC -> cell.numericCellValue.toString()
            CellType.BOOLEAN -> cell.booleanCellValue.toString()
            CellType.FORMULA -> when (cell.cachedFormulaResultType) {
                CellType.NUMERIC -> cell.numericCellValue.toString()
                CellType.STRING -> cell.richStringCellValue.toString()
                else -> ""
            }
            else -> ""
        }
    }
}