package com.example.diplomagen

// Модель для отображения предметов из шаблона
// и для ручного сопоставления с предметами из Excel
data class MatchingSubject(
        var docxSubject: String,    // Предмет из docx
        var xlsxSubject: String? = null // Предмет из Excel, который пользователь выбрал
)