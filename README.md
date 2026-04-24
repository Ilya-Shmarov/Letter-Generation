# Генератор писем DOCX

Учебный проект для лабораторной работы по автоматической генерации писем в формате `DOCX` с использованием `WPF` и `DocumentFormat.OpenXml`.

## Что делает приложение

- принимает данные письма через форму;
- берёт шаблон `Templates/LetterTemplate.docx`;
- подставляет значения вместо плейсхолдеров;
- сохраняет новый `.docx` в папку `Output` или в выбранную пользователем директорию.

## Стек

- `C#`
- `WPF`
- `DocumentFormat.OpenXml`
- `.NET 9`

## Поддерживаемые плейсхолдеры

- `{RECIPIENT_POST}`
- `{RECIPIENT_NAME}`
- `{RECIPIENT_ORG}`
- `{LETTER_DATE}`
- `{LETTER_NUMBER}`
- `{LETTER_SUBJECT}`
- `{LETTER_BODY}`
- `{SENDER_NAME}`
- `{SENDER_POST}`
- `{CONTACT_INFO}`

## Запуск

```powershell
cd .\LetterGenerator
dotnet restore
dotnet build
dotnet run
```

## Структура

- `LetterGenerator/Models/LetterData.cs` - модель пользовательских данных.
- `LetterGenerator/Services/DocxTemplateService.cs` - логика копирования шаблона и замены плейсхолдеров.
- `LetterGenerator/Templates/LetterTemplate.docx` - шаблон письма.
- `LetterGenerator/Output/` - папка для сгенерированных файлов.

## Проверка результата

1. Запустить приложение.
2. Заполнить форму.
3. Нажать `Сгенерировать документ`.
4. Открыть итоговый `.docx` и убедиться, что плейсхолдеры заменены.
5. Проверить, что исходный шаблон не изменился.

## GitHub

Проект должен быть загружен в GitHub-репозиторий вместе с исходным кодом, шаблоном, `README.md` и `agents.md`.
