using System.Diagnostics;
using System.IO;
using Microsoft.Win32;
using System.Windows;
using LetterGenerator.Models;
using LetterGenerator.Services;

namespace LetterGenerator;

public partial class MainWindow : Window
{
    private readonly DocxTemplateService _docxTemplateService = new();
    private readonly string _templatePath;
    private string _outputDirectory = string.Empty;
    private string? _lastGeneratedFilePath;

    public MainWindow()
    {
        InitializeComponent();
        _templatePath = Path.Combine(AppContext.BaseDirectory, "Templates", "LetterTemplate.docx");
        _outputDirectory = Path.Combine(AppContext.BaseDirectory, "Output");

        LetterDatePicker.SelectedDate = DateTime.Today;
        OutputDirectoryTextBox.Text = _outputDirectory;
        TemplatePathTextBlock.Text = _templatePath;

        RecipientPostTextBox.Text = "Генеральному директору";
        RecipientNameTextBox.Text = "Стрешневу И.К.";
        RecipientOrganizationTextBox.Text = "ООО \"Художественная школа имени Репина\"";
        LetterNumberTextBox.Text = "1-5/29";
        LetterSubjectTextBox.Text = "Уведомление о задолженности";
        LetterBodyTextBox.Text = "Сообщаем Вам, что по состоянию на текущую дату организация имеет задолженность перед банком в размере 500 000 рублей.\r\n\r\nПросим письменно известить нас о сроках погашения долга до 30.04.2026.\r\n\r\nВ случае отказа мы будем вынуждены обратиться в судебные органы для взыскания задолженности.";
        SenderNameTextBox.Text = "Сокурова Нина Георгиевна";
        SenderPostTextBox.Text = "Конкурсный управляющий";
        ContactInfoTextBox.Text = "Тел.: 228 09 81\r\nE-mail: office@example.com";
    }

    private void ChooseFolderButton_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFolderDialog
        {
            Title = "Выберите папку для сохранения готовых писем",
            InitialDirectory = Directory.Exists(_outputDirectory)
                ? _outputDirectory
                : Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
        };

        if (dialog.ShowDialog() == true)
        {
            _outputDirectory = dialog.FolderName;
            OutputDirectoryTextBox.Text = _outputDirectory;
            SetStatus("Выбрана новая папка сохранения.", isError: false);
        }
    }

    private void GenerateButton_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            var data = CollectAndValidateInput();
            EnsureOutputDirectoryIsWritable(_outputDirectory);

            var generatedPath = _docxTemplateService.GenerateDocument(data, _templatePath, _outputDirectory);
            _lastGeneratedFilePath = generatedPath;
            GeneratedFilePathTextBlock.Text = generatedPath;
            OpenFileButton.IsEnabled = true;
            SetStatus("Документ успешно создан.", isError: false);
        }
        catch (Exception exception)
        {
            OpenFileButton.IsEnabled = false;
            _lastGeneratedFilePath = null;
            GeneratedFilePathTextBlock.Text = string.Empty;
            SetStatus(exception.Message, isError: true);
        }
    }

    private void OpenFileButton_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrWhiteSpace(_lastGeneratedFilePath) || !File.Exists(_lastGeneratedFilePath))
        {
            SetStatus("Готовый файл не найден. Сначала сгенерируйте документ заново.", isError: true);
            OpenFileButton.IsEnabled = false;
            return;
        }

        Process.Start(new ProcessStartInfo
        {
            FileName = _lastGeneratedFilePath,
            UseShellExecute = true,
        });
    }

    private LetterData CollectAndValidateInput()
    {
        if (!File.Exists(_templatePath))
        {
            throw new FileNotFoundException("Шаблон LetterTemplate.docx не найден рядом с приложением.");
        }

        var recipientPost = ReadRequiredField(RecipientPostTextBox.Text, "должность адресата");
        var recipientName = ReadRequiredField(RecipientNameTextBox.Text, "ФИО адресата");
        var recipientOrganization = ReadRequiredField(RecipientOrganizationTextBox.Text, "организация адресата");
        var letterBody = ReadRequiredField(LetterBodyTextBox.Text, "текст письма");
        var senderName = ReadRequiredField(SenderNameTextBox.Text, "имя подписанта");

        return new LetterData
        {
            RecipientPost = recipientPost,
            RecipientName = recipientName,
            RecipientOrganization = recipientOrganization,
            LetterDate = (LetterDatePicker.SelectedDate ?? DateTime.Today).ToString("dd.MM.yyyy"),
            LetterNumber = string.IsNullOrWhiteSpace(LetterNumberTextBox.Text) ? "б/н" : LetterNumberTextBox.Text.Trim(),
            LetterSubject = string.IsNullOrWhiteSpace(LetterSubjectTextBox.Text) ? "Без темы" : LetterSubjectTextBox.Text.Trim(),
            LetterBody = letterBody,
            SenderName = senderName,
            SenderPost = string.IsNullOrWhiteSpace(SenderPostTextBox.Text) ? "Подпись" : SenderPostTextBox.Text.Trim(),
            ContactInfo = string.IsNullOrWhiteSpace(ContactInfoTextBox.Text) ? "Контактные данные не указаны" : ContactInfoTextBox.Text.Trim(),
        };
    }

    private static string ReadRequiredField(string? value, string fieldName)
    {
        if (!string.IsNullOrWhiteSpace(value))
        {
            return value.Trim();
        }

        throw new InvalidOperationException($"Заполните обязательное поле: {fieldName}.");
    }

    private static void EnsureOutputDirectoryIsWritable(string directoryPath)
    {
        Directory.CreateDirectory(directoryPath);
        var probeFilePath = Path.Combine(directoryPath, $"{Guid.NewGuid():N}.tmp");

        try
        {
            File.WriteAllText(probeFilePath, "write-check");
        }
        catch (UnauthorizedAccessException)
        {
            throw new InvalidOperationException("Недостаточно прав для записи в выбранную папку.");
        }
        catch (DirectoryNotFoundException)
        {
            throw new InvalidOperationException("Выбранная папка сохранения не найдена.");
        }
        catch (IOException)
        {
            throw new InvalidOperationException("Не удалось проверить папку сохранения. Проверьте, не занята ли она другим процессом.");
        }
        finally
        {
            if (File.Exists(probeFilePath))
            {
                File.Delete(probeFilePath);
            }
        }
    }

    private void SetStatus(string message, bool isError)
    {
        StatusTextBlock.Text = message;
        StatusTextBlock.Foreground = isError
            ? System.Windows.Media.Brushes.IndianRed
            : System.Windows.Media.Brushes.DarkOliveGreen;
    }
}
