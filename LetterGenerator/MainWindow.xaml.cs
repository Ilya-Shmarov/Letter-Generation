using System.Diagnostics;
using System.IO;
using System.Windows;
using LetterGenerator.Models;
using LetterGenerator.Services;
using Microsoft.Win32;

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

        OutputDirectoryTextBox.Text = _outputDirectory;
        TemplatePathTextBlock.Text = $"Шаблон: {_templatePath}";
        LetterDatePicker.SelectedDate = new DateTime(2003, 9, 1);

        HeaderDateTextBox.Text = "01-09-2003";
        HeaderTimeTextBox.Text = "10:17";
        HeaderDurationTextBox.Text = "0:12";
        HeaderFromNameTextBox.Text = "INEX";
        HeaderFromNumberTextBox.Text = "2280979";
        HeaderToNumberTextBox.Text = "2381529";
        HeaderPageTextBox.Text = "01/01";

        SenderCompanyMarkTextBox.Text = "ИНБ";
        SenderCompanyTypeTextBox.Text = "Акционерный коммерческий банк";
        SenderCompanyNameTextBox.Text = "«ИНЕКСБАНК»";
        SenderAddressLineTextBox.Text = "ул. Лубянка, 10, стр. 2";
        SenderCityLineTextBox.Text = "Москва, Россия, 120440";
        SenderPhoneTextBox.Text = "тел. (095) 228 09 78";
        SenderFaxTextBox.Text = "факс 228 09 79";
        SenderEmailTextBox.Text = "ineks@msk.ru";

        RecipientPostTextBox.Text = "Генеральному директору";
        RecipientOrganizationTextBox.Text = "ООО \"Художественная школа имени Репина\"";
        RecipientNameTextBox.Text = "И.К. Стрешневу";
        RecipientFaxTextBox.Text = "факс 238 15 29";

        LetterNumberTextBox.Text = "1 - 5/29";
        ReferenceNumberTextBox.Text = "________";
        ReferenceDateTextBox.Text = "________";
        GreetingTextBox.Text = "Уважаемый Игорь Корнеевич!";

        SenderPostTextBox.Text = "Конкурсный управляющий";
        SignatoryNameTextBox.Text = "А.В.Ростовцев";
        ContactPersonTextBox.Text = "Сокурова Нина Георгиевна";
        ContactPhoneTextBox.Text = "228 09 81";

        LetterBodyTextBox.Text =
            "Сообщаем Вам, что 00.00.2003 Арбитражным судом г. Москвы АКБ \"Инексбанк\" признан банкротом. Открыто конкурсное производство. ООО \"Художественная школа имени Репина\" является дебитором \"Инексбанка\" с суммой задолженности 500 000 (Пятьсот тысяч) руб. по кредитному договору от 00.00.1999 № 284-КД - 99.\r\n" +
            "Просим Вас письменно известить нас о сроках погашения долга до 00.00.2003.\r\n" +
            "В случае отказа мы будем вынуждены обратиться в судебные органы о принудительном взыскании задолженности.";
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
            SetStatus("Выбрана новая папка сохранения.", false);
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
            SetStatus("Документ успешно создан по макету из примера.", false);
        }
        catch (Exception exception)
        {
            _lastGeneratedFilePath = null;
            OpenFileButton.IsEnabled = false;
            GeneratedFilePathTextBlock.Text = string.Empty;
            SetStatus(exception.Message, true);
        }
    }

    private void OpenFileButton_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrWhiteSpace(_lastGeneratedFilePath) || !File.Exists(_lastGeneratedFilePath))
        {
            SetStatus("Готовый файл не найден. Сначала сгенерируйте документ заново.", true);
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

        return new LetterData
        {
            HeaderDate = ReadRequiredField(HeaderDateTextBox.Text, "дата в строке факса"),
            HeaderTime = ReadRequiredField(HeaderTimeTextBox.Text, "время в строке факса"),
            HeaderDuration = ReadRequiredField(HeaderDurationTextBox.Text, "длительность в строке факса"),
            HeaderFromName = ReadRequiredField(HeaderFromNameTextBox.Text, "поле FROM"),
            HeaderFromNumber = ReadRequiredField(HeaderFromNumberTextBox.Text, "номер отправителя"),
            HeaderToNumber = ReadRequiredField(HeaderToNumberTextBox.Text, "номер получателя"),
            HeaderPage = ReadRequiredField(HeaderPageTextBox.Text, "номер страницы"),
            SenderCompanyMark = ReadRequiredField(SenderCompanyMarkTextBox.Text, "марка отправителя"),
            SenderCompanyType = ReadRequiredField(SenderCompanyTypeTextBox.Text, "тип организации"),
            SenderCompanyName = ReadRequiredField(SenderCompanyNameTextBox.Text, "название фирмы"),
            SenderAddressLine = ReadRequiredField(SenderAddressLineTextBox.Text, "адрес отправителя"),
            SenderCityLine = ReadRequiredField(SenderCityLineTextBox.Text, "город и индекс"),
            SenderPhone = ReadRequiredField(SenderPhoneTextBox.Text, "телефон отправителя"),
            SenderFax = ReadRequiredField(SenderFaxTextBox.Text, "факс отправителя"),
            SenderEmail = ReadRequiredField(SenderEmailTextBox.Text, "email отправителя"),
            RecipientPost = ReadRequiredField(RecipientPostTextBox.Text, "должность адресата"),
            RecipientOrganization = ReadRequiredField(RecipientOrganizationTextBox.Text, "организация адресата"),
            RecipientName = ReadRequiredField(RecipientNameTextBox.Text, "ФИО адресата"),
            RecipientFax = ReadRequiredField(RecipientFaxTextBox.Text, "факс адресата"),
            LetterDate = (LetterDatePicker.SelectedDate ?? DateTime.Today).ToString("dd.MM.yyyy"),
            LetterNumber = ReadRequiredField(LetterNumberTextBox.Text, "номер письма"),
            ReferenceNumber = ReadRequiredField(ReferenceNumberTextBox.Text, "номер входящего письма"),
            ReferenceDate = ReadRequiredField(ReferenceDateTextBox.Text, "дата входящего письма"),
            Greeting = ReadRequiredField(GreetingTextBox.Text, "обращение"),
            LetterBody = ReadRequiredField(LetterBodyTextBox.Text, "основной текст письма"),
            SenderPost = ReadRequiredField(SenderPostTextBox.Text, "должность подписанта"),
            SignatoryName = ReadRequiredField(SignatoryNameTextBox.Text, "ФИО подписанта"),
            ContactPerson = ReadRequiredField(ContactPersonTextBox.Text, "контактное лицо"),
            ContactPhone = ReadRequiredField(ContactPhoneTextBox.Text, "контактный телефон"),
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
