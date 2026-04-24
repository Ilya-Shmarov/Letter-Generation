using System.IO;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using LetterGenerator.Models;

namespace LetterGenerator.Services;

public sealed class DocxTemplateService
{
    private static readonly string[] RequiredPlaceholders =
    [
        "{HEADER_DATE}",
        "{HEADER_TIME}",
        "{HEADER_DURATION}",
        "{HEADER_FROM_NAME}",
        "{HEADER_FROM_NUMBER}",
        "{HEADER_TO_NUMBER}",
        "{HEADER_PAGE}",
        "{SENDER_COMPANY_MARK}",
        "{SENDER_COMPANY_TYPE}",
        "{SENDER_COMPANY_NAME}",
        "{SENDER_ADDRESS_LINE}",
        "{SENDER_CITY_LINE}",
        "{SENDER_PHONE}",
        "{SENDER_FAX}",
        "{SENDER_EMAIL}",
        "{RECIPIENT_POST}",
        "{RECIPIENT_ORG}",
        "{RECIPIENT_NAME}",
        "{RECIPIENT_FAX}",
        "{LETTER_DATE}",
        "{LETTER_NUMBER}",
        "{REFERENCE_NUMBER}",
        "{REFERENCE_DATE}",
        "{GREETING}",
        "{LETTER_BODY}",
        "{LETTER_BODY_LINE_2}",
        "{LETTER_BODY_LINE_3}",
        "{SENDER_POST}",
        "{SIGNATORY_NAME}",
        "{CONTACT_PERSON}",
        "{CONTACT_PHONE}",
    ];

    private static readonly Regex PlaceholderRegex = new(@"\{[A-Z0-9_]+\}", RegexOptions.Compiled);

    public string GenerateDocument(LetterData data, string templatePath, string outputDirectory)
    {
        if (!File.Exists(templatePath))
        {
            throw new FileNotFoundException("Шаблон документа не найден.", templatePath);
        }

        Directory.CreateDirectory(outputDirectory);

        var fileName = $"Letter_{DateTime.Now:yyyyMMdd_HHmmss_fff}.docx";
        var resultPath = Path.Combine(outputDirectory, fileName);
        File.Copy(templatePath, resultPath, overwrite: false);

        var replacements = BuildReplacements(data);

        using var document = WordprocessingDocument.Open(resultPath, true);
        var mainPart = document.MainDocumentPart
            ?? throw new InvalidOperationException("В документе отсутствует основная часть.");
        var mainDocument = mainPart.Document
            ?? throw new InvalidOperationException("В документе отсутствует содержимое.");

        EnsureTemplateMatches(mainDocument, mainPart);
        ProcessRoot(mainDocument.Body, replacements);

        foreach (var headerPart in mainPart.HeaderParts)
        {
            var header = headerPart.Header;
            ProcessRoot(header, replacements);
            header?.Save();
        }

        foreach (var footerPart in mainPart.FooterParts)
        {
            var footer = footerPart.Footer;
            ProcessRoot(footer, replacements);
            footer?.Save();
        }

        mainDocument.Save();
        return resultPath;
    }

    private static IReadOnlyDictionary<string, string> BuildReplacements(LetterData data)
    {
        var bodyLines = SplitBodyLines(data.LetterBody);

        return new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["{HEADER_DATE}"] = Normalize(data.HeaderDate),
            ["{HEADER_TIME}"] = Normalize(data.HeaderTime),
            ["{HEADER_DURATION}"] = Normalize(data.HeaderDuration),
            ["{HEADER_FROM_NAME}"] = Normalize(data.HeaderFromName),
            ["{HEADER_FROM_NUMBER}"] = Normalize(data.HeaderFromNumber),
            ["{HEADER_TO_NUMBER}"] = Normalize(data.HeaderToNumber),
            ["{HEADER_PAGE}"] = Normalize(data.HeaderPage),
            ["{SENDER_COMPANY_MARK}"] = Normalize(data.SenderCompanyMark),
            ["{SENDER_COMPANY_TYPE}"] = Normalize(data.SenderCompanyType),
            ["{SENDER_COMPANY_NAME}"] = Normalize(data.SenderCompanyName),
            ["{SENDER_ADDRESS_LINE}"] = Normalize(data.SenderAddressLine),
            ["{SENDER_CITY_LINE}"] = Normalize(data.SenderCityLine),
            ["{SENDER_PHONE}"] = Normalize(data.SenderPhone),
            ["{SENDER_FAX}"] = Normalize(data.SenderFax),
            ["{SENDER_EMAIL}"] = Normalize(data.SenderEmail),
            ["{RECIPIENT_POST}"] = Normalize(data.RecipientPost),
            ["{RECIPIENT_ORG}"] = Normalize(data.RecipientOrganization),
            ["{RECIPIENT_NAME}"] = Normalize(data.RecipientName),
            ["{RECIPIENT_FAX}"] = Normalize(data.RecipientFax),
            ["{LETTER_DATE}"] = Normalize(data.LetterDate),
            ["{LETTER_NUMBER}"] = Normalize(data.LetterNumber),
            ["{REFERENCE_NUMBER}"] = Normalize(data.ReferenceNumber),
            ["{REFERENCE_DATE}"] = Normalize(data.ReferenceDate),
            ["{GREETING}"] = Normalize(data.Greeting),
            ["{LETTER_BODY}"] = bodyLines[0],
            ["{LETTER_BODY_LINE_2}"] = bodyLines[1],
            ["{LETTER_BODY_LINE_3}"] = bodyLines[2],
            ["{SENDER_POST}"] = Normalize(data.SenderPost),
            ["{SIGNATORY_NAME}"] = Normalize(data.SignatoryName),
            ["{CONTACT_PERSON}"] = Normalize(data.ContactPerson),
            ["{CONTACT_PHONE}"] = Normalize(data.ContactPhone),
        };
    }

    private static void EnsureTemplateMatches(Document document, MainDocumentPart mainPart)
    {
        var placeholderSet = new HashSet<string>(StringComparer.Ordinal);
        CollectPlaceholders(document.Body, placeholderSet);

        foreach (var headerPart in mainPart.HeaderParts)
        {
            CollectPlaceholders(headerPart.Header, placeholderSet);
        }

        foreach (var footerPart in mainPart.FooterParts)
        {
            CollectPlaceholders(footerPart.Footer, placeholderSet);
        }

        var missing = RequiredPlaceholders.Where(placeholder => !placeholderSet.Contains(placeholder)).ToArray();
        if (missing.Length > 0)
        {
            throw new InvalidOperationException(
                $"Шаблон не соответствует ожидаемой структуре. Не найдены плейсхолдеры: {string.Join(", ", missing)}.");
        }
    }

    private static void CollectPlaceholders(OpenXmlElement? root, ISet<string> target)
    {
        if (root is null)
        {
            return;
        }

        var text = string.Concat(root.Descendants<Text>().Select(textNode => textNode.Text));
        foreach (Match match in PlaceholderRegex.Matches(text))
        {
            target.Add(match.Value);
        }
    }

    private static void ProcessRoot(OpenXmlElement? root, IReadOnlyDictionary<string, string> replacements)
    {
        if (root is null)
        {
            return;
        }

        foreach (var paragraph in root.Descendants<Paragraph>().ToList())
        {
            ReplaceInTextNodes(paragraph, replacements);
            ReplaceAcrossRuns(paragraph, replacements);
        }
    }

    private static void ReplaceInTextNodes(Paragraph paragraph, IReadOnlyDictionary<string, string> replacements)
    {
        foreach (var textNode in paragraph.Descendants<Text>())
        {
            var updatedText = ApplyReplacements(textNode.Text, replacements);
            if (!string.Equals(updatedText, textNode.Text, StringComparison.Ordinal))
            {
                textNode.Text = updatedText;
                textNode.Space = SpaceProcessingModeValues.Preserve;
            }
        }
    }

    private static void ReplaceAcrossRuns(Paragraph paragraph, IReadOnlyDictionary<string, string> replacements)
    {
        var originalText = GetParagraphText(paragraph);
        var updatedText = ApplyReplacements(originalText, replacements);
        if (string.Equals(originalText, updatedText, StringComparison.Ordinal))
        {
            return;
        }

        RewriteParagraph(paragraph, updatedText);
    }

    private static string GetParagraphText(Paragraph paragraph)
    {
        return string.Concat(paragraph.Descendants<Text>().Select(textNode => textNode.Text));
    }

    private static string ApplyReplacements(string text, IReadOnlyDictionary<string, string> replacements)
    {
        var result = text;
        foreach (var replacement in replacements)
        {
            result = result.Replace(replacement.Key, replacement.Value, StringComparison.Ordinal);
        }

        return result;
    }

    private static void RewriteParagraph(Paragraph paragraph, string text)
    {
        var paragraphProperties = paragraph.ParagraphProperties?.CloneNode(true) as ParagraphProperties;
        var runProperties = paragraph.Descendants<RunProperties>().FirstOrDefault()?.CloneNode(true) as RunProperties;

        paragraph.RemoveAllChildren();

        if (paragraphProperties is not null)
        {
            paragraph.Append(paragraphProperties);
        }

        paragraph.Append(CreateRun(text, runProperties));
    }

    private static Run CreateRun(string text, RunProperties? runProperties)
    {
        var run = new Run();

        if (runProperties is not null)
        {
            run.Append((RunProperties)runProperties.CloneNode(true));
        }

        var lines = text.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n');
        for (var index = 0; index < lines.Length; index++)
        {
            run.Append(new Text(lines[index]) { Space = SpaceProcessingModeValues.Preserve });

            if (index < lines.Length - 1)
            {
                run.Append(new Break());
            }
        }

        return run;
    }

    private static string Normalize(string value)
    {
        return value.Replace("\r\n", "\n", StringComparison.Ordinal).Trim();
    }

    private static string[] SplitBodyLines(string body)
    {
        var normalized = Normalize(body);
        var lines = normalized
            .Split('\n', StringSplitOptions.TrimEntries)
            .Where(line => !string.IsNullOrWhiteSpace(line))
            .ToList();

        while (lines.Count < 3)
        {
            lines.Add(string.Empty);
        }

        if (lines.Count > 3)
        {
            lines =
            [
                lines[0],
                lines[1],
                string.Join(" ", lines.Skip(2)),
            ];
        }

        return lines.ToArray();
    }
}
