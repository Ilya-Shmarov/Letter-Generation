using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using LetterGenerator.Models;
using System.IO;

namespace LetterGenerator.Services;

public sealed class DocxTemplateService
{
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

    private static Dictionary<string, string> BuildReplacements(LetterData data)
    {
        return new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["{RECIPIENT_POST}"] = Normalize(data.RecipientPost),
            ["{RECIPIENT_NAME}"] = Normalize(data.RecipientName),
            ["{RECIPIENT_ORG}"] = Normalize(data.RecipientOrganization),
            ["{LETTER_DATE}"] = Normalize(data.LetterDate),
            ["{LETTER_NUMBER}"] = Normalize(data.LetterNumber),
            ["{LETTER_SUBJECT}"] = Normalize(data.LetterSubject),
            ["{LETTER_BODY}"] = Normalize(data.LetterBody),
            ["{SENDER_NAME}"] = Normalize(data.SenderName),
            ["{SENDER_POST}"] = Normalize(data.SenderPost),
            ["{CONTACT_INFO}"] = Normalize(data.ContactInfo),
        };
    }

    private static void ProcessRoot(OpenXmlElement? root, IReadOnlyDictionary<string, string> replacements)
    {
        if (root is null)
        {
            return;
        }

        foreach (var paragraph in root.Descendants<Paragraph>().ToList())
        {
            if (TryReplaceBodyPlaceholderWithParagraphs(paragraph, replacements))
            {
                continue;
            }

            ReplaceInTextNodes(paragraph, replacements);
            ReplaceAcrossRuns(paragraph, replacements);
        }
    }

    private static bool TryReplaceBodyPlaceholderWithParagraphs(Paragraph paragraph, IReadOnlyDictionary<string, string> replacements)
    {
        var paragraphText = GetParagraphText(paragraph).Trim();
        if (!string.Equals(paragraphText, "{LETTER_BODY}", StringComparison.Ordinal))
        {
            return false;
        }

        var bodyText = replacements["{LETTER_BODY}"];
        var blocks = bodyText
            .Split(["\n\n"], StringSplitOptions.None)
            .Select(block => block.TrimEnd())
            .Where(block => !string.IsNullOrWhiteSpace(block))
            .ToList();

        if (blocks.Count == 0)
        {
            blocks.Add(string.Empty);
        }

        var paragraphProperties = paragraph.ParagraphProperties?.CloneNode(true) as ParagraphProperties;
        var runProperties = paragraph.Descendants<RunProperties>().FirstOrDefault()?.CloneNode(true) as RunProperties;
        var generatedParagraphs = blocks
            .Select(block => CreateParagraph(block, paragraphProperties, runProperties))
            .ToList();

        foreach (var generatedParagraph in generatedParagraphs.AsEnumerable().Reverse())
        {
            paragraph.InsertAfterSelf(generatedParagraph);
        }

        paragraph.Remove();
        return true;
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

    private static Paragraph CreateParagraph(string text, ParagraphProperties? paragraphProperties, RunProperties? runProperties)
    {
        var paragraph = new Paragraph();

        if (paragraphProperties is not null)
        {
            paragraph.Append((ParagraphProperties)paragraphProperties.CloneNode(true));
        }

        paragraph.Append(CreateRun(text, runProperties));
        return paragraph;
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
}
