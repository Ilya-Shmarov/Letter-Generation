namespace LetterGenerator.Models;

public sealed class LetterData
{
    public string RecipientPost { get; init; } = string.Empty;

    public string RecipientName { get; init; } = string.Empty;

    public string RecipientOrganization { get; init; } = string.Empty;

    public string LetterDate { get; init; } = string.Empty;

    public string LetterNumber { get; init; } = string.Empty;

    public string LetterSubject { get; init; } = string.Empty;

    public string LetterBody { get; init; } = string.Empty;

    public string SenderName { get; init; } = string.Empty;

    public string SenderPost { get; init; } = string.Empty;

    public string ContactInfo { get; init; } = string.Empty;
}
