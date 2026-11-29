namespace FastDocView;

/// <summary>A document that names itself (a Torat Emet book's title heading, an interleave view's "book - view name"); null keeps the file name.</summary>
public interface IWordDocumentWithTitle
{
    string? DocumentTitle { get; }
}
