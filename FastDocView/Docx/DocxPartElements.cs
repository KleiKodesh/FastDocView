using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace FastDocView.Docx;

/// <summary>
/// The elements directly under a small part's root (settings.xml's settings, comments.xml's comments), read and changed by the part's own
/// bytes: one is found by a streaming read, and a save copies every byte that is not of a changed element as it is.
/// UTF-8 parts only (what Word and LibreOffice write); any other is refused.
/// </summary>
internal static class DocxPartElements
{
    /// <summary>An element to set: its place in the part (<paramref name="Key"/>), its XML (null: taken out), and the one it stood after
    /// in the file (<paramref name="After"/>, <paramref name="IsFirst"/>: before all others), for one put back.</summary>
    internal readonly record struct Change(DocxPartKey Key, string? Xml, string? After, bool IsFirst);

    /// <summary>What a read of one element found. <paramref name="Xml"/> null: the part has none.</summary>
    internal readonly record struct Found(string? Xml, string? After, bool IsFirst, string RootNamespace);

    /// <summary>
    /// The elements of w:settings in CT_Settings' order. From LibreOffice's sw/source/writerfilter/ooxml/model.xml (define CT_Settings), with
    /// the two it lacks (mathPr, schemaLibrary) where Word writes them: the harness's samples go through the schema check, which reads the order.
    /// </summary>
    private static readonly string[] SettingsOrder =
    [
        "writeProtection", "view", "zoom", "removePersonalInformation", "removeDateAndTime", "doNotDisplayPageBoundaries", "displayBackgroundShape",
        "printPostScriptOverText", "printFractionalCharacterWidth", "printFormsData", "embedTrueTypeFonts", "embedSystemFonts", "saveSubsetFonts", "saveFormsData",
        "mirrorMargins", "alignBordersAndEdges", "bordersDoNotSurroundHeader", "bordersDoNotSurroundFooter", "gutterAtTop", "hideSpellingErrors",
        "hideGrammaticalErrors", "activeWritingStyle", "proofState", "formsDesign", "attachedTemplate", "linkStyles", "stylePaneFormatFilter", "stylePaneSortMethod",
        "documentType", "mailMerge", "revisionView", "trackRevisions", "doNotTrackMoves", "doNotTrackFormatting", "documentProtection", "autoFormatOverride",
        "styleLockTheme", "styleLockQFSet", "defaultTabStop", "autoHyphenation", "consecutiveHyphenLimit", "hyphenationZone", "doNotHyphenateCaps", "showEnvelope",
        "summaryLength", "clickAndTypeStyle", "defaultTableStyle", "evenAndOddHeaders", "bookFoldRevPrinting", "bookFoldPrinting", "bookFoldPrintingSheets",
        "drawingGridHorizontalSpacing", "drawingGridVerticalSpacing", "displayHorizontalDrawingGridEvery", "displayVerticalDrawingGridEvery",
        "doNotUseMarginsForDrawingGridOrigin", "drawingGridHorizontalOrigin", "drawingGridVerticalOrigin", "doNotShadeFormData", "noPunctuationKerning",
        "characterSpacingControl", "printTwoOnOne", "strictFirstAndLastChars", "noLineBreaksAfter", "noLineBreaksBefore", "savePreviewPicture",
        "doNotValidateAgainstSchema", "saveInvalidXml", "ignoreMixedContent", "alwaysShowPlaceholderText", "doNotDemarcateInvalidXml", "saveXmlDataOnly",
        "useXSLTWhenSaving", "saveThroughXslt", "showXMLTags", "alwaysMergeEmptyNamespace", "updateFields", "hdrShapeDefaults", "footnotePr", "endnotePr", "compat",
        "docVars", "rsids", "mathPr", "attachedSchema", "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures",
        "forceUpgrade", "captions", "readModeInkLockDown", "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator",
    ];

    /// <summary>A setting's number in the order; one not in it (an extension's) comes after them all.</summary>
    private static int OrderOf(string setting) => Array.IndexOf(SettingsOrder, setting) is >= 0 and var at ? at : SettingsOrder.Length;

    /// <summary>
    /// The element of <paramref name="key"/> read from <paramref name="part"/>, which is read no further; only that element is held. Its XML stands
    /// alone: the namespaces it takes from the root are declared on it.
    /// </summary>
    public static Found Find(Stream part, DocxPartKey key)
    {
        var reader = new TokenReader(part);
        Root root = ReadRoot(reader, null);
        string? after = null;
        bool isFirst = true;
        for (int depth = 1; !root.IsEmpty && reader.Read();)
        {
            if (reader.Kind is TokenKind.Text or TokenKind.Other) continue;
            if (reader.Kind == TokenKind.Close) { if (--depth == 0) break; continue; }
            if (depth == 1)
            {
                Tag tag = Tag.Of(reader.TokenText());
                if (key.Names(tag)) return new Found(Standalone(ReadElement(reader), root), after, isFirst, root.Namespace);
                isFirst = false;
                if (tag.LocalName == key.Element) after = tag.Attribute(key.Attribute);
            }
            if (reader.Kind == TokenKind.Open) depth++;
        }
        return new Found(null, null, false, root.Namespace);
    }

    /// <summary>
    /// <paramref name="part"/> written again with <paramref name="changes"/>: read once in pieces, the changed elements put in where they stood
    /// (a new one after the one it names, a setting where the order puts it, else last), every other byte copied.
    /// </summary>
    public static MemoryStream With(Stream part, IReadOnlyCollection<Change> changes)
    {
        HashSet<DocxPartKey> standing = KeysIn(part, changes);
        part.Position = 0;
        var output = new MemoryStream();
        var reader = new TokenReader(part);
        Root root = ReadRoot(reader, output);
        List<Change> due = [.. changes.Where(change => change.Xml is not null)];
        void Write(string text)
        {
            byte[] bytes = Encoding.UTF8.GetBytes(text);
            output.Write(bytes, 0, bytes.Length);
        }
        void Put(Change change)
        {
            due.Remove(change);
            Write(WithoutRootNamespaces(change.Xml!, root));
            // the one that stood after it, put back too
            if (change.Key.Value is { } value) PutAll(next => next.Key.Element == change.Key.Element && next.After == value);
        }
        void PutAll(Func<Change, bool> which)
        {
            foreach (Change change in due.Where(change => !standing.Contains(change.Key) && which(change)).OrderBy(change => change.Key.Attribute is null ? OrderOf(change.Key.Element!) : 0).ToList()) if (due.Contains(change)) Put(change);
        }
        if (root.IsEmpty)
        {
            // <w:comments .../>: opened for what goes in
            if (due.Count == 0) reader.CopyTo(output);
            else
            {
                string tag = reader.TokenText();
                Write(tag.Substring(0, tag.Length - 2).TrimEnd() + ">");
                PutAll(_ => true);
                Write($"</{Tag.Of(tag).Name}>");
            }
            while (reader.Read()) reader.CopyTo(output);
            output.Position = 0;
            return output;
        }
        bool any = false;
        while (reader.Read())
        {
            if (reader.Kind is TokenKind.Text or TokenKind.Other) { reader.CopyTo(output); continue; }
            if (reader.Kind == TokenKind.Close)       // the root's: the elements' own ends are read with them
            {
                PutAll(_ => true);
                reader.CopyTo(output);
                break;
            }
            Tag tag = Tag.Of(reader.TokenText());
            if (!any) PutAll(change => change.IsFirst && !change.Key.Names(tag));
            any = true;
            // settings before the first one that comes after them
            PutAll(change => change.Key.Attribute is null && !change.Key.Names(tag) && OrderOf(change.Key.Element!) < OrderOf(tag.LocalName));
            if (changes.Any(change => change.Key.Names(tag)))
            {
                Change changed = changes.First(change => change.Key.Names(tag));
                reader.SkipElement(null);
                if (due.Contains(changed)) Put(changed);      // a second one of the same key goes with the first
            }
            else reader.SkipElement(output);
            PutAll(change => change.After is { } after && change.Key.Element == tag.LocalName && tag.Attribute(change.Key.Attribute) == after);
        }
        while (reader.Read()) reader.CopyTo(output);
        output.Position = 0;
        return output;
    }

    /// <summary>The changes' keys that name an element the part has.</summary>
    private static HashSet<DocxPartKey> KeysIn(Stream part, IReadOnlyCollection<Change> changes)
    {
        var keys = new HashSet<DocxPartKey>();
        var reader = new TokenReader(part);
        Root root = ReadRoot(reader, null);
        while (!root.IsEmpty && reader.Read())
        {
            if (reader.Kind == TokenKind.Close) break;
            if (reader.Kind is TokenKind.Text or TokenKind.Other) continue;
            Tag tag = Tag.Of(reader.TokenText());
            foreach (Change change in changes) if (change.Key.Names(tag)) keys.Add(change.Key);
            reader.SkipElement(null);
        }
        return keys;
    }

    private sealed record Root(string Namespace, bool IsEmpty, IReadOnlyList<(string Prefix, string Uri)> Namespaces);

    /// <summary>Up to the root's start tag, copied to <paramref name="output"/> (an empty root's tag is left for the caller).</summary>
    private static Root ReadRoot(TokenReader reader, Stream? output)
    {
        while (reader.Read())
        {
            if (reader.Kind is TokenKind.Open or TokenKind.Empty)
            {
                Tag tag = Tag.Of(reader.TokenText());
                var namespaces = tag.Namespaces().ToList();
                if (reader.Kind == TokenKind.Open && output is not null) reader.CopyTo(output);
                string prefix = tag.Name.Contains(':') ? tag.Name.Substring(0, tag.Name.IndexOf(':')) : "";
                return new Root(namespaces.FirstOrDefault(one => one.Prefix == prefix).Uri ?? "", reader.Kind == TokenKind.Empty, namespaces);
            }
            if (output is not null) reader.CopyTo(output);
        }
        throw new DocxEditRefusedException("The part has no content to edit.");
    }

    private static string ReadElement(TokenReader reader)
    {
        using var element = new MemoryStream();
        reader.SkipElement(element);
        return Encoding.UTF8.GetString(element.GetBuffer(), 0, (int)element.Length);
    }

    /// <summary>The element with the root's namespaces its text names declared on it, so that it reads the same alone.</summary>
    private static string Standalone(string xml, Root root)
    {
        Tag tag = Tag.Of(xml.Substring(0, TagEnd(xml)));
        var own = new HashSet<string>(tag.Namespaces().Select(one => one.Prefix), StringComparer.Ordinal);
        var declared = new StringBuilder();
        foreach ((string prefix, string uri) in root.Namespaces)
            if (!own.Contains(prefix) && (prefix.Length == 0 || xml.Contains(prefix + ":")
                                          || Regex.IsMatch(xml, $@"(?:Ignorable|Requires|ProcessContent|MustUnderstand)=[""'][^""']*\b{Regex.Escape(prefix)}\b")))
                declared.Append(prefix.Length == 0 ? " xmlns=\"" : $" xmlns:{prefix}=\"").Append(WebUtility.HtmlEncode(uri)).Append('"');
        return xml.Insert(1 + tag.Name.Length, declared.ToString());
    }

    /// <summary>The element without the declarations its new root makes the same.</summary>
    private static string WithoutRootNamespaces(string xml, Root root)
    {
        int end = TagEnd(xml);
        string tag = Regex.Replace(xml.Substring(0, end), @"\s+xmlns(?::(?<prefix>[^\s=]+))?\s*=\s*(?:""(?<uri>[^""]*)""|'(?<uri>[^']*)')",
            match => root.Namespaces.Any(one => one.Prefix == match.Groups["prefix"].Value && one.Uri == WebUtility.HtmlDecode(match.Groups["uri"].Value)) ? "" : match.Value);
        return tag + xml.Substring(end);
    }

    /// <summary>Where the start tag that begins <paramref name="xml"/> ends (past its ">"; one in an attribute's value is not it).</summary>
    private static int TagEnd(string xml)
    {
        char quote = '\0';
        for (int at = 0; at < xml.Length; at++)
        {
            char c = xml[at];
            if (quote != '\0') { if (c == quote) quote = '\0'; }
            else if (c is '"' or '\'') quote = c;
            else if (c == '>') return at + 1;
        }
        throw new DocxEditRefusedException("The element is not whole.");
    }

    /// <summary>A start tag's name and attributes.</summary>
    internal readonly record struct Tag(string Name, string Text)
    {
        private static readonly Regex Attributes = new(@"\s(?<name>[^\s=/>""']+)\s*=\s*(?:""(?<value>[^""]*)""|'(?<value>[^']*)')", RegexOptions.CultureInvariant);

        public static Tag Of(string text)
        {
            int end = 1;
            while (end < text.Length && text[end] is not (' ' or '\t' or '\r' or '\n' or '/' or '>')) end++;
            return new Tag(text.Substring(1, end - 1), text);
        }

        public string LocalName => Name.Substring(Name.IndexOf(':') + 1);

        /// <summary>The value of the attribute of this local name; null when there is none.</summary>
        public string? Attribute(string? localName)
        {
            if (localName is null) return null;
            foreach (Match match in Attributes.Matches(Text))
            {
                string name = match.Groups["name"].Value;
                if (!name.StartsWith("xmlns", StringComparison.Ordinal) && name.Substring(name.IndexOf(':') + 1) == localName) return WebUtility.HtmlDecode(match.Groups["value"].Value);
            }
            return null;
        }

        public IEnumerable<(string Prefix, string Uri)> Namespaces()
        {
            foreach (Match match in Attributes.Matches(Text))
            {
                string name = match.Groups["name"].Value;
                if (name == "xmlns" || name.StartsWith("xmlns:", StringComparison.Ordinal))
                    yield return (name.Length > 6 ? name.Substring(6) : "", WebUtility.HtmlDecode(match.Groups["value"].Value));
            }
        }
    }

    private enum TokenKind : byte { Text, Open, Close, Empty, Other }

    /// <summary>A part's bytes as tags and what lies between them, a piece at a time: a text longer than the buffer comes in several.</summary>
    private sealed class TokenReader(Stream stream)
    {
        private byte[] _buffer = new byte[1 << 16];
        private int _at, _filled;
        private bool _begun;

        public TokenKind Kind { get; private set; }
        public ArraySegment<byte> Token { get; private set; }
        public string TokenText() => Encoding.UTF8.GetString(Token.Array!, Token.Offset, Token.Count);
        public void CopyTo(Stream output) => output.Write(Token.Array!, Token.Offset, Token.Count);

        /// <summary>The element whose start tag was just read, to its end (copied to <paramref name="output"/> when given).</summary>
        public void SkipElement(Stream? output)
        {
            if (output is not null) CopyTo(output);
            for (int depth = Kind == TokenKind.Open ? 1 : 0; depth > 0;)
            {
                if (!Read()) throw new DocxEditRefusedException("The part ends inside an element.");
                if (Kind == TokenKind.Open) depth++;
                else if (Kind == TokenKind.Close) depth--;
                if (output is not null) CopyTo(output);
            }
        }

        public bool Read()
        {
            if (!_begun)
            {
                _begun = true;
                while (_filled < 4 && More()) { }
                // XML 1.0 Appendix F: FE FF / FF FE, or a zero byte beside "<": UTF-16
                if (_filled >= 2 && (_buffer[0] is 0xFE or 0xFF || _buffer[0] == 0 || _buffer[1] == 0)) throw NotUtf8();
            }
            if (_at == _filled && !More()) return false;
            if (_buffer[_at] != (byte)'<')
            {
                int next = Array.IndexOf(_buffer, (byte)'<', _at, _filled - _at);
                return Take(TokenKind.Text, next < 0 ? _filled : next);
            }
            if (Begins("<!--"u8)) return Take(TokenKind.Other, EndOf("-->"u8, 4));
            if (Begins("<![CDATA["u8)) return Take(TokenKind.Other, EndOf("]]>"u8, 9));
            if (Begins("<?"u8))
            {
                Take(TokenKind.Other, EndOf("?>"u8, 2));
                Match declared = Regex.Match(TokenText(), @"^<\?xml\s[^>]*encoding\s*=\s*[""'](?<name>[^""']+)");
                if (declared.Success && !declared.Groups["name"].Value.Equals("UTF-8", StringComparison.OrdinalIgnoreCase)
                    && !declared.Groups["name"].Value.Equals("US-ASCII", StringComparison.OrdinalIgnoreCase)) throw NotUtf8();
                return true;
            }
            if (Begins("<!"u8)) throw new DocxEditRefusedException("The part has a document type declaration: it is not edited.");
            byte quote = 0;
            for (int at = 1; ; at++)
            {
                if (_at + at >= _filled && !More()) throw new DocxEditRefusedException("The part ends inside a tag.");
                byte b = _buffer[_at + at];
                if (quote != 0) { if (b == quote) quote = 0; }
                else if (b is (byte)'"' or (byte)'\'') quote = b;
                else if (b == (byte)'>')
                    return Take(_buffer[_at + 1] == (byte)'/' ? TokenKind.Close : _buffer[_at + at - 1] == (byte)'/' ? TokenKind.Empty : TokenKind.Open, _at + at + 1);
            }
        }

        private static DocxEditRefusedException NotUtf8() => new("The part is not in UTF-8: it is not edited.");

        private bool Take(TokenKind kind, int end)
        {
            Kind = kind;
            Token = new ArraySegment<byte>(_buffer, _at, end - _at);
            _at = end;
            return true;
        }

        private bool Begins(ReadOnlySpan<byte> text)
        {
            while (_filled - _at < text.Length) if (!More()) return false;
            return _buffer.AsSpan(_at, text.Length).SequenceEqual(text);
        }

        private int EndOf(ReadOnlySpan<byte> end, int from)
        {
            for (int at = from; ;)
            {
                int found = _buffer.AsSpan(_at + at, _filled - _at - at).IndexOf(end);
                if (found >= 0) return _at + at + found + end.Length;
                at = Math.Max(from, _filled - _at - end.Length + 1);
                if (!More()) throw new DocxEditRefusedException("The part ends inside a comment or an instruction.");
            }
        }

        /// <summary>More bytes after those held; what was read is dropped first (the token before is used no more by then), the buffer
        /// grown only for one tag longer than it.</summary>
        private bool More()
        {
            if (_at > 0)
            {
                Buffer.BlockCopy(_buffer, _at, _buffer, 0, _filled - _at);
                _filled -= _at;
                _at = 0;
            }
            if (_filled == _buffer.Length) Array.Resize(ref _buffer, _buffer.Length * 2);
            int read = stream.Read(_buffer, _filled, _buffer.Length - _filled);
            _filled += read;
            return read > 0;
        }
    }
}
