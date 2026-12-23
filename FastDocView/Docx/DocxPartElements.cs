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
    private static int OrderOf(string setting) => SettingsPlaces.TryGetValue(setting, out int at) ? at : SettingsOrder.Length;

    private static readonly Dictionary<string, int> SettingsPlaces = SettingsOrder.Select((name, at) => (name, at)).ToDictionary(one => one.name, one => one.at, StringComparer.Ordinal);

    /// <summary>The element of <paramref name="key"/> (<see cref="FindAll"/>).</summary>
    public static Found Find(Stream part, DocxPartKey key) => FindAll(part, [key])[key];

    /// <summary>
    /// The elements of <paramref name="keys"/>, in one read of <paramref name="part"/> up to the last of them; only they are held. An element's XML
    /// stands alone: the namespaces it takes from the root are declared on it. Each element read costs a lookup, however many are asked for.
    /// </summary>
    public static Dictionary<DocxPartKey, Found> FindAll(Stream part, IReadOnlyCollection<DocxPartKey> keys)
    {
        var reader = new TokenReader(part);
        Root root = ReadRoot(reader, null);
        var lookup = new KeyLookup(keys);
        var found = new Dictionary<DocxPartKey, Found>(lookup.Count);
        var after = new Dictionary<(string Element, string Attribute), string?>();
        bool isFirst = true;
        while (!root.IsEmpty && found.Count < lookup.Count && reader.Read())
        {
            if (reader.Kind == TokenKind.Close) break;
            if (reader.Kind is TokenKind.Text or TokenKind.Other) continue;
            Tag tag = Tag.Of(reader.TokenText());
            bool isRead = false;
            if (lookup.KeyOf(tag) is { } key && !found.ContainsKey(key))
            {
                string? before = key.Attribute is { } attribute && after.TryGetValue((tag.LocalName, attribute), out string? last) ? last : null;
                found[key] = new Found(Standalone(ReadElement(reader), root), before, isFirst, root.Namespace);
                isRead = true;
            }
            foreach (string? attribute in lookup.AttributesOf(tag.LocalName)) if (attribute is not null) after[(tag.LocalName, attribute)] = tag.Attribute(attribute);
            if (!isRead) reader.SkipElement(null);
            isFirst = false;
        }
        foreach (DocxPartKey key in keys) if (!found.ContainsKey(key)) found[key] = new Found(null, null, false, root.Namespace);
        return found;
    }

    /// <summary>For tests: the elements compared by the last <see cref="With"/>: lookups made and changes looked at.</summary>
    [ThreadStatic] internal static long ComparisonsForTest;

    /// <summary>The key an element answers to, of those asked for: by its name and key attribute, not by going over them.</summary>
    private sealed class KeyLookup
    {
        private readonly Dictionary<(string Element, string? Attribute, string? Value), DocxPartKey> _keys = [];
        private readonly Dictionary<string, List<string?>> _attributes = new(StringComparer.Ordinal);

        public KeyLookup(IEnumerable<DocxPartKey> keys)
        {
            foreach (DocxPartKey key in keys)
            {
                _keys[(key.Element!, key.Attribute, key.Value)] = key;
                if (!_attributes.TryGetValue(key.Element!, out List<string?>? attributes)) _attributes[key.Element!] = attributes = [];
                if (!attributes.Contains(key.Attribute)) attributes.Add(key.Attribute);     // one a part, in practice
            }
        }

        public int Count => _keys.Count;
        public IReadOnlyList<string?> AttributesOf(string element) => _attributes.TryGetValue(element, out List<string?>? attributes) ? attributes : [];

        public DocxPartKey? KeyOf(Tag tag)
        {
            foreach (string? attribute in AttributesOf(tag.LocalName))
            {
                ComparisonsForTest++;
                if (_keys.TryGetValue((tag.LocalName, attribute, attribute is null ? null : tag.Attribute(attribute)), out DocxPartKey key)) return key;
            }
            return null;
        }
    }

    /// <summary>
    /// <paramref name="part"/> written again with <paramref name="changes"/>: the changed elements put in where they stood (a new one after the one it
    /// names, a setting where the order puts it, else last), every other byte copied. Two reads of the part, a lookup an element.
    /// </summary>
    public static MemoryStream With(Stream part, IReadOnlyCollection<Change> changes)
    {
        ComparisonsForTest = 0;
        var lookup = new KeyLookup(changes.Select(change => change.Key));
        HashSet<DocxPartKey> standing = KeysIn(part, lookup, out int lastOfOrder);
        part.Position = 0;
        var output = new MemoryStream();
        var reader = new TokenReader(part);
        Root root = ReadRoot(reader, output);

        var byKey = new Dictionary<DocxPartKey, Change>();
        var absent = new HashSet<DocxPartKey>();        // to put in, not in the part now
        var following = new Dictionary<(string Element, string After), List<Change>>();
        var firsts = new List<Change>();
        var settings = new List<Change>();
        foreach (Change change in changes)
        {
            byKey[change.Key] = change;
            if (change.Xml is null || standing.Contains(change.Key)) continue;
            absent.Add(change.Key);
            if (change.Key.Attribute is null) settings.Add(change);
            else if (change.After is { } after)
            {
                if (!following.TryGetValue((change.Key.Element!, after), out List<Change>? next)) following[(change.Key.Element!, after)] = next = [];
                next.Add(change);
            }
            else if (change.IsFirst) firsts.Add(change);
        }
        settings = [.. settings.OrderBy(change => OrderOf(change.Key.Element!))];
        int nextSetting = 0;

        void Write(string text)
        {
            byte[] bytes = Encoding.UTF8.GetBytes(text);
            output.Write(bytes, 0, bytes.Length);
        }
        // what is absent of these, each with the ones that stood after it, after those again
        void Put(IEnumerable<Change> those)
        {
            var pending = new Stack<Change>(those.Reverse());
            while (pending.Count > 0)
            {
                Change change = pending.Pop();
                ComparisonsForTest++;
                if (!absent.Remove(change.Key)) continue;
                Write(WithoutRootNamespaces(change.Xml!, root));
                foreach (Change next in Enumerable.Reverse(After(change.Key.Element!, change.Key.Value))) pending.Push(next);
            }
        }
        List<Change> After(string element, string? value) => value is not null && following.TryGetValue((element, value), out List<Change>? next) ? next : [];
        void PutSettingsBefore(int order)
        {
            for (; nextSetting < settings.Count && OrderOf(settings[nextSetting].Key.Element!) < order; nextSetting++) Put([settings[nextSetting]]);
        }
        void PutRest()
        {
            Put(firsts);
            PutSettingsBefore(int.MaxValue);
            if (absent.Count > 0) Put(changes);
        }

        if (root.IsEmpty)
        {
            // <w:comments .../>: opened for what goes in
            if (absent.Count == 0) reader.CopyTo(output);
            else
            {
                string tag = reader.TokenText();
                Write(tag.Substring(0, tag.Length - 2).TrimEnd() + ">");
                PutRest();
                Write($"</{Tag.Of(tag).Name}>");
            }
            while (reader.Read()) reader.CopyTo(output);
            output.Position = 0;
            return output;
        }
        var written = new HashSet<DocxPartKey>();
        bool any = false;
        int at = 0;
        while (reader.Read())
        {
            if (reader.Kind is TokenKind.Text or TokenKind.Other) { reader.CopyTo(output); continue; }
            if (reader.Kind == TokenKind.Close)       // the root's: the elements' own ends are read with them
            {
                PutRest();
                reader.CopyTo(output);
                break;
            }
            Tag tag = Tag.Of(reader.TokenText());
            if (!any) Put(firsts);
            any = true;
            if (nextSetting < settings.Count)
            {
                // an extension's element among the settings says nothing of the order; those after the last setting come after every one
                if (OrderOf(tag.LocalName) is var order && order < SettingsOrder.Length) PutSettingsBefore(order);
                else if (at > lastOfOrder) PutSettingsBefore(int.MaxValue);
            }
            at++;
            if (lookup.KeyOf(tag) is { } key)
            {
                reader.SkipElement(null);
                if (byKey[key].Xml is { } xml && written.Add(key)) Write(WithoutRootNamespaces(xml, root));      // a second one of the same key goes with the first
            }
            else reader.SkipElement(output);
            if (following.Count > 0)
                foreach (string? attribute in lookup.AttributesOf(tag.LocalName)) if (attribute is not null) Put(After(tag.LocalName, tag.Attribute(attribute)));
        }
        while (reader.Read()) reader.CopyTo(output);
        output.Position = 0;
        return output;
    }

    /// <summary>The keys asked for that name an element the part has; and the number of its last element that <see cref="SettingsOrder"/> knows (-1: none).</summary>
    private static HashSet<DocxPartKey> KeysIn(Stream part, KeyLookup lookup, out int lastOfOrder)
    {
        lastOfOrder = -1;
        int at = 0;
        var keys = new HashSet<DocxPartKey>();
        var reader = new TokenReader(part);
        Root root = ReadRoot(reader, null);
        while (!root.IsEmpty && reader.Read())
        {
            if (reader.Kind == TokenKind.Close) break;
            if (reader.Kind is TokenKind.Text or TokenKind.Other) continue;
            Tag tag = Tag.Of(reader.TokenText());
            if (lookup.KeyOf(tag) is { } key) keys.Add(key);
            if (SettingsPlaces.ContainsKey(tag.LocalName)) lastOfOrder = at;
            at++;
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
