namespace FastDocView;

/// <summary>A heading's level in a saved index: one byte, the high bit for <see cref="WordDocumentHeading.HasOwnLevel"/>.</summary>
internal static class WordIndexHeadingLevel
{
    private const byte OwnLevel = 0x80;

    public static byte ToByte(WordDocumentHeading heading) => (byte)(heading.Level | (heading.HasOwnLevel ? OwnLevel : 0));

    public static WordDocumentHeading Heading(int block, byte level, string text) => new(block, level & ~OwnLevel, text, (level & OwnLevel) != 0);
}
