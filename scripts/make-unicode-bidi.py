# Writes FastDocView/Html/UnicodeBidiData.cs: the bidirectional class of every character and the pairs of brackets, as ICU gives them (u_charDirection, u_getBidiPairedBracket),
# so that UnicodeBidi decides as LibreOffice, which asks ICU. Usage: python make-unicode-bidi.py <libicuuc.so.74> <74>
import ctypes, os, sys

library, version = ctypes.CDLL(sys.argv[1]), sys.argv[2]
direction, paired, prop = (getattr(library, f'{name}_{version}') for name in ('u_charDirection', 'u_getBidiPairedBracket', 'u_getIntPropertyValue'))
BRACKET_TYPE = 0x1015       # UCHAR_BIDI_PAIRED_BRACKET_TYPE: 1 opens, 2 closes
ranges, last = [], None
for code in range(0x110000):
    kind = direction(code)
    if kind != last:
        ranges.append((code, kind))
        last = kind
brackets = [(code, paired(code)) for code in range(0x10000) if prop(code, BRACKET_TYPE) == 1]
out = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'FastDocView', 'Html', 'UnicodeBidiData.cs')
def rows(items, each):
    return '\n'.join('        ' + ' '.join(items[i:i + each]) for i in range(0, len(items), each))
with open(out, 'w', encoding='utf-8', newline='\n') as file:
    file.write(f'''namespace FastDocView.Html;

/// <summary>Written by scripts/make-unicode-bidi.py from ICU {version}: not edited by hand.</summary>
internal static class UnicodeBidiData
{{
    /// <summary>Where the class changes: the first character * 32 + its class (<see cref="UnicodeBidiClass"/>, ICU's UCharDirection), up to the next one's.</summary>
    public static readonly int[] Ranges =
    [
{rows([f'0x{code * 32 + kind:X},' for code, kind in ranges], 18)}
    ];

    /// <summary>The brackets that open, each followed by the one that closes it.</summary>
    public const string Brackets = "{''.join(f'{chr(92)}u{a:04X}{chr(92)}u{b:04X}' for a, b in brackets)}";
}}
''')
print(len(ranges), 'ranges,', len(brackets), 'pairs')
