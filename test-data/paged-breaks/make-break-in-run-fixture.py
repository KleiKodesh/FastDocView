# A page break inside a run, for paged-view/playwright/breakLiftCheck.mjs: eight runs (plain, bordered, shaded, right to left, long, a
# link, an inserted run, one with a line break first) in paragraphs of seven alignments.
#   python make-break-in-run-fixture.py        (writes break-in-run-v1.docx beside it, from break-end-one-v1.docx's package)
import os, zipfile
here = os.path.dirname(os.path.abspath(__file__))
FONT = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
SIZE = '<w:sz w:val="28"/><w:szCs w:val="28"/>'
BREAK, LONG = '<w:br w:type="page"/>', 'word ' * 30
text = lambda t: f'<w:t xml:space="preserve">{t}</w:t>'
run = lambda inner, before='', after='': f'<w:r><w:rPr>{FONT}{before}{SIZE}{after}</w:rPr>{inner}</w:r>'
broken = lambda before='', after='', a='abc ', b=' def': run(text(a) + BREAK + text(b), before, after)
paragraph = lambda inner, first='', last='': f'<w:p><w:pPr>{first}<w:spacing w:before="240" w:after="240"/>{last}</w:pPr>{inner}</w:p>'
LINE = '<w:u w:val="single"/>'
RUNS = [broken(), broken(after='<w:bdr w:val="single" w:sz="12" w:space="4" w:color="FF0000"/>'),
        broken('<w:strike/>', LINE + '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'), broken(after='<w:rtl/>', a='\u05e9\u05dc\u05d5\u05dd ', b=' \u05e2\u05d5\u05dc\u05dd'),
        broken(a=LONG, b=LONG), '<w:hyperlink w:anchor="x">' + broken(after=LINE, a=LONG, b=LONG) + run(text(' more')) + '</w:hyperlink>',
        '<w:ins w:id="5" w:author="a">' + broken() + '</w:ins>', run(text('x') + '<w:br/>' + text(LONG) + BREAK + text(LONG), after=LINE)]
ALIGNMENTS = [('', ''), ('', '<w:jc w:val="both"/>'), ('', '<w:jc w:val="distribute"/>'), ('', '<w:jc w:val="center"/>'), ('<w:bidi/>', ''),
              ('<w:bidi/>', '<w:jc w:val="both"/>'), ('', '<w:ind w:firstLine="720"/><w:jc w:val="both"/>')]
body = paragraph(run(text('start'))) + ''.join(paragraph(one + run(text(' end')), first, last) for first, last in ALIGNMENTS for one in RUNS)
with zipfile.ZipFile(os.path.join(here, 'break-end-one-v1.docx')) as source, zipfile.ZipFile(os.path.join(here, 'break-in-run-v1.docx'), 'w', zipfile.ZIP_DEFLATED) as z:
    for name in source.namelist():
        data = source.read(name).decode()
        if name == 'word/document.xml': data = data[:data.index('<w:body>') + 8] + body + data[data.index('<w:sectPr>'):]
        info = zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)); info.compress_type = zipfile.ZIP_DEFLATED
        z.writestr(info, data)
