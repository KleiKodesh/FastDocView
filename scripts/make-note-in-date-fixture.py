# Writes test-data/word-ruby/note-in-date-v1.docx from Word's note-in-field-v1.docx: case B's DATE gets the saved result
# "res{endnote B}ult" (Word itself drops that note when it reads note-in-field-v1.rtf, so its .docx / .doc have none).
# With -lock the DATE is locked (fldLock), so Word keeps the result and its note when it saves the .doc copy (CI); the
# reader test unlocks nothing: the .docx is unlocked, the .doc's lock bit is cleared when it is written to test-data.
import sys, zipfile
src = 'test-data/word-ruby/note-in-field-v1.docx'
dst = sys.argv[1] if len(sys.argv) > 1 and not sys.argv[1].startswith('-') else 'test-data/word-ruby/note-in-date-v1.docx'
lock = '-lock' in sys.argv
zin = zipfile.ZipFile(src)
zout = zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED)
for item in zin.infolist():
    data = zin.read(item.filename)
    if item.filename == 'word/document.xml':
        s = data.decode('utf-8')
        old = '<w:t>11/24/2026</w:t></w:r>'
        assert s.count(old) == 1
        s = s.replace(old, '<w:t>res</w:t></w:r><w:r><w:rPr><w:rStyle w:val="a8"/></w:rPr><w:endnoteReference w:id="4"/></w:r><w:r><w:t>ult</w:t></w:r>')
        if lock:
            i = s.index('<w:instrText>DATE</w:instrText>')
            j = s.rindex('<w:fldChar w:fldCharType="begin"/>', 0, i)
            s = s[:j] + '<w:fldChar w:fldCharType="begin" w:fldLock="1"/>' + s[j + len('<w:fldChar w:fldCharType="begin"/>'):]
        data = s.encode('utf-8')
    elif item.filename == 'word/endnotes.xml':
        s = data.decode('utf-8')
        s = s.replace('</w:endnotes>', '<w:endnote w:id="4"><w:p><w:r><w:rPr><w:rStyle w:val="a8"/></w:rPr><w:endnoteRef/></w:r><w:r><w:t xml:space="preserve"> note B</w:t></w:r></w:p></w:endnote></w:endnotes>')
        data = s.encode('utf-8')
    zout.writestr(item, data)
zout.close()
print('wrote', dst)
