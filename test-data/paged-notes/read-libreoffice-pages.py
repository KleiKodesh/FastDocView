# soffice's page of each case's body lines, as rows of libreoffice-pages.txt: python3 read-libreoffice-pages.py <file.docx> ...
# (needs soffice and pdftotext). A case's lines are "<case> line <n>"; written are the first and last line of each of its pages.
import os, re, subprocess, sys, tempfile
for file in sys.argv[1:]:
    with tempfile.TemporaryDirectory() as folder:
        subprocess.run(['soffice', f'-env:UserInstallation=file://{folder}/profile', '--headless', '--convert-to', 'pdf', '--outdir', folder, file], check=True, capture_output=True)
        pdf = os.path.join(folder, os.path.splitext(os.path.basename(file))[0] + '.pdf')
        pages = subprocess.run(['pdftotext', '-layout', pdf, '-'], check=True, capture_output=True, text=True).stdout.split('\f')
    cases = {}
    for number, page in enumerate(pages):
        for case, line in re.findall(r'\b([A-Z]\w*) line (\d+)', page): cases.setdefault(case, {}).setdefault(number, []).append(int(line))
    for case, on in cases.items():
        first = min(on)
        # (a page with no line of the case - notes only - counts too)
        print(f'{os.path.basename(file)}\t{case}\t' + ' '.join(f'line{n}:{number - first}' for number in sorted(on) for n in sorted({min(on[number]), max(on[number])})))
