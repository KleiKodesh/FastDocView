# Rulings of the coordinator (2026-12-23), from the user's canon
1. DATA = Word: what the file means and what we write (including LibreOffice's IMPORT guesses: there Word decides).
2. COMMANDS and LAYOUT = LibreOffice's actual code. A Word run that shows another result is NO reason to differ. Differences only where LibreOffice's
   answer is impossible in a .docx or in windowed rendering, or is a time limit / a bug it names itself; each in NOTES with the reason.
3. DocxEditJournal.FormatVersion, .rtf index FormatVersion and PAGED_LAYOUT_VERSION: the coordinator gives the number at landing, one per landing. Every
   branch that changes what a recorded edit writes, or what an index holds, must say so. Journal flag bytes: 47 = fidelity landing, 48 = docx-fidelity-2, from 49 ask.
4. Checked by a second reader against the source, by the coordinator, and by QA, before landing.
