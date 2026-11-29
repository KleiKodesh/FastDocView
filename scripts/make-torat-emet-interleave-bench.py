r"""Writes a synthetic but realistic Torat Emet combined view for the speed bench (ColdBench in CI):
a base book (Genesis-like: 50 '~' chapters, 1,533 '! {verse}' labels, ~3,240 lines, ~195 KB) and 11 more
sources with the line counts, label density and sizes of the real Genesis z_Interleave sources (targums
verse by verse, commentaries sparse with several lines per label), plus an INI interleave file like the real
z_Interleave.txt (12 [FileN] sections, the same Prefix / Suffix markup). cp1255, CRLF, deterministic.
Hebrew only through \u escapes. Real Torat Emet books cannot go to CI (copyrighted library).
Usage: python make-torat-emet-interleave-bench.py <output folder>. Bump the -v suffix when this generator changes."""
import os, random, sys

VERSION = 'v1'
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(__file__), '..', 'test-data', 'torat-emet-bench-' + VERSION)
os.makedirs(OUT, exist_ok=True)

# the most frequent words of a pointed Torah book and of a commentary (single words: the text itself is random)
POINTED_WORDS = ['\u05d0\u05b6\u05ea', '\u05d0\u05b2\u05e9\u05c1\u05b6\u05e8', '\u05d5\u05b7\u05d9\u05bc\u05b9\u05d0\u05de\u05b6\u05e8', '\u05d0\u05b6\u05dc', '\u05e2\u05b7\u05dc', '\u05db\u05bc\u05b4\u05d9', '\u05d5\u05b0\u05d0\u05b6\u05ea', '\u05db\u05bc\u05b8\u05dc', '\u05d0\u05b1\u05dc\u05b9\u05d4\u05b4\u05d9\u05dd', '\u05d9\u05b7\u05bd\u05e2\u05b2\u05e7\u05b9\u05d1', '\u05d9\u05d5\u05b9\u05e1\u05b5\u05e3', '\u05d9\u05b0\u05d4\u05b9\u05d5\u05b8\u05d4', '\u05dc\u05d5\u05b9', '\u05d0\u05b7\u05d1\u05b0\u05e8\u05b8\u05d4\u05b8\u05dd', '\u05dc\u05b9\u05d0', '\u05d4\u05b8\u05d0\u05b8\u05e8\u05b6\u05e5', '\u05e9\u05c1\u05b8\u05e0\u05b8\u05d4', '\u05db\u05bc\u05b4\u05bd\u05d9', '\u05d4\u05d5\u05bc\u05d0', '\u05d5\u05b7\u05d9\u05b0\u05d4\u05b4\u05d9', '\u05dc\u05b5\u05d0\u05de\u05b9\u05e8', '\u05d0\u05b4\u05d9\u05e9\u05c1', '\u05e0\u05b8\u05d0', '\u05d9\u05b4\u05e6\u05b0\u05d7\u05b8\u05e7', '\u05d5\u05b0\u05d4\u05b4\u05e0\u05bc\u05b5\u05d4', '\u05e2\u05b5\u05e9\u05c2\u05b8\u05d5', '\u05e2\u05b7\u05d3', '\u05d0\u05b4\u05dd', '\u05d1\u05bc\u05b0\u05e0\u05b5\u05d9', '\u05d2\u05bc\u05b7\u05dd', '\u05d1\u05bc\u05b6\u05df', '\u05d0\u05b9\u05ea\u05d5\u05b9', '\u05d0\u05b5\u05dc\u05b8\u05d9\u05d5', '\u05d5\u05b7\u05d9\u05bc\u05b4\u05e7\u05b0\u05e8\u05b8\u05d0', '\u05dc\u05b4\u05d9', '\u05e9\u05c1\u05b8\u05dd', '\u05d0\u05b8\u05d1\u05b4\u05d9\u05d5', '\u05d5\u05b7\u05ea\u05bc\u05b9\u05d0\u05de\u05b6\u05e8', '\u05d1\u05bc\u05b0\u05d0\u05b6\u05e8\u05b6\u05e5', '\u05dc\u05b0\u05da\u05b8', '\u05e4\u05bc\u05b7\u05e8\u05b0\u05e2\u05b9\u05d4', '\u05d4\u05b4\u05e0\u05bc\u05b5\u05d4', '\u05d0\u05b7\u05d1\u05b0\u05e8\u05b8\u05dd', '\u05dc\u05b8\u05d1\u05b8\u05df', '\u05d0\u05b5\u05ea', '\u05de\u05b4\u05df', '\u05e4\u05bc\u05b0\u05e0\u05b5\u05d9', '\u05db\u05bc\u05b7\u05bd\u05d0\u05b2\u05e9\u05c1\u05b6\u05e8', '\u05d5\u05b7\u05bd\u05d9\u05b0\u05d4\u05b4\u05d9', '\u05d5\u05b7\u05d9\u05bc\u05b7\u05e8\u05b0\u05d0', '\u05dc\u05b9\u05bd\u05d0', '\u05d0\u05b5\u05dc\u05bc\u05b6\u05d4', '\u05d1\u05bc\u05b5\u05d9\u05ea', '\u05d5\u05b7\u05d9\u05bc\u05b4\u05e7\u05bc\u05b7\u05d7', '\u05d4\u05b4\u05d5\u05d0', '\u05d5\u05b0\u05d0\u05b5\u05ea', '\u05d4\u05b7\u05d6\u05bc\u05b6\u05d4', '\u05d0\u05b6\u05e8\u05b6\u05e5', '\u05d5\u05b7\u05d9\u05bc\u05d5\u05b9\u05dc\u05b6\u05d3', '\u05d0\u05b8\u05bd\u05e0\u05b9\u05db\u05b4\u05d9', '\u05d0\u05b7\u05bd\u05d7\u05b2\u05e8\u05b5\u05d9', '\u05dc\u05b8\u05d4\u05b6\u05dd', '\u05d5\u05b0\u05dc\u05b9\u05d0', '\u05e0\u05b9\u05d7\u05b7', '\u05d0\u05b6\u05d7\u05b8\u05d9\u05d5', '\u05e2\u05d5\u05b9\u05d3', '\u05d0\u05b7\u05dc', '\u05de\u05b4\u05e6\u05b0\u05e8\u05b7\u05d9\u05b4\u05dd', '\u05d0\u05b2\u05d3\u05b9\u05e0\u05b4\u05d9', '\u05e9\u05c1\u05b5\u05dd', '\u05de\u05b5\u05d0\u05d5\u05b9\u05ea', '\u05e9\u05c1\u05b6\u05d1\u05b7\u05e2', '\u05d5\u05b0\u05db\u05b8\u05dc', '\u05d0\u05b7\u05ea\u05bc\u05b8\u05d4', '\u05e9\u05c1\u05b0\u05de\u05d5\u05b9', '\u05d5\u05b7\u05d9\u05bc\u05b8\u05d1\u05b9\u05d0', '\u05d9\u05b4\u05e9\u05c2\u05b0\u05e8\u05b8\u05d0\u05b5\u05dc', '\u05d0\u05b7\u05dc\u05bc\u05d5\u05bc\u05e3', '\u05db\u05bc\u05b5\u05df', '\u05d5\u05b7\u05ea\u05bc\u05b5\u05dc\u05b6\u05d3', '\u05e9\u05c1\u05b8\u05e0\u05b4\u05d9\u05dd', '\u05d0\u05b8\u05d1\u05b4\u05d9', '\u05d4\u05b8\u05bd\u05d0\u05b8\u05d3\u05b8\u05dd', '\u05dc\u05b8\u05db\u05b6\u05dd', '\u05d5\u05b7\u05d9\u05bc\u05b4\u05ea\u05bc\u05b5\u05df', '\u05d4\u05b8\u05d9\u05b8\u05d4', '\u05d1\u05bc\u05b7\u05ea', '\u05e8\u05b8\u05d7\u05b5\u05dc', '\u05dc\u05bc\u05b4\u05d9', '\u05d0\u05b4\u05ea\u05bc\u05d5\u05b9', '\u05dc\u05b5\u05d0\u05b8\u05d4', '\u05d0\u05b9\u05ea\u05b8\u05dd', '\u05de\u05b7\u05d4', '\u05d5\u05bc\u05d1\u05b0\u05e0\u05b5\u05d9', '\u05d5\u05b7\u05d9\u05bc\u05bd\u05b9\u05d0\u05de\u05b0\u05e8\u05d5\u05bc', '\u05e9\u05c2\u05b8\u05e8\u05b8\u05d4', '\u05d4\u05b8\u05d0\u05b4\u05d9\u05e9\u05c1', '\u05e9\u05c1\u05b0\u05e0\u05b5\u05d9', '\u05d9\u05b0\u05de\u05b5\u05d9', '\u05d0\u05b8\u05d7\u05b4\u05d9\u05d5', '\u05d1\u05bc\u05b5\u05df', '\u05d0\u05b9\u05ea\u05b8\u05d4\u05bc', '\u05d9\u05b0\u05d4\u05d5\u05bc\u05d3\u05b8\u05d4', '\u05de\u05b0\u05d0\u05b9\u05d3', '\u05d5\u05b0\u05d4\u05b8\u05d9\u05b8\u05d4', '\u05d5\u05b0\u05e2\u05b7\u05ea\u05bc\u05b8\u05d4', '\u05d5\u05b0\u05d2\u05b7\u05dd', '\u05d0\u05b2\u05e0\u05b4\u05d9', '\u05d5\u05bc\u05d1\u05b5\u05d9\u05df', '\u05d9\u05d5\u05b9\u05dd', '\u05de\u05b5\u05e2\u05b7\u05dc', '\u05d9\u05b4\u05bd\u05d4\u05b0\u05d9\u05b6\u05d4', '\u05d4\u05b7\u05e9\u05bc\u05c2\u05b8\u05d3\u05b6\u05d4', '\u05d1\u05bc\u05b0\u05e0\u05d5\u05b9', '\u05d5\u05b7\u05bd\u05d9\u05b0\u05d7\u05b4\u05d9', '\u05d0\u05b2\u05dc\u05b5\u05d4\u05b6\u05dd', '\u05d4\u05b7\u05e9\u05bc\u05c1\u05b8\u05de\u05b7\u05d9\u05b4\u05dd', '\u05d0\u05b5\u05dc\u05b7\u05d9', '\u05d6\u05b6\u05d4', '\u05d4\u05b8\u05bd\u05d0\u05b1\u05dc\u05b9\u05d4\u05b4\u05d9\u05dd', '\u05d5\u05b7\u05d9\u05bc\u05b5\u05dc\u05b6\u05da\u05b0', '\u05d4\u05b7\u05de\u05bc\u05b8\u05e7\u05d5\u05b9\u05dd', '\u05d4\u05b8\u05bd\u05d0\u05b2\u05e0\u05b8\u05e9\u05c1\u05b4\u05d9\u05dd', '\u05e9\u05c2\u05b7\u05e8', '\u05d4\u05b7\u05e6\u05bc\u05b9\u05d0\u05df', '\u05e8\u05b4\u05d1\u05b0\u05e7\u05b8\u05d4', '\u05d4\u05b7\u05de\u05bc\u05b7\u05d9\u05b4\u05dd', '\u05d4\u05b7\u05d9\u05bc\u05d5\u05b9\u05dd', '\u05d5\u05b0\u05d4\u05d5\u05bc\u05d0', '\u05d0\u05b9\u05ea\u05b4\u05d9', '\u05dc\u05b4\u05e4\u05b0\u05e0\u05b5\u05d9', '\u05dc\u05d5\u05b9\u05d8', '\u05d0\u05b5\u05dc', '\u05d1\u05bc\u05b0\u05e0\u05b4\u05d9', '\u05d5\u05b7\u05d9\u05bc\u05b5\u05e6\u05b5\u05d0', '\u05d5\u05b0\u05d0\u05b5\u05dc\u05bc\u05b6\u05d4', '\u05d5\u05b7\u05d9\u05bc\u05b9\u05d0\u05de\u05b7\u05e8', '\u05e2\u05b4\u05dd', '\u05d0\u05b2\u05d1\u05b4\u05d9\u05de\u05b6\u05dc\u05b6\u05da\u05b0', '\u05dc\u05b8\u05e0\u05d5\u05bc', '\u05d0\u05b4\u05e9\u05c1\u05b0\u05ea\u05bc\u05d5\u05b9', '\u05d1\u05bc\u05b8\u05e0\u05b4\u05d9\u05dd', '\u05d1\u05bc\u05b0\u05db\u05b8\u05dc', '\u05d0\u05b1\u05dc\u05b9\u05d4\u05b5\u05d9', '\u05d0\u05b5\u05e9\u05c1\u05b6\u05ea', '\u05db\u05b8\u05dc', '\u05d0\u05b4\u05e9\u05bc\u05c1\u05b8\u05d4', '\u05d0\u05b8\u05de\u05b7\u05e8', '\u05d9\u05b8\u05de\u05b4\u05d9\u05dd', '\u05d4\u05b8\u05e2\u05b4\u05d9\u05e8']
PLAIN_WORDS = ['\u05e2\u05dc', '\u05d0\u05ea', '\u05dc\u05d0', '\u05e9\u05dc', '\u05dc\u05e9\u05d5\u05df', '\u05dc\u05d5', '\u05db\u05de\u05d5', '\u05db\u05dc', '\u05d4\u05d5\u05d0', '\u05d0\u05dc\u05d0', '\u05d5\u05dc\u05d0', '\u05db\u05d9', '\u05e9\u05dd', '\u05e9\u05dc\u05d0', '\u05d4\u05d9\u05d4', '\u05d0\u05e9\u05e8', '\u05d0\u05de\u05e8', '\u05dc\u05e4\u05d9', '\u05d5\u05db\u05df', '\u05d0\u05dc', '\u05d0\u05dd', '\u05e9\u05e0\u05d0\u05de\u05e8', '\u05d6\u05d4', '\u05e2\u05d3', '\u05d3\u05d1\u05e8', '\u05d1\u05df', '\u05de\u05df', '\u05de\u05d4', '\u05d1\u05e0\u05d9', '\u05dc\u05d9', '\u05e9\u05d4\u05d5\u05d0', '\u05d0\u05d9\u05df', '\u05d0\u05e0\u05d9', '\u05dc\u05da', '\u05d9\u05e2\u05e7\u05d1', '\u05d1\u05d5', '\u05e9\u05d4\u05d9\u05d4', '\u05d9\u05e9', '\u05d4\u05d9\u05d0', '\u05d0\u05d1\u05dc', '\u05d4\u05d9\u05d5', '\u05d1\u05dc\u05e9\u05d5\u05df', '\u05d0\u05e3', '\u05d5\u05d4\u05d5\u05d0', '\u05db\u05da', '\u05d0\u05d1\u05e8\u05d4\u05dd', '\u05d0\u05d5\u05de\u05e8', '\u05d0\u05ea\u05d4', '\u05d0\u05d7\u05e8', '\u05e9\u05d0\u05d9\u05df', '\u05de\u05d9', '\u05dc\u05d4\u05dd', '\u05d0\u05d7\u05d3', '\u05db\u05df', '\u05d6\u05d5', '\u05d1\u05d9\u05ea', '\u05d4\u05e8\u05d9', '\u05e2\u05dd', '\u05e4\u05d9', '\u05e9\u05d4\u05e8\u05d9', '\u05d0\u05d9\u05e9', '\u05e9\u05d4\u05d9\u05d5', '\u05d9\u05d5\u05e1\u05e3', '\u05d0\u05d5\u05ea\u05d5', '\u05e9\u05e0\u05d4', '\u05d5\u05d0\u05dd', '\u05d4\u05d0\u05e8\u05e5', '\u05dc\u05d5\u05de\u05e8', '\u05d9\u05d3\u05d9', '\u05d5\u05d0\u05d9\u05df', '\u05e9\u05d0\u05de\u05e8', '\u05d0\u05d3\u05dd', '\u05dc\u05e4\u05d9\u05db\u05da', '\u05d5\u05d0\u05e3', '\u05e2\u05e9\u05d5', '\u05d5\u05e2\u05dc', '\u05d0\u05dc\u05d4\u05d9\u05dd', '\u05dc\u05d4\u05d9\u05d5\u05ea', '\u05d4\u05d9\u05ea\u05d4', '\u05d0\u05d2\u05d3\u05d4', '\u05d0\u05d5', '\u05d0\u05e8\u05e5', '\u05d9\u05d5\u05dd', '\u05e9\u05e0\u05d9', '\u05d5\u05de\u05d3\u05e8\u05e9', '\u05db\u05d0\u05df', '\u05d5\u05d0\u05ea', '\u05db\u05d3\u05d9', '\u05d1\u05d9\u05df', '\u05de\u05e7\u05d5\u05dd', '\u05dc\u05d4', '\u05d4\u05dd', '\u05d1\u05de\u05e7\u05d5\u05dd', '\u05d9\u05e9\u05e8\u05d0\u05dc', '\u05db\u05ea\u05e8\u05d2\u05d5\u05de\u05d5', '\u05e9\u05e0\u05d9\u05dd', '\u05ea\u05d0\u05de\u05e8', '\u05d5\u05d6\u05d4\u05d5', '\u05e0\u05d0\u05de\u05e8', '\u05d3\u05e8\u05da', '\u05dc\u05e4\u05e0\u05d9', '\u05d1\u05ea', '\u05d9\u05e6\u05d7\u05e7', '\u05e0\u05d0', '\u05d1\u05d0', '\u05d5\u05db\u05dc', '\u05d2\u05dd', '\u05d5\u05d6\u05d4', '\u05d1\u05db\u05dc', '\u05de\u05db\u05d0\u05df', '\u05e8\u05d1\u05d9', '\u05db\u05ea\u05d9\u05d1', '\u05e9\u05de\u05d0', '\u05d5\u05d9\u05d4\u05d9', '\u05d4\u05d6\u05d4', '\u05d5\u05d9\u05e9', '\u05d4\u05e0\u05d4', '\u05d0\u05d1\u05d9\u05d5', '\u05d0\u05d5\u05de\u05e8\u05d9\u05dd', '\u05dc\u05db\u05da', '\u05e2\u05dc\u05d9\u05d5', '\u05d5\u05d9\u05d0\u05de\u05e8', '\u05dc\u05de\u05d4', '\u05de\u05e4\u05e0\u05d9', '\u05d0\u05dc\u05d5', '\u05d4\u05db\u05ea\u05d5\u05d1', '\u05d0\u05e6\u05dc', '\u05d5\u05d4\u05d9\u05d4', '\u05e8\u05d1\u05d4', '\u05d4\u05e8\u05d1\u05d4', '\u05d9\u05d5\u05d3\u05e2', '\u05d1\u05d9\u05d5\u05dd', '\u05d0\u05d7\u05ea', '\u05e9\u05e8\u05d4', '\u05e2\u05d5\u05d3', '\u05db\u05d2\u05d5\u05df', '\u05e2\u05dc\u05d9', '\u05db\u05d0\u05e9\u05e8', '\u05d1\u05d1\u05d9\u05ea', '\u05db\u05dc\u05d5\u05de\u05e8', '\u05d5\u05e2\u05d5\u05d3', '\u05d0\u05d5\u05ea\u05dd', '\u05d1\u05d0\u05e8\u05e5', '\u05e6\u05d3\u05d9\u05e7', '\u05d0\u05d1\u05e8\u05dd', '\u05e9\u05d4\u05d9\u05d0', '\u05d1\u05d4', '\u05d0\u05d9\u05e0\u05d5', '\u05e2\u05dc\u05d9\u05d4\u05dd', '\u05d5\u05db\u05d9', '\u05d9\u05d4\u05d9\u05d4', '\u05e2\u05de\u05d5', '\u05dc\u05db\u05dc', '\u05e6\u05e8\u05d9\u05da', '\u05d5\u05d4\u05dc\u05d0', '\u05d6\u05d4\u05d5', '\u05e9\u05de\u05d5', '\u05d5\u05d0\u05dc', '\u05de\u05d4\u05dd', '\u05d5\u05d4\u05d9\u05d0', '\u05d5\u05dc\u05e9\u05d5\u05df', '\u05dc\u05db\u05dd', '\u05e9\u05ea\u05d9', '\u05e9\u05d1\u05d0', '\u05d0\u05d7\u05d9\u05d5', '\u05e2\u05e9\u05d4', '\u05e9\u05db\u05dc', '\u05d5\u05d9\u05e8\u05d0', '\u05d9\u05de\u05d9\u05dd', '\u05e9\u05d4\u05d9\u05ea\u05d4', '\u05de\u05d9\u05d3', '\u05d5\u05d0\u05e0\u05d9', '\u05e2\u05db\u05e9\u05d9\u05d5', '\u05db\u05de\u05d4', '\u05de\u05e9\u05de\u05e9', '\u05d0\u05d7\u05d9', '\u05d9\u05e9\u05de\u05e2\u05d0\u05dc', '\u05d1\u05e9\u05d1\u05d9\u05dc', '\u05e4\u05d9\u05e8\u05e9', '\u05e7\u05d5\u05d3\u05dd', '\u05db\u05d1\u05e8', '\u05d1\u05e0\u05d9\u05dd', '\u05d1\u05e0\u05d9\u05d5', '\u05d0\u05d5\u05ea\u05df', '\u05d4\u05de\u05d9\u05dd', '\u05e4\u05e0\u05d9', '\u05e9\u05d4\u05dd', '\u05de\u05de\u05e0\u05d5', '\u05e7\u05e8\u05d5\u05d9', '\u05d6\u05db\u05e8', '\u05e8\u05d5\u05d7', '\u05dc\u05d0\u05d7\u05e8', '\u05de\u05d2\u05d6\u05e8\u05ea', '\u05d5\u05de\u05d4', '\u05d0\u05d9', '\u05d5\u05d0\u05d7\u05e8', '\u05e0\u05d7', '\u05d5\u05d0\u05ea\u05d4', '\u05d0\u05de\u05e8\u05d5', '\u05d9\u05e6\u05d0']
BOOK = '\u05d1\u05e8\u05d0\u05e9\u05d9\u05ea'          # the book's name
CHAPTER = '\u05e4\u05e8\u05e7'                           # chapter word
PARASHA = '\u05e4\u05e8\u05e9\u05ea'
VIEW = '\u05ea\u05e6\u05d5\u05d2\u05d4 \u05de\u05e9\u05d5\u05dc\u05d1\u05ea'   # combined view
VERSES = [31, 25, 24, 26, 32, 22, 24, 22, 29, 32, 32, 20, 18, 24, 21, 16, 27, 33, 38, 18, 34, 24, 20, 67, 34,
          35, 46, 22, 35, 43, 54, 33, 20, 31, 29, 43, 36, 30, 23, 23, 57, 38, 34, 34, 28, 34, 31, 22, 33, 26]   # 1,533
PARASHA_AT = {1: 0, 6: 1, 12: 2, 18: 3, 23: 4, 25: 5, 28: 6, 32: 7, 37: 8, 41: 9, 44: 10, 47: 11}
COSMETICS = '#nik=1#ip5=<BR>#irfb5=1#rus2=_#sil=5#bs5=24#pr2=<hr><P><br>#pr5=<hr><br>#su2=<p>#su5=<br>#cp1=<small>'
COMMENT_COSMETICS = '#ip5=<BR>#irfb5=1#rus2=_#sil=5#bs5=24#pr2=<hr><p><br>#rep={{=<sup>(^^}}=)</sup>'


def numeral(n):
    """Hebrew numeral (15 / 16 written as 9+6 / 9+7)."""
    out = ''
    for value, letter in ((400, '\u05ea'), (300, '\u05e9'), (200, '\u05e8'), (100, '\u05e7')):
        while n >= value: out += letter; n -= value
    if n in (15, 16): return out + '\u05d8' + ('\u05d5' if n == 15 else '\u05d6')
    tens = '\u05d9\u05db\u05dc\u05de\u05e0\u05e1\u05e2\u05e4\u05e6'
    if n >= 10: out += tens[n // 10 - 1]; n %= 10
    if n: out += '\u05d0\u05d1\u05d2\u05d3\u05d4\u05d5\u05d6\u05d7\u05d8'[n - 1]
    return out


def word(rng, pointed):
    return rng.choice(POINTED_WORDS if pointed else PLAIN_WORDS)


def text_line(rng, length, pointed, commentary):
    parts, size = [], 0
    if commentary and rng.random() < .8:
        lead = ' '.join(word(rng, False) for _ in range(rng.randint(1, 4)))
        parts.append('<b>' + lead + '.</b>'); size += len(lead) + 8
    while size < length:
        r = rng.random()
        if commentary and r < .04:
            piece = '{{' + numeral(rng.randint(1, 30)) + '}}'
        elif commentary and r < .07:
            piece = '<small><small>(' + word(rng, False) + ' ' + numeral(rng.randint(1, 60)) + '.)</small></small>'
        else:
            piece = word(rng, pointed)
        parts.append(piece); size += len(piece) + 1
    return ' '.join(parts) + ('' if commentary else ':')


def write(name, lines):
    with open(os.path.join(OUT, name), 'wb') as f:
        f.write('\r\n'.join(lines).encode('cp1255') + b'\r\n')
    return sum(len(l) for l in lines)


def book(name, unique, title, cosmetics, size, lines_target, label_share, skip_chapters, pointed, commentary, seed):
    """One source: every chapter, a share of the verses labelled, the remaining lines as text (and blank) lines after the labels."""
    rng = random.Random(seed)
    labelled = []
    for chapter, count in enumerate(VERSES, 1):
        if chapter in skip_chapters: labelled.append([]); continue
        verses = [v for v in range(1, count + 1) if rng.random() < label_share] if label_share < 1 else list(range(1, count + 1))
        labelled.append(verses or [1])
    labels = sum(len(v) for v in labelled)
    chapters = sum(1 for v in labelled if v)
    text_lines = max(labels, lines_target - labels - chapters - 2 * 13 - 3)
    per_label = text_lines / labels
    written = text_lines * (.5 if commentary else 1)          # commentaries: every other text line blank
    line_length = max(20, int((size - lines_target * 6) / max(1, written) * (.82 if commentary else 1)))   # tags and lead words come on top
    head = '&UniqueId=' + str(unique) + '&LastLevelIndex=2&GroupId=b1&ForcedBookName=' + title + '&CosmeticsType=' + cosmetics
    out = [head, '$ ' + BOOK + ('' if not commentary else ' - ' + title), '']
    carry = 0.0
    for chapter, verses in enumerate(labelled, 1):
        if chapter in PARASHA_AT: out += ['^ ' + PARASHA + ' ' + word(rng, False), '']
        if not verses: continue
        out += ['~ ' + BOOK + ' ' + CHAPTER + '-' + numeral(chapter), '']
        for verse in verses:
            out.append('! {' + numeral(verse) + '}')
            carry += per_label
            n = max(1, int(carry)); carry -= n
            for i in range(n):
                if commentary and i % 2 == 1: out.append('')
                else: out.append(text_line(rng, int(line_length * rng.uniform(.5, 1.5)), pointed, commentary))
    write(name, out)
    return name


# (file, title, size bytes, lines, label share, skipped chapters, pointed, commentary, cosmetics) - from the real Genesis z_Interleave sources
SOURCES = [
    ('a01_Genesis-' + VERSION + '.txt', BOOK, 194_000, 3242, 1.0, (), True, False, COSMETICS),
    ('i_onqelus-' + VERSION + '.txt', '\u05d0\u05d5\u05e0\u05e7\u05dc\u05d5\u05e1', 194_000, 3248, 1.0, (), True, False, COSMETICS),
    ('e01_Genesis-' + VERSION + '.txt', '\u05d9\u05d5\u05e0\u05ea\u05df', 249_000, 3229, .995, (), True, False, COSMETICS),
    ('c_rashi-' + VERSION + '.txt', '\u05e8\u05e9\u05d9', 297_000, 3371, .70, (), False, True, COMMENT_COSMETICS),
    ('c_siftei-' + VERSION + '.txt', '\u05e9\u05e4\u05ea\u05d9', 409_000, 2425, .50, (), False, True, COMMENT_COSMETICS),
    ('g_ebenezra-' + VERSION + '.txt', '\u05d0\u05d1\u05df \u05e2\u05d6\u05e8\u05d0', 159_000, 2512, .51, (), False, True, '=1608'),
    ('d_ramban-' + VERSION + '.txt', '\u05e8\u05de\u05d1\u05df', 554_000, 2162, .36, (50,), False, True, '=1418'),
    ('h_baalhaturim-' + VERSION + '.txt', '\u05d1\u05e2\u05dc \u05d4\u05d8\u05d5\u05e8\u05d9\u05dd', 87_000, 1376, .27, (49,), False, True, '=1608'),
    ('f_orhachaim-' + VERSION + '.txt', '\u05d0\u05d5\u05e8 \u05d4\u05d7\u05d9\u05d9\u05dd', 580_000, 3514, .38, (50,), False, True, COMMENT_COSMETICS),
    ('j_sforno-' + VERSION + '.txt', '\u05e1\u05e4\u05d5\u05e8\u05e0\u05d5', 159_000, 2478, .51, (), False, True, '=1608'),
    ('k_keliyakar-' + VERSION + '.txt', '\u05db\u05dc\u05d9 \u05d9\u05e7\u05e8', 435_000, 1531, .18, (47, 48, 50), False, True, '=1418'),
    ('m_daatzkenim-' + VERSION + '.txt', '\u05d3\u05e2\u05ea \u05d6\u05e7\u05e0\u05d9\u05dd', 101_000, 943, .17, (48, 49, 50), False, True, '=1608'),
]

for i, (name, title, size, lines, share, skip, pointed, commentary, cosmetics) in enumerate(SOURCES):
    book(name, 1600 + i, title, cosmetics, size, lines, share, set(skip), pointed, commentary, seed=i + 1)

ini = ['&MixedDisplay=2&ForcedBookName=' + VIEW + '&LastLevelIndex=2&GroupId=b1&UniqueId=1424&CosmeticsType=#nik=1#sem=^#ip5=<BR>#irfb5=1'
       '#rus2=_#sil=5#bs1=12#bs2=26#bs5=40#pr2=<br>#pr5=<hr><br><center>#su5=</center><br><hr><br>#cp1=<small><small><p>#',
       '$ ' + BOOK, '', '[General]', 'FilesNumber=' + str(len(SOURCES)) + '\t\t// files', 'CommonPrefix="<BR><BR>"', 'CommonSuffix="<br>"', 'CommonMiddle=""', '']
for i, (name, title, *_rest) in enumerate(SOURCES, 1):
    if i == 1: prefix, suffix = '', ''
    else:
        font = 'FONT4' if i <= 3 else 'FONT3'
        prefix = "<span style=''color=#3377cc; font-size:0%; font-family:" + font + "''>"
        suffix = '<small> (' + title + ') </small><BR><BR></span>'
    ini += ['[File' + str(i) + ']', 'Title="' + title + '"', 'FileName="' + name + '"\t\t// in current folder',
            'Prefix="' + prefix + '"', 'Suffix="' + suffix + '"', 'Zoom=0', 'SmallFactor=0', 'Protected=0', '']
write('z_Interleave-' + VERSION + '.txt', ini)
print('written', len(SOURCES), 'sources + z_Interleave-' + VERSION + '.txt to', os.path.abspath(OUT))
