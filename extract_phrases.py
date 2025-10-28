"""
extract_phrases_from_word.py

Usage:
    python3 extract_phrases_from_word.py GIZA++_aligned+sentences.docx

Reads a Word document containing bilingual alignment tables (EN↔RO)
and extracts all consistent phrase pairs from each table.

Output:
  - Prints the consistent phrase pairs per table.
  - Writes them all into 'phrases_output.txt' for easy saving.

Requires: python-docx  (auto-installs if missing)
"""

import sys, os, re, subprocess
from collections import defaultdict, Counter

try:
    import docx
except ImportError:
    print("Installing python-docx ...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "python-docx"])
    import docx

def cell_text(cell):
    """Extract normalized text from a Word table cell."""
    txt = "\n".join(p.text.strip() for p in cell.paragraphs if p.text.strip())
    return re.sub(r'\s+', ' ', txt).strip()

def extract_alignments_from_table(table):
    """Parse one matrix-style alignment table: first row = EN tokens, first col = RO tokens."""
    if len(table.rows) < 2 or len(table.rows[0].cells) < 2:
        return None

    eng_tokens = [cell_text(c) for c in table.rows[0].cells[1:] if cell_text(c)]
    ro_tokens = [cell_text(r.cells[0]) for r in table.rows[1:] if cell_text(r.cells[0])]

    pairs = []
    for r_idx, row in enumerate(table.rows[1:], start=0):  # romanian index
        for c_idx, cell in enumerate(row.cells[1:], start=0):  # english index
            val = cell_text(cell)
            if val and re.search(r'[Xx1]', val):  # detect marked alignments
                pairs.append((c_idx, r_idx))

    if not (eng_tokens and ro_tokens and pairs):
        return None

    return eng_tokens, ro_tokens, pairs

def extract_consistent_phrases(src_tokens, tgt_tokens, align_pairs, max_len=200):
    """Och & Ney phrase extraction algorithm."""
    src2t = defaultdict(set)
    tgt2s = defaultdict(set)
    for si, ti in align_pairs:
        if 0 <= si < len(src_tokens) and 0 <= ti < len(tgt_tokens):
            src2t[si].add(ti)
            tgt2s[ti].add(si)

    phrase_counts = Counter()
    for si in range(len(src_tokens)):
        for sj in range(si, min(len(src_tokens), si + max_len)):
            aligned_t = set()
            for s in range(si, sj + 1):
                aligned_t |= src2t.get(s, set())
            if not aligned_t:
                continue
            t_min, t_max = min(aligned_t), max(aligned_t)
            # consistency check
            consistent = True
            for t in range(t_min, t_max + 1):
                for s in tgt2s.get(t, set()):
                    if s < si or s > sj:
                        consistent = False
                        break
                if not consistent:
                    break
            if not consistent:
                continue
            # enumerate all target sub-spans
            for ti in range(t_min, t_max + 1):
                for tj in range(ti, min(t_max + 1, ti + max_len)):
                    bad = False
                    for t in range(ti, tj + 1):
                        for s in tgt2s.get(t, set()):
                            if s < si or s > sj:
                                bad = True
                                break
                        if bad:
                            break
                    if bad:
                        continue
                    s_phrase = " ".join(src_tokens[si:sj + 1])
                    t_phrase = " ".join(tgt_tokens[ti:tj + 1])
                    phrase_counts[(s_phrase, t_phrase)] += 1
    return phrase_counts

# --- main ---
def main(docx_path):
    if not os.path.exists(docx_path):
        print("File not found:", docx_path)
        sys.exit(1)

    doc = docx.Document(docx_path)
    tables = doc.tables
    print(f"\nFound {len(tables)} tables in {os.path.basename(docx_path)}\n")

    all_phrases = []
    out_lines = []

    for ti, table in enumerate(tables):
        parsed = extract_alignments_from_table(table)
        if not parsed:
            print(f"Table {ti}: not a valid alignment matrix, skipping.")
            continue
        eng, ro, pairs = parsed
        phrases = extract_consistent_phrases(eng, ro, pairs)
        print(f"Table {ti}: {len(phrases)} consistent phrase pairs extracted.")
        out_lines.append(f"\n=== Table {ti} ===")
        out_lines.append(f"EN: {' '.join(eng)}")
        out_lines.append(f"RO: {' '.join(ro)}")
        out_lines.append(f"Alignments: {len(pairs)} links\n")
        for (s, t), c in phrases.most_common(20):  # show top 20
            out_lines.append(f"{s} ||| {t} ||| {c}")
        all_phrases.append(phrases)

    out_path = "phrases_output.txt"
    with open(out_path, "w", encoding="utf-8") as fout:
        fout.write("\n".join(out_lines))
    print(f"\nAll done! Extracted phrases saved in {out_path}")
    print("Open this file to see the consistent phrases for each table.\n")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python3 extract_phrases_from_word.py <word_file.docx>")
        sys.exit(1)
    main(sys.argv[1])
