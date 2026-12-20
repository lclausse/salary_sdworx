"""Sort and rename payslip PDFs into  payslips/<provider>/YYYY_MM_<provider>[_supplementary]_<calc date>.pdf

Usage (dry run, nothing is touched):
    python organize_payslips.py                       # looks at sdworks*, acerta*, payslips
    python organize_payslips.py C:\\path\\to\\new_downloads
Apply the moves:
    python organize_payslips.py --apply [folders...]

Files are moved, never copied or deleted.
  - A PDF whose content is already in payslips/ (same payslip downloaded twice, even
    under another name) is moved to archive/duplicates/.
  - A PDF that no parser recognises stays where it is and is listed.
A log (old name -> new name) is appended to payslips/rename_log.csv.
"""

import argparse
import csv
import shutil
import sys
from pathlib import Path

from loader import find_pdfs
from parsers import UnknownFormat, parse_pdf

BASE = Path(__file__).resolve().parent
DEFAULT_SOURCES = ["sdworks*", "acerta*", "payslips"]


def target_name(slip):
    parts = [f"{slip.period:%Y_%m}", slip.provider]
    if slip.kind != "regular":
        parts.append(slip.kind)
    if slip.issued:
        parts.append(f"{slip.issued:%Y_%m_%d}")
    return "_".join(parts)


def free_name(folder, stem, taken, current=None):
    new, n = folder / f"{stem}.pdf", 1
    while new in taken or (new.exists() and new != current):
        n += 1
        new = folder / f"{stem}_{n}.pdf"
    taken.add(new)
    return new


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawTextHelpFormatter)
    ap.add_argument("sources", nargs="*", help="folders to scan (default: sdworks*, acerta*, payslips)")
    ap.add_argument("--dest", default=str(BASE / "payslips"), help="destination root (default: ./payslips)")
    ap.add_argument("--archive", default=str(BASE / "archive"), help="archive root (default: ./archive)")
    ap.add_argument("--apply", action="store_true", help="really move the files")
    args = ap.parse_args()

    dest, archive = Path(args.dest).resolve(), Path(args.archive).resolve()
    if args.sources:
        sources = [Path(s).resolve() for s in args.sources]
    else:
        sources = sorted({p.resolve() for pattern in DEFAULT_SOURCES
                          for p in BASE.glob(pattern) if p.is_dir()})
    if not sources:
        print("Nothing to do: no source folder found.")
        return
    # payslips already in the destination are processed first: they are the ones kept
    sources.sort(key=lambda s: (s != dest, str(s)))
    if dest not in sources and dest.exists():
        sources.insert(0, dest)

    moves, duplicates, unknown = [], [], []
    seen, taken, taken_archive = {}, set(), set()
    for src in sources:
        for pdf in find_pdfs(src):
            try:
                slip = parse_pdf(pdf)
            except UnknownFormat:
                unknown.append((pdf, "unknown format"))
                continue
            except Exception as error:
                unknown.append((pdf, f"error: {error}"))
                continue

            key = slip.fingerprint()
            if key in seen:
                new = free_name(archive / "duplicates" / slip.provider, pdf.stem, taken_archive)
                duplicates.append((pdf, new, seen[key]))
                continue
            new = free_name(dest / slip.provider, target_name(slip), taken, current=pdf)
            seen[key] = new
            if new != pdf:
                moves.append((pdf, new))

    def short(p):
        try:
            return p.resolve().relative_to(BASE)
        except ValueError:
            return p

    for old, new in moves:
        print(f"{short(old)}  ->  {short(new)}")
    for old, new, same in duplicates:
        print(f"DUPLICATE of {short(same)}:  {short(old)}  ->  {short(new)}")
    for pdf, why in unknown:
        print(f"LEFT IN PLACE ({why}): {short(pdf)}")
    print(f"\n{len(moves)} to sort, {len(duplicates)} duplicate(s) to archive, {len(unknown)} left in place.")

    if not args.apply:
        print("Dry run. Add --apply to move the files.")
        return

    log = dest / "rename_log.csv"
    dest.mkdir(parents=True, exist_ok=True)
    new_log = not log.exists()
    with open(log, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new_log:
            w.writerow(["old", "new"])
        for old, new in moves + [(o, n) for o, n, _ in duplicates]:
            new.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(old), str(new))
            w.writerow([str(old), str(new)])
    print(f"Done. Log: {log}")


if __name__ == "__main__":
    sys.exit(main())
