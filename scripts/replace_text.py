"""Replace text in a Word (.docx) file as ONE tracked change.

The anchored phrase becomes a tracked deletion and the replacement a tracked insertion
right after it — exactly what a human editing with Track Changes on produces. Works in
any story (body, headers, footers, footnotes); Track Changes recording is turned on.

    python scripts/replace_text.py --file r.docx --anchor-text "Q3 figures" \
        --text "Q3 (final) figures" --author "Alex Morgan"
    python scripts/replace_text.py --file r.docx --anchor-text "DRAFT" --part header1 \
        --text "FINAL" --author "Alex Morgan"
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import _cli                       # noqa: E402


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Replace text as one tracked change in a Word file.")
    ap.add_argument("--file", required=True)
    _cli.add_anchor_args(ap)
    ap.add_argument("--text", required=True, help="the replacement text")
    ap.add_argument("--author", required=True)
    ap.add_argument("--date", help="ISO-8601 timestamp (default: now, UTC)")
    args = ap.parse_args(argv)

    def go():
        _cli.docx_only(args.file).replace_tracked(args.file, _cli.anchor_from(args), args.text,
                                                  author=args.author, date=args.date)
        print("replaced (tracked)")
        return _cli.EXIT_OK

    return _cli.run(go)


if __name__ == "__main__":
    sys.exit(main())
