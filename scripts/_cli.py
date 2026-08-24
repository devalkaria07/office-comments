"""Shared CLI plumbing: file-type dispatch, error -> exit-code mapping, human-readable listing.

Each per-action CLI (list/add/reply/resolve/delete) detects the format from the file
extension and dispatches to the matching module. Output is ASCII-only (Windows-console safe).
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path

import _docx_comments
import _xlsx_comments
import _pptx_comments
import _docx_revisions
from _errors import (CommentError, UnsupportedFile, AnchorNotFound, AmbiguousAnchor,
                     CommentNotFound, RevisionNotFound, EXIT_OK, EXIT_GENERIC, EXIT_BAD_FILE,
                     EXIT_ANCHOR, EXIT_AMBIGUOUS, EXIT_NO_COMMENT, EXIT_NO_REVISION)

EXIT_OK = EXIT_OK  # re-export for the scripts

_MODULES = {".docx": _docx_comments, ".xlsx": _xlsx_comments, ".pptx": _pptx_comments}


def module_for(path):
    ext = Path(path).suffix.lower()
    mod = _MODULES.get(ext)
    if mod is None:
        raise UnsupportedFile(f"unsupported file type {ext!r}; use .docx, .xlsx or .pptx")
    if not Path(path).exists():
        raise UnsupportedFile(f"file not found: {path}")
    return mod


def docx_only(path):
    """Return the tracked-changes module for a .docx, or a clear error otherwise. Tracked changes
    are a Word-only feature (Excel's revision system is deprecated; PowerPoint has none)."""
    _require_docx(path, "tracked changes are a Word-only feature (Excel revisions are "
                        "deprecated, PowerPoint has none)")
    return _docx_revisions


def _require_docx(path, why):
    ext = Path(path).suffix.lower()
    if ext != ".docx":
        raise UnsupportedFile(f"{why}; {ext!r} is not supported")
    if not Path(path).exists():
        raise UnsupportedFile(f"file not found: {path}")


def docx_path(path):
    """Validate a .docx path for the Word-only editing commands (edit_text / apply_edits).
    Same checks as docx_only, its own wording — these commands don't use tracked changes."""
    _require_docx(path, "this command edits Word files only")


# --- shared anchor flags, so every Word editing command takes the same ones -------------

def add_anchor_args(ap, *, part=True) -> None:
    """Add the standard Word anchor flags to an argparse parser."""
    ap.add_argument("--anchor-text", dest="anchor_text", help="the phrase to act on")
    ap.add_argument("--occurrence", type=int, help="which match of --anchor-text (1-based)")
    ap.add_argument("--paragraph", type=int, help="act on the Nth paragraph's text")
    if part:
        ap.add_argument("--part", help="pin the search to one story part "
                                       "(e.g. header1, footer2, footnotes)")


def anchor_from(args):
    """Build the anchor dict from parsed args — one implementation for every command."""
    if args.paragraph is not None:
        anchor = {"paragraph": args.paragraph}
    elif args.anchor_text:
        anchor = {"text": args.anchor_text, "occurrence": args.occurrence}
    else:
        raise AnchorNotFound('need --anchor-text "phrase" (optional --occurrence N) '
                             'or --paragraph N')
    if getattr(args, "part", None):
        anchor["part"] = args.part
    return anchor


def run(fn) -> int:
    """Execute fn(); translate expected errors into stable exit codes."""
    try:
        return fn()
    except AmbiguousAnchor as e:
        print(f"error: ambiguous anchor - {e}", file=sys.stderr)
        return EXIT_AMBIGUOUS
    except AnchorNotFound as e:
        print(f"error: anchor not found - {e}", file=sys.stderr)
        return EXIT_ANCHOR
    except RevisionNotFound as e:
        print(f"error: {e}", file=sys.stderr)
        return EXIT_NO_REVISION
    except CommentNotFound as e:
        print(f"error: {e}", file=sys.stderr)
        return EXIT_NO_COMMENT
    except UnsupportedFile as e:
        print(f"error: {e}", file=sys.stderr)
        return EXIT_BAD_FILE
    except zipfile.BadZipFile:
        print("error: not a valid Office file (corrupt or not a .docx/.xlsx/.pptx)", file=sys.stderr)
        return EXIT_BAD_FILE
    except CommentError as e:
        print(f"error: {e}", file=sys.stderr)
        return EXIT_GENERIC
    except Exception as e:  # noqa: BLE001 - last-resort guard for a CLI boundary
        print(f"error: {type(e).__name__}: {e}", file=sys.stderr)
        return EXIT_GENERIC


def print_human(records) -> None:
    if not records:
        print("(no comments)")
        return
    by_thread = {}
    for r in records:
        by_thread.setdefault(r["thread_id"], []).append(r)
    roots = [r for r in records if not r["is_reply"]]
    for root in roots:
        state = "RESOLVED" if root["resolved"] else "open"
        print(f"[{root['id']}] {root['location']}  ({state})")
        if root.get("anchor_text"):
            snippet = root["anchor_text"].replace("\n", " ")[:70]
            print(f"     on: {snippet!r}")
        print(f"     {root['author']}: {root['text']}")
        for r in by_thread.get(root["thread_id"], []):
            if r["is_reply"]:
                print(f"       reply [{r['id']}] {r['author']}: {r['text']}")
        print()


def print_revisions(records) -> None:
    if not records:
        print("(no tracked changes)")
        return
    for r in records:
        who = r.get("author") or "?"
        loc = r.get("location") or ""
        head = f"[{r['id']}] {r['type']}  by {who}"
        if loc:
            head += f"  ({loc})"
        print(head)
        text = (r.get("text") or "").replace("\n", " ")
        if text:
            print(f"     {text[:70]!r}" + ("..." if len(text) > 70 else ""))
