"""Smoke test: v0.3.0 Word editing commands — replace_tracked, direct edits, apply_edits.

Asserts: tracked replace = deletion + insertion with consecutive ids (accept -> new text,
reject -> original); direct edits leave NO revisions and never touch settings.xml; a
direct edit in a header changes only that part; the batch applies sequentially (a later
anchor can match text an earlier edit inserted), is all-or-nothing on failure, validates
the whole spec upfront, and --dry-run leaves the file byte-identical.

Run: python tests/smoke_docx_edits.py
"""
import os
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
import _docx_batch as B              # noqa: E402
import _docx_comments as dc          # noqa: E402
import _docx_edit as E               # noqa: E402
import _docx_revisions as R          # noqa: E402
import _errors                       # noqa: E402
from _ooxml_zip import patch_parts   # noqa: E402
from docx import Document            # noqa: E402
from lxml import etree               # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
DOC = "word/document.xml"
HDR = "word/header1.xml"
_tmp = tempfile.mkdtemp(prefix="docx_edits_")
_n = [0]


def _w(t):
    return f"{{{W}}}{t}"


def _newpath():
    _n[0] += 1
    return os.path.join(_tmp, f"t{_n[0]}.docx")


def _base(path, text="Hello cruel world."):
    d = Document()
    d.add_paragraph(text)
    d.save(path)


def _parts(path):
    with zipfile.ZipFile(path) as z:
        return {i.filename: z.read(i.filename) for i in z.infolist()}


def _text(path, part=DOC):
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read(part))
    return "".join(t.text or "" for t in root.iter(_w("t")))


def _opens(path):
    try:
        Document(path)
        return True
    except Exception as e:  # noqa: BLE001
        return f"{type(e).__name__}: {e}"


def _add_header(path, text):
    def mut(ps):
        hdr = etree.Element(_w("hdr"), nsmap={"w": W})
        p = etree.SubElement(hdr, _w("p"))
        r = etree.SubElement(p, _w("r"))
        t = etree.SubElement(r, _w("t"))
        t.text = text
        ps.add_xml_part(HDR, hdr)
        ps.ensure_content_type(
            "/" + HDR, "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml")
        rid = ps.rels_for(DOC).add_rel(RNS + "/header", "header1.xml")
        root = ps.get_xml(DOC)
        sect = root.find(_w("body")).find(_w("sectPr"))
        ref = etree.Element(_w("headerReference"))
        ref.set(_w("type"), "default")
        ref.set(f"{{{RNS}}}id", rid)
        sect.insert(0, ref)
        ps.set_xml(DOC, root)
    patch_parts(path, mut)


# ---- v0.3.1 review-gate regressions -------------------------------------
def _rich_para(path, kind):
    """A paragraph whose anchored phrase straddles content a text edit must not destroy."""
    _base(path, "The revenue figure is wrong.")
    if kind == "comment":
        dc.add_comment(path, {"text": "revenue"}, "check", author="A")
        return

    def mut(ps):
        # Rebuild as: "The revenue " + <the thing> + "figure is wrong." so the anchored
        # phrase genuinely straddles it (its own text, if any, is not part of the phrase).
        root = ps.get_xml(DOC)
        para = root.find(".//" + _w("p"))
        for r in para.findall(_w("r")):
            para.remove(r)
        r0 = etree.SubElement(para, _w("r"))
        t0 = etree.SubElement(r0, _w("t"))
        t0.text = "The revenue "
        t0.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        if kind == "tracked-del":
            dl = etree.SubElement(para, _w("del"))
            dl.set(_w("id"), "77")
            dl.set(_w("author"), "Old")
            dl.set(_w("date"), "2026-01-01T00:00:00Z")
            dr = etree.SubElement(dl, _w("r"))
            dt = etree.SubElement(dr, _w("delText"))
            dt.text = "gone "
        else:
            r = etree.SubElement(para, _w("r"))
            if kind == "drawing":
                etree.SubElement(r, _w("drawing"))
            else:
                fr = etree.SubElement(r, _w("footnoteReference"))
                fr.set(_w("id"), "2")
        r1 = etree.SubElement(para, _w("r"))
        t1 = etree.SubElement(r1, _w("t"))
        t1.text = "figure is wrong."
        ps.set_xml(DOC, root)
    patch_parts(path, mut)


def _linkdoc(path):
    """Visit <hyperlink>Google</hyperlink> today."""
    _base(path, "x")

    def mut(ps):
        root = ps.get_xml(DOC)
        para = root.find(".//" + _w("p"))
        for r in para.findall(_w("r")):
            para.remove(r)
        r0 = etree.SubElement(para, _w("r"))
        t0 = etree.SubElement(r0, _w("t"))
        t0.text = "Visit "
        t0.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        link = etree.SubElement(para, _w("hyperlink"))
        link.set(_w("anchor"), "top")
        lr = etree.SubElement(link, _w("r"))
        lt = etree.SubElement(lr, _w("t"))
        lt.text = "Google"
        r1 = etree.SubElement(para, _w("r"))
        t1 = etree.SubElement(r1, _w("t"))
        t1.text = " today."
        t1.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        ps.set_xml(DOC, root)
    patch_parts(path, mut)


def review_gate_cases(fails):
    # (1a) DIRECT edits remove runs outright, so a span containing a comment/footnote
    #      reference mark or an embedded object must REFUSE rather than destroy it
    phrase = "The revenue figure is wrong."
    direct_ops = (("direct delete", lambda f: E.delete_direct(f, {"text": phrase})),
                  ("direct replace", lambda f: E.replace_direct(f, {"text": phrase}, "X")))
    for kind, needle in (("comment", "reference mark"), ("footnote", "reference mark"),
                         ("drawing", "embedded image")):
        for label, call in direct_ops:
            f = _newpath()
            _rich_para(f, kind)
            before = _parts(f)
            try:
                call(f)
                fails.append(kind + "/" + label + ": expected a refusal, the call succeeded")
            except _errors.AnchorNotFound as e:
                if needle not in str(e):
                    fails.append(kind + "/" + label + ": message lacks " + needle + ": " + str(e))
            except Exception as e:  # noqa: BLE001
                fails.append(kind + "/" + label + ": wrong error " + type(e).__name__ + ": " + str(e))
            if _parts(f) != before:
                fails.append(kind + "/" + label + ": file modified despite the refusal")

    # (1b) TRACKED edits destroy nothing - they re-parent runs into a w:del, exactly as
    #      real Word does (verified via Word COM: Word moves the footnoteReference run,
    #      and a comment's reference run AND both range markers, inside its own w:del).
    #      So these must SUCCEED, carry the mark along, and reject back to the original.
    for kind, marker in (("footnote", "footnoteReference"),
                         ("drawing", "drawing"),
                         ("comment", "commentReference")):
        f = _newpath()
        _rich_para(f, kind)
        try:
            R.delete_tracked(f, {"text": phrase}, author="A")
        except Exception as e:  # noqa: BLE001
            fails.append(kind + "/tracked delete: refused a native Word operation ("
                         + type(e).__name__ + ": " + str(e) + ")")
            continue
        with zipfile.ZipFile(f) as z:
            root = etree.fromstring(z.read(DOC))
        dl = root.find(".//" + _w("del"))
        if dl is None:
            fails.append(kind + "/tracked delete: no w:del written")
            continue
        if dl.find(".//" + _w(marker)) is None:
            fails.append(kind + "/tracked delete: " + marker + " was not carried into the w:del")
        if kind == "comment":
            for tag in ("commentRangeStart", "commentRangeEnd"):
                if dl.find(".//" + _w(tag)) is None:
                    fails.append("comment/tracked delete: " + tag + " left outside the w:del "
                                 "(rejecting would collapse the comment's range)")
        R.reject_all(f)
        if _text(f) != phrase:
            fails.append(kind + "/tracked delete: reject did not restore " + repr(phrase)
                         + " (got " + repr(_text(f)) + ")")
        with zipfile.ZipFile(f) as z:
            if _w(marker).split("}")[1].encode() not in z.read(DOC):
                fails.append(kind + "/tracked delete: " + marker + " lost after reject")

    # (1c) another author's tracked deletion inside the span is refused on BOTH paths -
    #      moving it would restore their text in the wrong place if they reject it
    for label, call in (("direct delete", lambda f: E.delete_direct(f, {"text": phrase})),
                        ("tracked delete", lambda f: R.delete_tracked(f, {"text": phrase}, author="A"))):
        f = _newpath()
        _rich_para(f, "tracked-del")
        before = _parts(f)
        try:
            call(f)
            fails.append("tracked-del/" + label + ": expected a refusal, the call succeeded")
        except _errors.AnchorNotFound as e:
            if "tracked deletion" not in str(e):
                fails.append("tracked-del/" + label + ": message lacks 'tracked deletion': " + str(e))
        except Exception as e:  # noqa: BLE001
            fails.append("tracked-del/" + label + ": wrong error " + type(e).__name__ + ": " + str(e))
        if _parts(f) != before:
            fails.append("tracked-del/" + label + ": file modified despite the refusal")

    # (2) inserting mid-hyperlink stays put; inserting at its end hoists outside the link
    f = _newpath()
    _linkdoc(f)
    E.insert_direct(f, {"text": "Goo"}, "[X]")
    if _text(f) != "Visit Goo[X]gle today.":
        fails.append("mid-link insert: got " + repr(_text(f)))
    f = _newpath()
    _linkdoc(f)
    E.insert_direct(f, {"text": "Google"}, "[X]")
    with zipfile.ZipFile(f) as z:
        root = etree.fromstring(z.read(DOC))
    link = root.find(".//" + _w("hyperlink"))
    if "[X]" in "".join(t.text or "" for t in link.iter(_w("t"))):
        fails.append("end-of-link insert: new text landed INSIDE the hyperlink")

    # (3) commenting around/inside a hyperlink: the comment must cover EXACTLY the phrase
    #     asked for (the range markers therefore stay with the span, inside the link when
    #     the comment covers only part of it - hoisting them widened the comment to the
    #     whole link, measured in desktop Word), while the reference MARK is hoisted out so
    #     it never becomes part of the link itself.
    for phrase in ("Visit Google", "Goo", "Google"):
        f = _newpath()
        _linkdoc(f)
        dc.add_comment(f, {"text": phrase}, "note", author="A")
        recs = dc.list_comments(f)
        if len(recs) != 1 or recs[0]["anchor_text"] != phrase:
            got = [r["anchor_text"] for r in recs]
            fails.append("comment scope on " + repr(phrase) + ": anchor_text " + repr(got))
        x = _parts(f)[DOC].decode()
        h0, h1 = x.find("<w:hyperlink"), x.find("</w:hyperlink>")
        at = x.find("commentReference")
        if h0 < at < h1:
            fails.append("comment on " + repr(phrase)
                         + ": the reference mark was written inside the hyperlink")
        # ORDER matters: the mark must follow the range END. Placed inside the range,
        # the skill's own reader still reports the right anchor text but Word computes
        # an EMPTY comment scope - a defect only real Word reveals.
        if not (x.find("commentRangeStart") < x.find("commentRangeEnd") < at):
            fails.append("comment on " + repr(phrase) + ": marker order is start/end/ref "
                         "violated (Word would show an empty comment scope)")
        if (o := _opens(f)) is not True:
            fails.append("comment on " + repr(phrase) + ": won't open: " + str(o))

    # (4) an XML comment node in the tree must not crash revision authoring
    f = _newpath()
    _base(f, "Hello world.")

    def add_xml_comment(ps):
        root = ps.get_xml(DOC)
        root.find(_w("body")).append(etree.Comment("build stamp"))
        ps.set_xml(DOC, root)
    patch_parts(f, add_xml_comment)
    try:
        R.insert_tracked(f, {"text": "world"}, "!", author="A")
    except Exception as e:  # noqa: BLE001
        fails.append("xml-comment node: authoring crashed with " + type(e).__name__ + ": " + str(e))

    # (5) quoted numbers / booleans are aggregated spec errors, never a raw TypeError,
    #     and a rejected spec never changes the file
    f = _newpath()
    _base(f, "Hello cruel world.")
    cid = dc.add_comment(f, {"text": "cruel"}, "q", author="A")
    dc.set_status(f, cid, True)
    specs = (
        ({"author": "A", "edits": [{"action": "insert", "anchor": {"paragraph": "1"}, "text": "!"}]},
         '"paragraph" must be a number'),
        ({"author": "A", "edits": [{"action": "replace", "anchor": {"text": "x", "occurrence": "2"},
                                    "text": "y"}]}, '"occurrence" must be a number'),
        ({"author": "A", "edits": [{"action": "resolve", "comment_id": cid, "resolved": "false"}]},
         '"resolved" must be true or false'),
    )
    for spec, needle in specs:
        try:
            B.apply_edits(f, spec)
            fails.append("typed-spec: expected CommentError for " + needle)
        except _errors.CommentError as e:
            if needle not in str(e):
                fails.append("typed-spec: message lacks " + needle + ": " + str(e))
        except Exception as e:  # noqa: BLE001
            fails.append("typed-spec: raw " + type(e).__name__ + " escaped validate(): " + str(e))
    if not all(r["resolved"] for r in dc.list_comments(f)):
        fails.append("typed-spec: a rejected resolve spec still changed the thread")

    # (6) tracked insert-before is reachable
    f = _newpath()
    _base(f, "Hello world.")
    R.insert_tracked(f, {"text": "world"}, "wide ", author="A", before=True)
    R.accept_all(f)
    if _text(f) != "Hello wide world.":
        fails.append("insert before: got " + repr(_text(f)))

    # (7) revision ids stay unique when the only existing revision is a numbering change
    f = _newpath()
    _base(f, "Hello world.")

    def add_numbering(ps):
        root = ps.get_xml(DOC)
        para = root.find(".//" + _w("p"))
        ppr = etree.SubElement(para, _w("pPr"))
        npr = etree.SubElement(ppr, _w("numPr"))
        ins = etree.SubElement(npr, _w("ins"))
        ins.set(_w("id"), "500")
        ins.set(_w("author"), "Old")
        ins.set(_w("date"), "2026-01-01T00:00:00Z")
        ps.set_xml(DOC, root)
    patch_parts(f, add_numbering)
    R.insert_tracked(f, {"text": "world"}, "!", author="A")
    with zipfile.ZipFile(f) as z:
        ids = [el.get(_w("id")) for el in etree.fromstring(z.read(DOC)).iter(_w("ins"))]
    if len(ids) != len(set(ids)):
        fails.append("revision id collision with an existing numbering change: " + repr(ids))


    # (9) a content control: inserting before its first run must land BESIDE the control,
    #     never between w:sdtPr and w:sdtContent (markup no schema allows, which Word
    #     silently repairs by pulling the new text INSIDE the control)
    f = _newpath()
    _base(f, "x")

    def sdt_doc(ps):
        root = ps.get_xml(DOC)
        para = root.find(".//" + _w("p"))
        for r in para.findall(_w("r")):
            para.remove(r)
        r0 = etree.SubElement(para, _w("r"))
        t0 = etree.SubElement(r0, _w("t"))
        t0.text = "Start "
        t0.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        sdt = etree.SubElement(para, _w("sdt"))
        etree.SubElement(sdt, _w("sdtPr"))
        sc = etree.SubElement(sdt, _w("sdtContent"))
        sr = etree.SubElement(sc, _w("r"))
        st = etree.SubElement(sr, _w("t"))
        st.text = "CONTROLTEXT"
        ps.set_xml(DOC, root)
    patch_parts(f, sdt_doc)
    E.insert_direct(f, {"text": "CONTROLTEXT"}, "[X]", before=True)
    with zipfile.ZipFile(f) as z:
        root = etree.fromstring(z.read(DOC))
    sdt = root.find(".//" + _w("sdt"))
    kids = [c.tag.rsplit("}", 1)[1] for c in sdt]
    if kids != ["sdtPr", "sdtContent"]:
        fails.append("content control: insert-before produced invalid children " + repr(kids))
    if (o := _opens(f)) is not True:
        fails.append("content control: won't open: " + str(o))

    # (10) a container holding ONLY a picture (no text) inside the span must be refused -
    #      it cannot be moved, so it would otherwise be silently relocated past the edit
    f = _newpath()
    _base(f, "x")

    def pic_control(ps):
        root = ps.get_xml(DOC)
        para = root.find(".//" + _w("p"))
        for r in para.findall(_w("r")):
            para.remove(r)
        r0 = etree.SubElement(para, _w("r"))
        t0 = etree.SubElement(r0, _w("t"))
        t0.text = "keep "
        t0.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        sdt = etree.SubElement(para, _w("sdt"))
        etree.SubElement(sdt, _w("sdtPr"))
        sc = etree.SubElement(sdt, _w("sdtContent"))
        pr = etree.SubElement(sc, _w("r"))
        etree.SubElement(pr, _w("drawing"))
        r1 = etree.SubElement(para, _w("r"))
        t1 = etree.SubElement(r1, _w("t"))
        t1.text = "end"
        ps.set_xml(DOC, root)
    patch_parts(f, pic_control)
    for label, call in (("tracked", lambda g: R.delete_tracked(g, {"text": "keep end"}, author="A")),
                        ("direct", lambda g: E.delete_direct(g, {"text": "keep end"}))):
        g = _newpath()
        shutil.copy(f, g)
        before = _parts(g)
        try:
            call(g)
            fails.append("picture-only container/" + label + ": expected a refusal")
        except _errors.AnchorNotFound:
            pass
        except Exception as e:  # noqa: BLE001
            fails.append("picture-only container/" + label + ": wrong error "
                         + type(e).__name__ + ": " + str(e))
        if _parts(g) != before:
            fails.append("picture-only container/" + label + ": file modified despite refusal")

    # (11) a footnote explicitly typed "normal" is authored content, not Word's separator
    #      boilerplate - it must stay enumerable and editable
    f = _newpath()
    _base(f, "Body.")
    FN = "word/footnotes.xml"

    def add_notes(ps):
        fns = etree.Element(_w("footnotes"), nsmap={"w": W})
        for ftype, txt in ((None, "UNTYPED FOOTNOTE"),
                           ("normal", "EXPLICIT NORMAL FOOTNOTE"),
                           ("separator", "SEPARATOR BOILERPLATE")):
            fn = etree.SubElement(fns, _w("footnote"))
            if ftype:
                fn.set(_w("type"), ftype)
            fp = etree.SubElement(fn, _w("p"))
            fr = etree.SubElement(fp, _w("r"))
            ft = etree.SubElement(fr, _w("t"))
            ft.text = txt
        ps.add_xml_part(FN, fns)
        ps.ensure_content_type(
            "/" + FN,
            "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml")
        ps.rels_for(DOC).add_rel(RNS + "/footnotes", "footnotes.xml")
    patch_parts(f, add_notes)
    try:
        R.insert_tracked(f, {"text": "EXPLICIT NORMAL FOOTNOTE"}, "!", author="A")
    except Exception as e:  # noqa: BLE001
        fails.append('footnote typed "normal": not anchorable (' + type(e).__name__
                     + ": " + str(e) + ")")
    with zipfile.ZipFile(f) as z:
        notes = z.read(FN).decode()
    if "SEPARATOR BOILERPLATE!" in notes:
        fails.append("footnote separator boilerplate was treated as authored content")

    # (8) a text box written the way Word writes it (mc:Choice + mc:Fallback) is ONE
    #     paragraph to the anchor engine, not two
    f = _newpath()
    _base(f, "Body one.")
    MCNS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"

    def add_textbox(ps):
        root = ps.get_xml(DOC)
        para = etree.SubElement(root.find(_w("body")), _w("p"))
        r = etree.SubElement(para, _w("r"))
        ac = etree.SubElement(r, "{" + MCNS + "}AlternateContent")
        ch = etree.SubElement(ac, "{" + MCNS + "}Choice")
        ch.set("Requires", "wps")
        dr = etree.SubElement(ch, _w("drawing"))
        tx = etree.SubElement(dr, "{" + WPS + "}txbx")
        tc = etree.SubElement(tx, _w("txbxContent"))
        cp = etree.SubElement(tc, _w("p"))
        cr = etree.SubElement(cp, _w("r"))
        ct = etree.SubElement(cr, _w("t"))
        ct.text = "CALLOUT"
        fb = etree.SubElement(ac, "{" + MCNS + "}Fallback")
        pic = etree.SubElement(fb, _w("pict"))
        tb = etree.SubElement(pic, "{urn:schemas-microsoft-com:vml}textbox")
        tc2 = etree.SubElement(tb, _w("txbxContent"))
        cp2 = etree.SubElement(tc2, _w("p"))
        cr2 = etree.SubElement(cp2, _w("r"))
        ct2 = etree.SubElement(cr2, _w("t"))
        ct2.text = "CALLOUT"
        ps.set_xml(DOC, root)
    patch_parts(f, add_textbox)
    try:
        R.insert_tracked(f, {"text": "CALLOUT"}, "!", author="A")
    except Exception as e:  # noqa: BLE001
        fails.append("text box: phrase seen twice (" + type(e).__name__ + ": " + str(e) + ")")


def main() -> int:
    fails = []

    # --- replace_tracked: one deletion + one insertion, consecutive ids ---------------
    f = _newpath()
    _base(f)
    R.replace_tracked(f, {"text": "cruel"}, "kind", author="Reviewer")
    recs = R.list_revisions(f)
    kinds = sorted(r["type"] for r in recs)
    if kinds != ["deletion", "insertion"]:
        fails.append(f"replace: expected deletion+insertion, got {kinds}")
    with zipfile.ZipFile(f) as z:
        root = etree.fromstring(z.read(DOC))
    ids = [int(el.get(_w("id"))) for tag in ("del", "ins") for el in root.iter(_w(tag))]
    if len(ids) != 2 or abs(ids[0] - ids[1]) != 1:
        fails.append(f"replace: revision ids not consecutive: {ids}")
    R.accept_all(f)
    if _text(f) != "Hello kind world.":
        fails.append(f"replace/accept: got {_text(f)!r}")
    f = _newpath()
    _base(f)
    R.replace_tracked(f, {"text": "cruel"}, "kind", author="Reviewer")
    R.reject_all(f)
    if _text(f) != "Hello cruel world.":
        fails.append(f"replace/reject: got {_text(f)!r}")

    # --- direct edits: text changes, ZERO revisions, settings.xml untouched -----------
    cases = (
        ("replace", lambda p: E.replace_direct(p, {"text": "cruel"}, "kind"), "Hello kind world."),
        ("insert-after", lambda p: E.insert_direct(p, {"text": "world"}, "!"), "Hello cruel world!."),
        ("insert-before", lambda p: E.insert_direct(p, {"text": "Hello"}, ">> ", before=True),
         ">> Hello cruel world."),
        ("delete", lambda p: E.delete_direct(p, {"text": "cruel "}), "Hello world."),
    )
    for name, fn, expected in cases:
        f = _newpath()
        _base(f)
        before = _parts(f)
        fn(f)
        after = _parts(f)
        if _text(f) != expected:
            fails.append(f"direct {name}: got {_text(f)!r}, expected {expected!r}")
        if R.list_revisions(f):
            fails.append(f"direct {name}: created revisions")
        changed = {n for n in set(before) | set(after) if before.get(n) != after.get(n)}
        if changed != {DOC}:
            fails.append(f"direct {name}: changed {sorted(changed)}, expected only document.xml")
        if (o := _opens(f)) is not True:
            fails.append(f"direct {name}: won't open: {o}")

    # --- direct edit in a header story touches only that part -------------------------
    f = _newpath()
    _base(f)
    _add_header(f, "Company Confidential")
    before = _parts(f)
    E.replace_direct(f, {"text": "Confidential"}, "Public")
    after = _parts(f)
    changed = {n for n in set(before) | set(after) if before.get(n) != after.get(n)}
    if changed != {HDR}:
        fails.append(f"direct header edit: changed {sorted(changed)}, expected only {HDR}")
    if _text(f, HDR) != "Company Public":
        fails.append(f"direct header edit: header text {_text(f, HDR)!r}")

    # --- apply_edits: sequential semantics + mixed actions ----------------------------
    f = _newpath()
    _base(f, "The Q3 figures need review.")
    cid = dc.add_comment(f, {"text": "review"}, "Existing thread.", author="Alex Morgan")
    spec = {
        "author": "Alex Morgan",
        "edits": [
            # direct edits (tracked: false) change the anchorable text immediately...
            {"action": "replace", "anchor": {"text": "Q3 figures"}, "text": "Q3 FINAL figures",
             "tracked": False},
            # ...so this anchor only exists AFTER edit 1 ran -> proves sequential application
            # (text inside a TRACKED insertion is deliberately NOT anchorable — it is
            # pending, not real, until accepted)
            {"action": "insert", "anchor": {"text": "FINAL"}, "text": " (approved)",
             "tracked": False},
            {"action": "delete", "anchor": {"text": "need "}},          # tracked by default
            {"action": "comment", "anchor": {"text": "figures"}, "text": "Who signs off?"},
            {"action": "reply", "comment_id": cid, "text": "Done in this pass."},
            {"action": "resolve", "comment_id": cid},
        ],
    }
    out = B.apply_edits(f, spec)
    if out["applied"] != 6:
        fails.append(f"batch: applied {out['applied']}, expected 6")
    new_ids = [r["id"] for r in out["results"] if "id" in r]
    if len(new_ids) != 2:
        fails.append(f"batch: expected 2 created ids (comment+reply), got {new_ids}")
    kinds = [r["type"] for r in R.list_revisions(f)]
    if kinds != ["deletion"]:
        fails.append(f"batch: expected exactly one tracked deletion pending, got {kinds}")
    R.accept_all(f)
    if "Q3 FINAL (approved) figures review." not in _text(f):
        fails.append(f"batch: text after accept: {_text(f)!r}")
    recs = {r["id"]: r for r in dc.list_comments(f)}
    if cid not in recs or not recs[cid]["resolved"]:
        fails.append("batch: original thread not resolved")
    if not any(r["parent_id"] == cid for r in recs.values()):
        fails.append("batch: reply not threaded under the original comment")
    if (o := _opens(f)) is not True:
        fails.append(f"batch: won't open: {o}")

    # --- all-or-nothing: a failing middle edit leaves the file byte-identical ---------
    f = _newpath()
    _base(f)
    before = _parts(f)
    bad = {"author": "A", "edits": [
        {"action": "insert", "anchor": {"text": "Hello"}, "text": " there"},
        {"action": "delete", "anchor": {"text": "no-such-phrase-xyz"}},
        {"action": "insert", "anchor": {"text": "world"}, "text": "!"},
    ]}
    try:
        B.apply_edits(f, bad)
        fails.append("all-or-nothing: expected AnchorNotFound")
    except _errors.AnchorNotFound as e:
        if "edit 2" not in str(e):
            fails.append(f"all-or-nothing: error does not name the failing edit: {e}")
    except Exception as e:  # noqa: BLE001
        fails.append(f"all-or-nothing: wrong error {type(e).__name__}: {e}")
    if _parts(f) != before:
        fails.append("all-or-nothing: file was modified despite the failure")

    # --- validate: EVERY spec problem reported at once, nothing touched ---------------
    f = _newpath()
    _base(f)
    before = _parts(f)
    broken = {"edits": [
        {"action": "frobnicate"},
        {"action": "replace", "anchor": {"text": "Hello"}, "text": "Hi"},   # no author anywhere
        {"action": "reply", "text": "hi"},                                  # no comment_id, no author
    ]}
    try:
        B.apply_edits(f, broken)
        fails.append("validate: expected CommentError")
    except _errors.CommentError as e:
        msg = str(e)
        for frag in ("edit 1", "unknown action", "edit 2", "author", "edit 3", "comment_id"):
            if frag not in msg:
                fails.append(f"validate: aggregated message missing {frag!r}")
    if _parts(f) != before:
        fails.append("validate: file was modified by an invalid spec")

    # --- review fixes: spans crossing a container REFUSE loudly (never silent skips) ---
    def _linked_doc(path):
        d = Document()
        d.add_paragraph()
        d.save(path)

        def mut(ps):
            root = ps.get_xml(DOC)
            p = root.find(f".//{_w('p')}")
            for text in ("Click ",):
                r = etree.SubElement(p, _w("r"))
                t = etree.SubElement(r, _w("t"))
                t.text = text
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            link = etree.SubElement(p, _w("hyperlink"))
            link.set(_w("anchor"), "top")
            lr = etree.SubElement(link, _w("r"))
            lt = etree.SubElement(lr, _w("t"))
            lt.text = "this link"
            r2 = etree.SubElement(p, _w("r"))
            t2 = etree.SubElement(r2, _w("t"))
            t2.text = " now"
            t2.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            ps.set_xml(DOC, root)
        patch_parts(path, mut)

    for name, call in (
        ("tracked delete", lambda p: R.delete_tracked(p, {"text": "Click this link now"},
                                                      author="A")),
        ("tracked replace", lambda p: R.replace_tracked(p, {"text": "Click this link now"},
                                                        "NEW", author="A")),
        ("direct delete", lambda p: E.delete_direct(p, {"text": "Click this link now"})),
        ("direct replace", lambda p: E.replace_direct(p, {"text": "Click this link now"}, "NEW")),
    ):
        f = _newpath()
        _linked_doc(f)
        before = _parts(f)
        try:
            call(f)
            fails.append(f"mid-span link / {name}: expected AnchorNotFound, call succeeded")
        except _errors.AnchorNotFound as e:
            if "separately" not in str(e):
                fails.append(f"mid-span link / {name}: message lacks guidance: {e}")
        except Exception as e:  # noqa: BLE001
            fails.append(f"mid-span link / {name}: wrong error {type(e).__name__}: {e}")
        if _parts(f) != before:
            fails.append(f"mid-span link / {name}: file modified despite refusal")

    # paragraph anchor on a mixed text+link paragraph: paragraph-specific guidance
    f = _newpath()
    _linked_doc(f)
    try:
        R.delete_tracked(f, {"paragraph": 1}, author="A")
        fails.append("mixed-para anchor: expected AnchorNotFound")
    except _errors.AnchorNotFound as e:
        if "by phrase" not in str(e):
            fails.append(f"mixed-para anchor: message lacks paragraph guidance: {e}")

    # batch: "part" on a comment action is rejected upfront (comments are body-anchored)
    f = _newpath()
    _base(f)
    try:
        B.apply_edits(f, {"author": "A", "edits": [
            {"action": "comment", "anchor": {"text": "Hello", "part": "header1"}, "text": "x"}]})
        fails.append("batch comment part: expected CommentError")
    except _errors.CommentError as e:
        if "body-anchored" not in str(e):
            fails.append(f"batch comment part: message wrong: {e}")

    # --- dry run: full execution in memory, file byte-identical -----------------------
    f = _newpath()
    _base(f)
    before = _parts(f)
    out = B.apply_edits(f, {"author": "A", "edits": [
        {"action": "replace", "anchor": {"text": "cruel"}, "text": "kind"}]}, dry_run=True)
    if out["applied"] != 1 or not out["dry_run"]:
        fails.append(f"dry-run: bad result {out}")
    if _parts(f) != before:
        fails.append("dry-run: file was modified")

    review_gate_cases(fails)

    if fails:
        print("FAIL:")
        for x in fails:
            print("  -", x)
        return 1
    print("PASS - docx edits (tracked replace / direct edits / batch apply_edits)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
