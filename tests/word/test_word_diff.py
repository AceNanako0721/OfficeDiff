import json
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

from officediff.core.options import DiffOptions
from officediff.word.diff import diff_documents
from officediff.word.ooxml import read_document

from .docx_builder import build_docx, image_run, p, r, tbl

ROOT = Path(__file__).resolve().parents[2]


def run(tmp_path, left, right, opts=None, lkw=None, rkw=None, **kw):
    a = build_docx(tmp_path / "a.docx", left, **{**kw, **(lkw or {})})
    b = build_docx(tmp_path / "b.docx", right, **{**kw, **(rkw or {})})
    res = diff_documents(str(a), str(b), opts or DiffOptions())
    json.dumps(res)  # must be serialisable
    return res


def body(res, part="body"):
    for pt in res["parts"]:
        if pt["part"] == part:
            return pt["items"]
    raise KeyError(part)


def text(side):
    return "".join(s["t"] for s in side["segs"])


def segs(side, d=None):
    return [(s["t"], s["d"]) for s in side["segs"] if d is None or s["d"] == d]


def rstyle(res, side, idx=0):
    return res["rstyles"][side["segs"][idx]["s"]]


# ---------------------------------------------------------------------------


def test_identical(tmp_path):
    doc = p("Hello world") + p("Second") + tbl([["a", "b"], ["c", "d"]])
    res = run(tmp_path, doc, doc)
    assert res["kind"] == "word"
    assert [pt["part"] for pt in res["parts"]] == ["body"]
    items = body(res)
    assert [i["status"] for i in items] == ["same", "same", "same"]
    assert res["summary"] == {"blocks": 3, "modified": 0, "added": 0, "removed": 0, "format": 0}
    assert text(items[0]["l"]) == "Hello world"
    assert segs(items[0]["l"]) == [("Hello world", "eq")]


def test_text_edit_inside_paragraph(tmp_path):
    res = run(tmp_path, p("The quick brown fox jumps"), p("The quick red fox jumps"))
    it = body(res)[0]
    assert it["status"] == "modified" and not it["fmt_only"]
    assert text(it["l"]) == "The quick brown fox jumps"
    assert text(it["r"]) == "The quick red fox jumps"
    assert segs(it["l"], "del") == [("brown", "del")]
    assert segs(it["r"], "ins") == [("red", "ins")]
    assert {s["d"] for s in it["l"]["segs"]} <= {"eq", "del", "fmt"}
    assert {s["d"] for s in it["r"]["segs"]} <= {"eq", "ins", "fmt"}
    assert res["summary"]["modified"] == 1


def test_inserted_and_deleted_paragraph(tmp_path):
    left = p("Alpha one") + p("Bravo two") + p("Charlie three") + p("Delta four")
    right = p("Alpha one") + p("New paragraph here entirely") + p("Bravo two") + p("Delta four")
    res = run(tmp_path, left, right)
    st = [(i["status"], i["l"] and text(i["l"]), i["r"] and text(i["r"])) for i in body(res)]
    assert st == [
        ("same", "Alpha one", "Alpha one"),
        ("added", None, "New paragraph here entirely"),
        ("same", "Bravo two", "Bravo two"),
        ("removed", "Charlie three", None),
        ("same", "Delta four", "Delta four"),
    ]
    added = body(res)[1]
    assert added["l"] is None and segs(added["r"]) == [("New paragraph here entirely", "ins")]
    assert res["summary"]["added"] == 1 and res["summary"]["removed"] == 1


def test_format_only_changes(tmp_path):
    left = p("plain ") .replace("</w:p>", r("bold me") + r(" tail") + "</w:p>")
    right = p("plain ").replace(
        "</w:p>", r("bold me", '<w:b/><w:color w:val="ff0000"/><w:sz w:val="28"/>') + r(" tail") + "</w:p>")
    res = run(tmp_path, left, right)
    it = body(res)[0]
    assert it["status"] == "modified" and it["fmt_only"]
    fl = [s for s in it["l"]["segs"] if s["d"] == "fmt"]
    fr = [s for s in it["r"]["segs"] if s["d"] == "fmt"]
    assert [s["t"] for s in fl] == ["bold me"] and [s["t"] for s in fr] == ["bold me"]
    c = {ch["prop"]: (ch["l"], ch["r"]) for ch in fr[0]["c"]}
    assert c == {"font.bold": (False, True), "font.color": (None, "#FF0000"),
                 "font.size": (11, 14)}
    rs = res["rstyles"][fr[0]["s"]]
    assert rs["font.bold"] is True and rs["font.color"] == "#FF0000" and rs["font.size"] == 14
    assert res["summary"]["format"] == 1 and res["summary"]["modified"] == 0

    # compare_formatting=False -> same
    res2 = run(tmp_path, left, right, opts=DiffOptions(compare_formatting=False))
    assert body(res2)[0]["status"] == "same"
    # ignore the changed props -> same
    res3 = run(tmp_path, left, right,
               opts=DiffOptions(ignored_props=["font.bold", "font.color", "font.size"]))
    assert body(res3)[0]["status"] == "same"
    res4 = run(tmp_path, left, right, opts=DiffOptions(ignored_props=["font.bold"]))
    c4 = [ch["prop"] for s in body(res4)[0]["r"]["segs"] for ch in s.get("c", [])]
    assert "font.bold" not in c4 and "font.color" in c4


def test_effective_style_inheritance(tmp_path):
    styles = """
    <w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Base"/><w:basedOn w:val="Normal"/>
      <w:rPr><w:i/><w:color w:val="00FF00"/></w:rPr><w:pPr><w:jc w:val="center"/></w:pPr></w:style>
    <w:style w:type="paragraph" w:styleId="Child"><w:name w:val="Child"/><w:basedOn w:val="Base"/>
      <w:rPr><w:sz w:val="40"/></w:rPr></w:style>"""
    doc = p("Title", ppr='<w:pStyle w:val="Heading1"/>') + p("child text", ppr='<w:pStyle w:val="Child"/>') \
        + p("x").replace("</w:p>", r("strong", '<w:rStyle w:val="Strong"/>') + "</w:p>")
    a = build_docx(tmp_path / "s.docx", doc, styles=styles)
    d = read_document(str(a))
    h, c, n = d.body
    hr = dict(h.pieces[0].rs)
    assert hr["font.ascii"] == "Calibri Light" and hr["font.size"] == 16 and hr["font.bold"]
    assert hr["font.eastAsia"] == "游明朝"  # minorEastAsia via lang ja-JP
    hp = dict(h.ps)
    assert hp["para.style"] == "Heading 1" and hp["para.keepNext"] and hp["para.outline"] == 0
    assert hp["para.spacing.before"] == 12 and "para.spacing.after" not in hp
    cr, cp = dict(c.pieces[0].rs), dict(c.ps)
    assert cr["font.italic"] and cr["font.color"] == "#00FF00" and cr["font.size"] == 20
    assert cp["para.align"] == "center" and cp["para.style"] == "Child"
    assert cp["para.spacing.line"] == pytest.approx(1.079) and cp["para.spacing.lineRule"] == "auto"
    assert dict(n.pieces[1].rs).get("font.bold") is True

    # changing the Heading 1 size in styles.xml shows up as a format change
    styles2 = styles + ""
    left = p("Title", ppr='<w:pStyle w:val="Heading1"/>')
    a = build_docx(tmp_path / "l.docx", left, styles=styles)
    b = build_docx(tmp_path / "r.docx", left.replace("Heading1", "Child"), styles=styles2)
    res = diff_documents(str(a), str(b), DiffOptions())
    it = body(res)[0]
    assert it["fmt_only"]
    props = {c["prop"] for c in it["changes"]}
    assert "para.style" in props and "para.align" in props
    seg_props = {c["prop"] for c in it["r"]["segs"][0]["c"]}
    assert {"font.size", "font.bold", "font.italic"} <= seg_props


def test_toggle_xor_in_character_style(tmp_path):
    # paragraph style bold + character style bold -> not bold (toggle)
    styles = """<w:style w:type="paragraph" w:styleId="B"><w:name w:val="B"/><w:rPr><w:b/></w:rPr></w:style>"""
    doc = p("x", ppr='<w:pStyle w:val="B"/>').replace("</w:p>", r("y", '<w:rStyle w:val="Strong"/>') + r("z", '<w:rStyle w:val="Strong"/><w:b/>') + "</w:p>")
    d = read_document(str(build_docx(tmp_path / "t.docx", doc, styles=styles)))
    pcs = d.body[0].pieces
    assert dict(pcs[0].rs).get("font.bold") is True
    assert "font.bold" not in dict(pcs[1].rs)
    assert dict(pcs[2].rs).get("font.bold") is True


def test_paragraph_alignment_change(tmp_path):
    res = run(tmp_path, p("Same text"), p("Same text", ppr='<w:jc w:val="center"/>'))
    it = body(res)[0]
    assert it["status"] == "modified" and it["fmt_only"]
    assert it["changes"] == [{"prop": "para.align", "l": None, "r": "center"}] or \
        it["changes"] == [{"prop": "para.align", "l": "left", "r": "center"}]
    assert res["pstyles"][it["r"]["ps"]]["para.align"] == "center"
    res2 = run(tmp_path, p("Same text"), p("Same text", ppr='<w:jc w:val="center"/>'),
               opts=DiffOptions(ignored_props=["para.align"]))
    assert body(res2)[0]["status"] == "same"


NUMBERING = """
<w:abstractNum w:abstractNumId="0">
  <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
  <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="(%2)"/></w:lvl>
  <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%1.%2.%3"/></w:lvl>
</w:abstractNum>
<w:abstractNum w:abstractNumId="1">
  <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val=""/></w:lvl>
</w:abstractNum>
<w:abstractNum w:abstractNumId="2">
  <w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1)"/></w:lvl>
</w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
<w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>
<w:num w:numId="4"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>
"""


def num(lvl, nid):
    return f'<w:numPr><w:ilvl w:val="{lvl}"/><w:numId w:val="{nid}"/></w:numPr>'


def test_numbering_labels(tmp_path):
    doc = "".join([
        p("one", ppr=num(0, 1)), p("sub a", ppr=num(1, 1)), p("sub b", ppr=num(1, 1)),
        p("deep", ppr=num(2, 1)), p("two", ppr=num(0, 1)), p("sub again", ppr=num(1, 1)),
        p("bullet", ppr=num(0, 2)), p("roman", ppr=num(0, 3)), p("roman2", ppr=num(0, 3)),
        p("restart", ppr=num(0, 4)), p("plain"),
    ])
    d = read_document(str(build_docx(tmp_path / "n.docx", doc, numbering=NUMBERING)))
    assert [b.label for b in d.body] == [
        "1.", "(a)", "(b)", "1.b.i", "2.", "(a)", "•", "III)", "IV)", "1.", None]


def test_numbering_change_detected(tmp_path):
    res = run(tmp_path, p("item", ppr=num(0, 1)), p("item", ppr=num(0, 2)), numbering=NUMBERING)
    it = body(res)[0]
    assert it["l"]["label"] == "1." and it["r"]["label"] == "•"
    assert it["status"] == "modified" and it["fmt_only"]
    assert any(c["prop"] == "para.numbering" for c in it["changes"])


def test_table_cell_edit_and_inserted_row(tmp_path):
    left = tbl([["Name", "Qty"], ["Apple", "3"], ["Pear", "5"]], '<w:tblStyle w:val="TableGrid"/>')
    right = tbl([["Name", "Qty"], ["Apple", "4"], ["Kiwi fruit", "9"], ["Pear", "5"]],
                '<w:tblStyle w:val="TableGrid"/><w:jc w:val="center"/>')
    res = run(tmp_path, p("before") + left + p("after"), p("before") + right + p("after"))
    items = body(res)
    assert [i["kind"] for i in items] == ["p", "tbl", "p"]
    t = items[1]
    assert t["status"] == "modified" and not t["fmt_only"]
    assert [rw["status"] for rw in t["rows"]] == ["same", "modified", "added", "same"]
    cell = t["rows"][1]["cells"][1]
    assert cell["l"]["width"] == 2000 and cell["l"]["span"] == 1
    ci = cell["items"][0]
    assert ci["status"] == "modified"
    assert segs(ci["l"], "del") == [("3", "del")] and segs(ci["r"], "ins") == [("4", "ins")]
    added = t["rows"][2]
    assert all(c["l"] is None for c in added["cells"])
    assert added["cells"][0]["items"][0]["status"] == "added"
    assert {"prop": "table.align", "l": None, "r": "center"} in t["changes"]
    assert res["summary"]["modified"] == 1


def test_added_table(tmp_path):
    res = run(tmp_path, p("x"), p("x") + tbl([["a", "b"]]))
    t = body(res)[1]
    assert t["kind"] == "tbl" and t["status"] == "added"
    assert t["rows"][0]["status"] == "added"
    assert t["rows"][0]["cells"][0]["items"][0]["status"] == "added"


def test_header_footer_change(tmp_path):
    res = run(tmp_path, p("body"), p("body"),
              lkw={"header": p("Draft header"), "footer": p("Page footer")},
              rkw={"header": p("Final header"), "footer": p("Page footer")})
    parts = {pt["part"]: pt for pt in res["parts"]}
    assert set(parts) == {"body", "header", "footer"}
    assert parts["header"]["label"] == "页眉"
    h = parts["header"]["items"][0]
    assert h["status"] == "modified"
    assert segs(h["l"], "del") == [("Draft", "del")] and segs(h["r"], "ins") == [("Final", "ins")]
    assert parts["footer"]["items"][0]["status"] == "same"
    # no header/footer at all -> omitted
    res2 = run(tmp_path, p("body"), p("body"))
    assert [pt["part"] for pt in res2["parts"]] == ["body"]


def test_hyperlink_tracked_changes_fields(tmp_path):
    left = ('<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r>'
            '<w:hyperlink r:id="rIdX"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>site</w:t></w:r></w:hyperlink>'
            '<w:ins w:id="1" w:author="a"><w:r><w:t xml:space="preserve"> now</w:t></w:r></w:ins>'
            '<w:del w:id="2" w:author="a"><w:r><w:delText> gone</w:delText></w:r></w:del>'
            '<w:proofErr w:type="spellStart"/><w:bookmarkStart w:id="0" w:name="b"/>'
            '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            '<w:fldSimple w:instr=" DATE "><w:r><w:t>!</w:t></w:r></w:fldSimple>'
            '<w:r><w:tab/><w:t>a</w:t><w:br/><w:t>b</w:t><w:noBreakHyphen/><w:sym w:font="Symbol" w:char="0041"/></w:r>'
            '<w:sdt><w:sdtContent><w:r><w:t>C</w:t></w:r></w:sdtContent></w:sdt>'
            '<w:smartTag><w:r><w:t>D</w:t></w:r></w:smartTag></w:p>')
    d = read_document(str(build_docx(tmp_path / "h.docx", left)))
    para = d.body[0]
    assert para.text == "See site now7!\ta\nb‑ACD"
    link = [pc for pc in para.pieces if pc.t == "site"][0]
    assert dict(link.rs)["font.underline"] == "single" and dict(link.rs)["font.color"] == "#0563C1"
    res = run(tmp_path, left, left)
    it = body(res)[0]
    assert it["status"] == "same"
    objs = [s.get("obj") for s in it["l"]["segs"] if "obj" in s]
    assert objs == ["tab", "break"]


def test_tracked_insert_of_whole_text(tmp_path):
    left = p("Original sentence")
    right = ('<w:p><w:r><w:t xml:space="preserve">Original </w:t></w:r>'
             '<w:del w:id="1" w:author="x"><w:r><w:delText>sentence</w:delText></w:r></w:del>'
             '<w:ins w:id="2" w:author="x"><w:r><w:t>phrase</w:t></w:r></w:ins></w:p>')
    it = body(run(tmp_path, left, right))[0]
    assert text(it["r"]) == "Original phrase"
    assert segs(it["r"], "ins") == [("phrase", "ins")]


def test_ignore_case_and_whitespace(tmp_path):
    left, right = p("Hello   World"), p("hello world ")
    assert body(run(tmp_path, left, right))[0]["status"] == "modified"
    it = body(run(tmp_path, left, right,
                  opts=DiffOptions(ignore_case=True, ignore_whitespace=True)))[0]
    assert it["status"] == "same"
    assert text(it["l"]) == "Hello   World" and text(it["r"]) == "hello world "
    it2 = body(run(tmp_path, left, right, opts=DiffOptions(ignore_case=True)))[0]
    assert it2["status"] == "modified"


def test_cjk_char_level(tmp_path):
    res = run(tmp_path, p("今日は良い天気です。"), p("今日は悪い天気でした。"))
    it = body(res)[0]
    assert it["status"] == "modified"
    assert segs(it["l"], "del") == [("良", "del"), ("す", "del")]
    assert segs(it["r"], "ins") == [("悪", "ins"), ("した", "ins")]
    assert text(it["r"]) == "今日は悪い天気でした。"


def test_images_compared_by_hash(tmp_path):
    doc = p("pic").replace("</w:p>", image_run("rId_img") + "</w:p>")
    same = run(tmp_path, doc, doc, lkw={"media": {"img.png": b"AAA"}}, rkw={"media": {"img.png": b"AAA"}})
    it = body(same)[0]
    assert it["status"] == "same"
    img = [s for s in it["l"]["segs"] if s.get("obj") == "image"][0]
    assert img["t"] == "[图片]"
    diff = run(tmp_path, doc, doc, lkw={"media": {"img.png": b"AAA"}}, rkw={"media": {"img.png": b"BBB"}})
    it = body(diff)[0]
    assert it["status"] == "modified"
    assert [s["d"] for s in it["l"]["segs"] if s.get("obj")] == ["del"]
    assert [s["d"] for s in it["r"]["segs"] if s.get("obj")] == ["ins"]


def test_highlight_and_misc_run_props(tmp_path):
    doc = p("x", '<w:highlight w:val="yellow"/><w:u w:val="double"/><w:vertAlign w:val="superscript"/>'
                 '<w:spacing w:val="40"/><w:shd w:val="clear" w:fill="D9D9D9"/><w:caps/><w:rFonts w:ascii="Arial" w:eastAsia="MS Gothic"/>')
    rs = dict(read_document(str(build_docx(tmp_path / "m.docx", doc))).body[0].pieces[0].rs)
    assert rs == {"font.highlight": "#FFFF00", "font.underline": "double",
                  "font.vertAlign": "superscript", "font.spacing": 2, "font.shading": "#D9D9D9",
                  "font.caps": True, "font.ascii": "Arial", "font.eastAsia": "MS Gothic",
                  "font.size": 11}


def test_style_tables_dedup(tmp_path):
    doc = p("a") + p("b") + p("c", '<w:b/>')
    res = run(tmp_path, doc, doc)
    assert len(res["rstyles"]) == 2 and len(res["pstyles"]) == 1
    assert len({json.dumps(s, sort_keys=True) for s in res["rstyles"]}) == len(res["rstyles"])


def test_coalesce_segments(tmp_path):
    left = "<w:p>" + r("ab") + r("cd") + r("ef", "<w:i/>") + "</w:p>"
    res = run(tmp_path, left, left)
    assert segs(body(res)[0]["l"]) == [("abcd", "eq"), ("ef", "eq")]


def test_cli_json(tmp_path):
    a = build_docx(tmp_path / "a.docx", p("Hello"))
    b = build_docx(tmp_path / "b.docx", p("Hello there"))
    exe = ROOT / ".venv" / "bin" / "officediff"
    cmd = [str(exe)] if exe.exists() else [sys.executable, "-m", "officediff"]
    out = subprocess.run(cmd + [str(a), str(b), "--json", "-"], capture_output=True, text=True,
                         timeout=60, cwd=ROOT)
    assert out.returncode == 0, out.stderr
    data = json.loads(out.stdout)
    assert data["kind"] == "word" and data["summary"]["modified"] == 1


@pytest.mark.skipif(not shutil.which("soffice"), reason="LibreOffice not installed")
def test_libreoffice_roundtrip(tmp_path):
    src = build_docx(tmp_path / "src.docx",
                     p("Heading text", ppr='<w:pStyle w:val="Heading1"/>') + p("Body paragraph", "<w:b/>")
                     + tbl([["a", "b"]]), numbering=NUMBERING)
    outdir = tmp_path / "out"
    try:
        subprocess.run(["soffice", "--headless", f"-env:UserInstallation=file://{tmp_path}/lo",
                        "--convert-to", "docx:MS Word 2007 XML", "--outdir", str(outdir), str(src)],
                       capture_output=True, timeout=120, check=True)
    except (subprocess.SubprocessError, OSError):
        pytest.skip("soffice conversion failed")
    conv = outdir / "src.docx"
    if not conv.exists():
        pytest.skip("soffice produced no output")
    res = diff_documents(str(src), str(conv), DiffOptions(compare_formatting=False))
    items = body(res)
    texts = [text(i["r"]) for i in items if i["kind"] == "p" and i["r"]]
    assert "Heading text" in texts and "Body paragraph" in texts
    assert all(i["status"] == "same" for i in items if i["kind"] == "p" and i["l"] and text(i["l"]))
    d = read_document(str(conv))
    para = [b for b in d.body if getattr(b, "text", "") == "Body paragraph"][0]
    assert dict(para.pieces[0].rs).get("font.bold") is True


def test_empty_paragraphs_do_not_anchor_alignment(tmp_path):
    t1 = tbl([["Title of the document", "No: abc-00-a", "18/18"]])
    t2 = tbl([["Title of the document", "No: abc-00-b", "18/18"]])
    left = p() + p() + t1 + p()
    right = p("new first line") + p() + t2 + p() + p("new last line")
    items = body(run(tmp_path, left, right))
    kinds = [(i["kind"], i["status"]) for i in items]
    assert ("tbl", "modified") in kinds
    assert not any(k == "tbl" and s in ("added", "removed") for k, s in kinds)
    assert sum(1 for i in items if i["status"] == "added") == 2
