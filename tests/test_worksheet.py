"""The offline worksheet and the Word/Markdown/CSV round trip."""

import csv
import io
import json
import zipfile
from html import escape
from pathlib import Path
from xml.etree import ElementTree as ET

import pytest
from conftest import anchored, comment_xml, p, write_docx

from docx_reply import (
    Comment,
    Review,
    Revision,
    extract_review,
    read_responses,
    render_comments_csv,
    render_docx,
    render_html,
    render_markdown,
)
from docx_reply.cli import main

SAMPLE = Path(__file__).parents[1] / "examples" / "sample.docx"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def thread():
    grandchild = Comment("2", "丙", "", "", "三级回复")
    child = Comment("1", "乙", "", "", "二级回复", replies=[grandchild])
    first = Comment("0", "甲", "", "", "请补充", quoted="原文", replies=[child])
    return Review("论文.docx", comments=[first], revisions=[Revision("insert", "甲", "", "新增")])


def filled(html, *values):
    parts = html.split("</textarea>")
    assert len(values) == len(parts) - 1
    return "".join(f"{parts[i]}\n{escape(v)}</textarea>" for i, v in enumerate(values)) + parts[-1]


def document(data):
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        return ET.fromstring(zf.read("word/document.xml"))


def test_render_html_escapes_document_values_and_includes_all_replies():
    review = thread()
    review.source = review.comments[0].text = '</textarea><script>alert("x")</script>$source & 🐳'
    html = render_html(review)
    assert html.count("<script>") == 1
    assert review.source not in html and escape(review.source) in html
    assert "三级回复" in html and "新增" in html
    assert "新增" not in render_html(review, include_revisions=False)
    assert "http://" not in html and "https://" not in html
    assert read_responses(review, html) == [""]


def test_html_read_preserves_newlines_entities_and_literal_markup():
    review = thread()
    answer = '\n第一行\n<&> " 5% | </textarea> &gt; &#65;\n\n'
    html = filled(render_html(review), answer)
    assert read_responses(review, html.replace("\n", "\r\n")) == [answer]
    assert read_responses(Review("empty"), render_html(Review("empty"))) == []


@pytest.mark.parametrize("change", ["missing", "order", "edit", "reply", "location", "duplicate", "truncated"])
def test_wrong_source_or_malformed_worksheet_is_rejected(change):
    r = extract_review(SAMPLE)
    sheet = filled(render_html(r), "答复 A", "答复 B", "答复 C")
    if change == "missing":
        r.comments.pop()
    elif change == "order":
        r.comments.reverse()
    elif change == "edit":
        r.comments[0].text += "补充"
    elif change == "reply":
        r.comments[0].replies[0].text = "已编辑"
    elif change == "location":
        r.comments[0].para_index = 400
    elif change == "duplicate":
        sheet += sheet
    else:
        sheet = sheet.split("</main>")[0]
    with pytest.raises(ValueError):
        read_responses(r, sheet)


@pytest.mark.parametrize("text", ["无效\x01字符", "\x0b", "\uffff"])
def test_invalid_answer_does_not_produce_invalid_word_xml(text):
    review = thread()
    html = render_html(review).replace("</textarea>", text + "</textarea>")
    with pytest.raises(ValueError):
        read_responses(review, html)


@pytest.mark.parametrize("text", ["<i>意外标签</i>", "</span>", "</textarea><script>1</script>"])
def test_textarea_markup_remains_literal_in_word(text):
    review = thread()
    answers = read_responses(review, filled(render_html(review), text))
    doc = document(render_docx(review, responses=answers))
    answer_cell = doc.find(f".//{W}tbl").findall(W + "tr")[1].findall(W + "tc")[-1]
    assert "".join(answer_cell.itertext()) == text
    assert not any(el.tag in ("i", "script", "span") for el in doc.iter())


def test_layout_and_complete_thread_in_all_table_formats():
    review = thread()
    answer = "A | B\n<&>改动\n下一段"
    doc = document(render_docx(review, responses=[answer]))
    assert doc.find(f".//{W}pgSz").get(W + "orient") == "landscape"
    tables = doc.findall(f".//{W}tbl")
    assert len(tables) == 2
    for table in tables:
        assert table.find(f".//{W}tblHeader") is not None
        widths = [int(col.get(W + "w")) for col in table.findall(f".//{W}gridCol")]
        assert sum(widths) == 15000
    row = tables[0].findall(W + "tr")[1].findall(W + "tc")
    assert len(row) == 9
    assert "三级回复" in "".join(row[6].itertext())
    assert [n.text for n in row[-1].iter(W + "t")] == answer.split("\n")
    md = render_markdown(review, responses=[answer])
    assert "三级回复" in md and r"A \| B<br>" in md
    csv_text = render_comments_csv(review, responses=[answer])
    assert "三级回复" in csv_text and list(csv.reader(io.StringIO(csv_text)))[1][-1] == answer
    with pytest.raises(ValueError):
        render_docx(review, responses=[])


def test_cli_word_export_preserves_answer_order_and_protects_both_inputs(tmp_path):
    sheet = tmp_path / "返修.html"
    assert main([str(SAMPLE), "-f", "html", "-o", str(sheet)]) == 0
    answers = ["已修改", "", "第 3 页补充了说明"]
    html = filled(sheet.read_text(encoding="utf-8"), *answers)
    sheet.write_text(html, encoding="utf-8")
    args = [str(SAMPLE), "--responses", str(sheet), "-f", "docx", "-o"]
    out = tmp_path / "out.docx"
    assert main([*args, str(out)]) == 0
    rows = document(out.read_bytes()).find(f".//{W}tbl").findall(W + "tr")[1:]
    assert ["".join(row.findall(W + "tc")[-1].itertext()) for row in rows] == answers
    assert main([*args, str(sheet)]) == 2
    assert sheet.read_text(encoding="utf-8") == html
    for fmt in ("json", "html"):
        assert main([str(SAMPLE), "--responses", str(sheet), "-f", fmt]) == 2
    before = out.read_bytes()
    assert main(["--skip-resolved", *args, str(out)]) == 2
    assert out.read_bytes() == before


def test_cli_filtered_export_reimports_only_matching_comments(tmp_path):
    sheet = tmp_path / "sheet.html"
    base = [str(SAMPLE), "--skip-resolved", "--no-revisions"]
    assert main([*base, "-f", "html", "-o", str(sheet)]) == 0
    html = filled(sheet.read_text(encoding="utf-8"), "一", "二")
    assert "修订记录" not in html
    sheet.write_text(html, encoding="utf-8")
    for fmt in ("md", "csv"):
        out = tmp_path / f"out.{fmt}"
        assert main([*base, "--responses", str(sheet), "-f", fmt, "-o", str(out)]) == 0
        text = out.read_text(encoding="utf-8-sig")
        assert "一" in text and "二" in text


def test_filter_does_not_keep_a_thread_matching_only_a_removed_reply(tmp_path, capsys):
    body = p(anchored("片段", "0"))
    comments = comment_xml("0", "甲", "原批注", para_id="P0") + comment_xml(
        "1", "乙", "已处理", para_id="P1"
    )
    ex = (
        '<w15:commentEx w15:paraId="P0" w15:done="0"/>'
        '<w15:commentEx w15:paraId="P1" w15:paraIdParent="P0" w15:done="1"/>'
    )
    path = write_docx(tmp_path / "thread.docx", body, comments, ex)
    assert main([str(path), "--author", "乙", "--skip-resolved", "-f", "json"]) == 0
    assert json.loads(capsys.readouterr().out)["comments"] == []
