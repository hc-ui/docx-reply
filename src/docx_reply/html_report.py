"""Self-contained review worksheet and text-only import of its saved answers."""

from __future__ import annotations

import hashlib
import json
import re
from html import escape
from html.parser import HTMLParser
from importlib.resources import files
from string import Template

from .models import Comment, Review, Revision
from .render import _KIND_ZH, _loc, _status


def _key(comment: Comment) -> str:
    """Bind each answer to the full thread, including its source location."""
    payload = json.dumps(comment.to_dict(), sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(payload.encode()).hexdigest()


def _replies(comment: Comment) -> str:
    if not comment.replies:
        return ""
    return '<ul class="replies">' + "".join(
        f"<li><b>{escape(r.author or '匿名')}</b> {escape(r.date_short)}"
        f"<p>{escape(r.text)}</p>{_replies(r)}</li>" for r in comment.replies
    ) + "</ul>"


def _card(i: int, c: Comment) -> str:
    quote = escape(c.quoted or c.para_text)
    context = f"<blockquote>{quote}</blockquote>" if quote else ""
    return f"""<article class="thread">
    <div class="opinion">
      <div class="line"><span class="number">{i:02d}</span>
        <b>{escape(c.author or '匿名')}</b><time>{escape(c.date_short)}</time>
        <span class="word">Word {_status(c.resolved)}</span>
      </div>
      <h2>{escape(c.text) or '（空白批注）'}</h2>
      <div class="place">{escape(_loc(c) or '未定位到原文')}</div>
      {context}{_replies(c)}
    </div>
    <div class="answer">
      <div class="line"><label for="a{i}">修改说明</label><span class="state">待填写</span></div>
      <textarea id="a{i}" data-thread="{_key(c)}" rows="4" aria-label="第 {i} 条修改说明"
        placeholder="说明改了什么、改在何处，或写明未采纳的理由。"></textarea>
      <div class="printed"></div>
    </div>
    </article>"""


def _changes(revisions: list[Revision]) -> str:
    if not revisions:
        return ""
    items = "".join(
        f'<li><b>{escape(_KIND_ZH.get(r.kind, r.kind))}</b>'
        f'<span>{escape(r.author)} · {escape(r.date_short)} · {escape(_loc(r))}</span>'
        f'<p>{escape(r.text)}</p></li>' for r in revisions
    )
    return f'<section class="changes"><h2>修订记录 · {len(revisions)}</h2><ol>{items}</ol></section>'


def render_html(review: Review, include_revisions: bool = True) -> str:
    """Render a portable HTML file. No document data is interpolated into code."""
    template = Template(files("docx_reply").joinpath("worksheet.html").read_text(encoding="utf-8"))
    revisions = review.revisions if include_revisions else []
    return template.substitute(
        source=escape(review.source), count=len(review.comments), replies=review.reply_count,
        revisions=len(revisions), changes=_changes(revisions),
        cards="".join(_card(i, c) for i, c in enumerate(review.comments, 1)),
    )


class _Worksheet(HTMLParser):
    """Read textarea values only. Never execute scripts or fetch external resources."""

    def __init__(self):
        super().__init__()
        self.forms = 0
        self.closed = False
        self.keys: list[str] = []
        self.answers: list[str] = []
        self.parts: list[str] | None = None

    def handle_starttag(self, tag, attrs):
        if self.parts is not None:
            raise ValueError("修改说明中含未转义的标签")
        attr = dict(attrs)
        if tag == "main" and attr.get("data-worksheet") == "docx-reply-v1":
            self.forms += 1
        if tag == "textarea":
            if self.forms != 1 or self.closed:
                raise ValueError("修改说明不在填写页内")
            self.keys.append(attr.get("data-thread"))
            self.parts = []

    def handle_data(self, data):
        if self.parts is not None:
            self.parts.append(data)

    def handle_endtag(self, tag):
        if tag == "main" and self.forms == 1:
            self.closed = True
        if self.parts is None:
            return
        if tag != "textarea":
            raise ValueError("填写页结构不完整")
        # HTML strips a single initial LF on opening a textarea. The download
        # prepends one to preserve intentional blank lines when reopening.
        text = "".join(self.parts).removeprefix("\n")
        if re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", text):
            raise ValueError("修改说明包含无效控制字符")
        self.answers.append(text)
        self.parts = None


def read_responses(review: Review, html: str) -> list[str]:
    """Return answers only when the source threads, order and selection match."""
    parser = _Worksheet()
    parser.feed(html.replace("\r\n", "\n").replace("\r", "\n"))
    parser.close()
    if parser.forms != 1 or not parser.closed or parser.parts is not None:
        raise ValueError("请使用 docx-reply 的「保存填写页」下载完整 HTML 文件")
    if parser.keys != [_key(c) for c in review.comments]:
        raise ValueError("批注内容、顺序或数量不匹配，请使用原稿和相同的筛选参数")
    return parser.answers
