"""docx-reply: turn Word review comments & tracked changes into a revision response table."""

from . import fastpath as _fastpath  # noqa: F401
from .html_report import read_responses, render_html
from .models import Comment, Review, Revision
from .parse import DocxReviewError, extract_review
from .render import (
    render_comments_csv,
    render_docx,
    render_json,
    render_markdown,
    render_revisions_csv,
)

__version__ = "0.3.5"

__all__ = [
    "Comment",
    "DocxReviewError",
    "Review",
    "Revision",
    "__version__",
    "extract_review",
    "read_responses",
    "render_comments_csv",
    "render_docx",
    "render_html",
    "render_json",
    "render_markdown",
    "render_revisions_csv",
]
