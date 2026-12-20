"""Read Word comments (author, date, anchor text, body, resolved)."""

from __future__ import annotations

from collections import defaultdict
from datetime import datetime, timezone
from pathlib import Path

from docx.document import Document as DocumentObject
from docx.oxml.ns import qn
from lxml import etree

_W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
_W15 = "http://schemas.microsoft.com/office/word/2012/wordml"


def extract_comments(document: DocumentObject, source: Path) -> dict:
    anchors = _anchor_texts(document)
    resolved = _resolved_comment_ids(document)
    comments: list[dict] = []
    for comment in document.comments:
        cid = comment.comment_id
        anchor = anchors.get(cid, "")
        item: dict = {
            "id": str(cid),
            "author": comment.author or "",
            "date": _iso_date(comment.timestamp),
            "anchor_text": anchor,
            "text": (comment.text or "").strip(),
            "resolved": cid in resolved,
        }
        if not anchor:
            item["note"] = (
                "Comment has no range in the document body; "
                "could not determine anchored text."
            )
        comments.append(item)
    return {"source": str(source), "comments": comments}


def _iso_date(value: datetime | None) -> str:
    if value is None:
        return ""
    if value.tzinfo is not None:
        value = value.astimezone(timezone.utc).replace(tzinfo=None)
    return value.replace(microsecond=0).isoformat()


def _anchor_texts(document: DocumentObject) -> dict[int, str]:
    active: set[int] = set()
    parts: dict[int, list[str]] = defaultdict(list)
    start_tag = qn("w:commentRangeStart")
    end_tag = qn("w:commentRangeEnd")
    text_tag = qn("w:t")
    for element in document.element.iter():
        tag = element.tag
        if tag == start_tag:
            try:
                active.add(int(element.get(qn("w:id"))))
            except (TypeError, ValueError):
                continue
        elif tag == end_tag:
            try:
                active.discard(int(element.get(qn("w:id"))))
            except (TypeError, ValueError):
                continue
        elif tag == text_tag and active and element.text:
            for cid in active:
                parts[cid].append(element.text)
    return {cid: "".join(chunks) for cid, chunks in parts.items()}


def _resolved_comment_ids(document: DocumentObject) -> set[int]:
    para_attr = f"{{{_W14}}}paraId"
    para_to_comment: dict[str, int] = {}
    for comment in document.comments:
        paragraphs = comment.paragraphs
        if not paragraphs:
            continue
        para_id = paragraphs[-1]._p.get(para_attr)
        if para_id:
            para_to_comment[para_id] = comment.comment_id

    done: set[str] = set()
    for rel in document.part.rels.values():
        if "commentsExtended" not in getattr(rel, "reltype", ""):
            continue
        try:
            blob = rel.target_part.blob
            tree = etree.fromstring(blob)
        except Exception:
            continue
        for node in tree.iter(f"{{{_W15}}}commentEx"):
            flag = node.get(f"{{{_W15}}}done")
            if flag in {"1", "true", "True"}:
                para_id = node.get(f"{{{_W15}}}paraId")
                if para_id:
                    done.add(para_id)
    return {para_to_comment[pid] for pid in done if pid in para_to_comment}
