"""XPath helper for Word XML.

python-docx oxml nodes inject nsmap and reject namespaces=; raw lxml
children returned from xpath() need it.
"""

from __future__ import annotations

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WNSMAP = {"w": W_NS}


def wxpath(element, expr: str):
    try:
        return element.xpath(expr, namespaces=WNSMAP)
    except TypeError:
        return element.xpath(expr)
