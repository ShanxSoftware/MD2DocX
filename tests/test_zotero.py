"""Live Zotero fields. The HTTP tests use a loopback fake, not the public network."""

from __future__ import annotations

import json
import socket
import sqlite3
import threading
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import pytest

from md2docx import CliError, ConvertError
from md2docx.citations import split_citation_text
from md2docx.cli import main
from md2docx.convert import convert
from md2docx.zotero import item_from_local_api, load_citation_file, read_library, zotero_data_dir
from tests.conftest import ROOT, save_placeholder

LIBRARY = json.loads((ROOT / "tests" / "fixtures" / "zotero-library.json").read_text(encoding="utf-8"))
FIXTURE = ROOT / "tests" / "fixtures" / "citations.md"
API_CITATIONS = ROOT / "tests" / "fixtures" / "citations.api.json"


class _BBTServer(ThreadingHTTPServer):
    mode = "bbt"
    seen_header: str | None = None
    last_style: str | None = None


class _Handler(BaseHTTPRequestHandler):
    server: _BBTServer

    def do_GET(self) -> None:
        self.server.seen_header = self.headers.get("Zotero-Allowed-Request")
        if self.path.startswith("/connector/ping"):
            self._send(200, b"Zotero is running")
            return
        if self.path.startswith("/api/"):
            self._send(403, b'{"error":"Local API is not enabled"}')
            return
        self._send(404, b"No endpoint found")

    def do_POST(self) -> None:
        length = int(self.headers.get("Content-Length") or 0)
        body = json.loads(self.rfile.read(length).decode("utf-8"))
        self.server.seen_header = self.headers.get("Zotero-Allowed-Request")
        if self.server.mode != "bbt" or not self.path.startswith("/better-bibtex/json-rpc"):
            self._send(404, b"No endpoint found")
            return
        method = body.get("method")
        params = body.get("params")
        req_id = body.get("id")
        if method == "item.pandoc_filter":
            keys = params.get("citekeys", []) if isinstance(params, dict) else []
            items = {}
            errors = {}
            for key in keys:
                if key == "duplicate2020":
                    errors[key] = 2
                    items[key] = LIBRARY["items"]["adler2020"]
                elif key in LIBRARY["items"]:
                    items[key] = LIBRARY["items"][key]
            self._json({"jsonrpc": "2.0", "id": req_id, "result": {"errors": errors, "items": items}})
            return
        if method == "item.bibliography":
            keys, opts = _bibliography_params(params)
            self.server.last_style = (opts or {}).get("id")
            style = self.server.last_style or ""
            if style == "missing-style":
                self._json(
                    {
                        "jsonrpc": "2.0",
                        "id": req_id,
                        "error": {"code": -32000, "message": "Style not found: missing-style"},
                    }
                )
                return
            lines = [LIBRARY["bibliography"][key] for key in keys if key in LIBRARY["bibliography"]]
            self._json({"jsonrpc": "2.0", "id": req_id, "result": "\n".join(lines)})
            return
        self._json(
            {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32601, "message": "Method not found"},
            }
        )

    def log_message(self, fmt: str, *args) -> None:
        return

    def _send(self, status: int, payload: bytes) -> None:
        self.send_response(status)
        self.send_header("Content-Type", "text/plain")
        self.send_header("Content-Length", str(len(payload)))
        self.end_headers()
        self.wfile.write(payload)

    def _json(self, payload: dict) -> None:
        raw = json.dumps(payload).encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)


def _bibliography_params(params) -> tuple[list, dict]:
    if isinstance(params, list):
        keys = params[0] if params else []
        opts = params[1] if len(params) > 1 and isinstance(params[1], dict) else {}
        return list(keys), opts
    if isinstance(params, dict):
        return list(params.get("citekeys") or []), dict(params.get("options") or {})
    return [], {}


@pytest.fixture
def bbt_url():
    server = _BBTServer(("127.0.0.1", 0), _Handler)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        host, port = server.server_address
        yield server, f"http://{host}:{port}"
    finally:
        server.shutdown()
        server.server_close()


def _convert(tmp_path: Path, url: str, markdown: str | None = None, **kwargs) -> Path:
    template = save_placeholder(tmp_path / "brand.dotx")
    source = tmp_path / "in.md"
    if markdown is None:
        source.write_bytes(FIXTURE.read_bytes())
    else:
        source.write_text(markdown, encoding="utf-8")
    output = tmp_path / "out.docx"
    convert(
        template=template,
        input_md=source,
        output=output,
        zotero_url=url,
        **kwargs,
    )
    return output


def _package_text(path: Path, name: str) -> str:
    with zipfile.ZipFile(path) as package:
        return package.read(name).decode("utf-8")


def test_zotero_fields_and_bibliography(tmp_path: Path, bbt_url) -> None:
    server, url = bbt_url
    output = _convert(tmp_path, url, zotero=True)
    document = _package_text(output, "word/document.xml")
    custom = _package_text(output, "docProps/custom.xml")
    content_types = _package_text(output, "[Content_Types].xml")
    assert "ADDIN ZOTERO_ITEM CSL_CITATION" in document
    assert "ADDIN ZOTERO_BIBL" in document
    assert "CSL_BIBLIOGRAPHY" in document
    assert 'w:fldCharType="begin"' in document
    assert 'w:fldCharType="separate"' in document
    assert 'w:fldCharType="end"' in document
    assert '"locator":"12"' in document
    assert '"label":"page"' in document
    assert '"id":101' in document
    assert '"id":103' in document
    assert "(Adler, 2020)" in document
    assert "(Beck, 2019, p. 12)" in document
    assert "(Adler, 2020; Cole, 2021)" in document
    assert "Journal of Synthetic Measures, 4(1)" in document
    assert "[@adler2020]" not in document
    assert server.seen_header == "1"
    assert server.last_style == "apa"
    assert 'name="ZOTERO_PREF"' in custom
    assert 'data-version="3"' in custom
    assert "http://www.zotero.org/styles/apa" in custom
    assert 'hasBibliography="1"' in custom
    assert "custom-properties" in content_types
    clusters = document.split("CSL_CITATION")
    assert any('"id":101' in part and '"id":103' in part for part in clusters)


def test_without_zotero_cites_stay_plain(tmp_path: Path) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    before = template.read_bytes()
    output = tmp_path / "out.docx"
    convert(template=template, input_md=FIXTURE, output=output)
    document = _package_text(output, "word/document.xml")
    assert "[@adler2020]" in document
    assert "ZOTERO_ITEM" not in document
    assert "ZOTERO_BIBL" not in document
    assert template.read_bytes() == before
    with zipfile.ZipFile(output) as package:
        assert "docProps/custom.xml" not in package.namelist()


def test_unresolved_key_names_the_key_and_keeps_existing_output(tmp_path: Path, bbt_url) -> None:
    _server, url = bbt_url
    output = tmp_path / "out.docx"
    output.write_bytes(b"sentinel")
    template = save_placeholder(tmp_path / "brand.dotx")
    source = tmp_path / "in.md"
    source.write_text("See [@missing2020] and [@adler2020].\n", encoding="utf-8")
    with pytest.raises(ConvertError, match="missing2020"):
        convert(
            template=template,
            input_md=source,
            output=output,
            zotero=True,
            zotero_url=url,
        )
    assert output.read_bytes() == b"sentinel"


def test_unreachable_zotero_writes_nothing(tmp_path: Path) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    source = tmp_path / "in.md"
    source.write_text(FIXTURE.read_text(encoding="utf-8"), encoding="utf-8")
    output = tmp_path / "out.docx"
    with socket.socket() as sock:
        sock.bind(("127.0.0.1", 0))
        port = sock.getsockname()[1]
    with pytest.raises(ConvertError, match="not running"):
        convert(
            template=template,
            input_md=source,
            output=output,
            zotero=True,
            zotero_url=f"http://127.0.0.1:{port}",
        )
    assert not output.exists()


def test_style_override_and_front_matter(tmp_path: Path, bbt_url) -> None:
    server, url = bbt_url
    markdown = (
        "---\n"
        "zotero: true\n"
        "bibliography_style: chicago-author-date.csl\n"
        "---\n\n"
        + FIXTURE.read_text(encoding="utf-8")
    )
    output = _convert(tmp_path, url, markdown)
    custom = _package_text(output, "docProps/custom.xml")
    assert "http://www.zotero.org/styles/chicago-author-date" in custom
    assert server.last_style == "chicago-author-date"


def test_references_heading_is_one_bibliography(tmp_path: Path, bbt_url) -> None:
    _server, url = bbt_url
    markdown = "Claim [@adler2020].\n\n# References\n"
    output = _convert(tmp_path, url, markdown, zotero=True, bibliography=True)
    document = _package_text(output, "word/document.xml")
    assert document.count("ZOTERO_BIBL") == 1
    assert "References" in document


def test_two_markers_fail(tmp_path: Path, bbt_url) -> None:
    _server, url = bbt_url
    markdown = "Claim [@adler2020].\n\n# References\n\n<!-- bibliography -->\n"
    output = tmp_path / "out.docx"
    template = save_placeholder(tmp_path / "brand.dotx")
    source = tmp_path / "in.md"
    source.write_text(markdown, encoding="utf-8")
    with pytest.raises(ConvertError, match="Only one bibliography"):
        convert(template=template, input_md=source, output=output, zotero=True, zotero_url=url)
    assert not output.exists()


def test_bibliography_flag_appends_when_unmarked(tmp_path: Path, bbt_url) -> None:
    _server, url = bbt_url
    output = _convert(tmp_path, url, "Claim [@adler2020].\n", zotero=True, bibliography=True)
    document = _package_text(output, "word/document.xml")
    assert document.count("ZOTERO_BIBL") == 1


def test_cites_without_a_marker_have_no_bibliography(tmp_path: Path, bbt_url) -> None:
    _server, url = bbt_url
    output = _convert(tmp_path, url, "Claim [@adler2020].\n", zotero=True)
    document = _package_text(output, "word/document.xml")
    custom = _package_text(output, "docProps/custom.xml")
    assert "ZOTERO_ITEM" in document
    assert "ZOTERO_BIBL" not in document
    assert 'hasBibliography="0"' in custom


def test_code_fence_is_not_a_citation(tmp_path: Path, bbt_url) -> None:
    _server, url = bbt_url
    markdown = "```\n[@not-a-real-key]\n```\n\nSee [@adler2020].\n"
    output = _convert(tmp_path, url, markdown, zotero=True)
    document = _package_text(output, "word/document.xml")
    assert "[@not-a-real-key]" in document
    assert "(Adler, 2020)" in document


def test_unclosed_citation_fails(tmp_path: Path, bbt_url) -> None:
    _server, url = bbt_url
    template = save_placeholder(tmp_path / "brand.dotx")
    source = tmp_path / "in.md"
    source.write_text("See [@adler2020 for this.\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    with pytest.raises(ConvertError, match="Unclosed citation"):
        convert(template=template, input_md=source, output=output, zotero=True, zotero_url=url)
    assert not output.exists()


def test_missing_style_is_a_convert_error(tmp_path: Path, bbt_url) -> None:
    _server, url = bbt_url
    template = save_placeholder(tmp_path / "brand.dotx")
    source = tmp_path / "in.md"
    source.write_text("See [@adler2020].\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    with pytest.raises(ConvertError, match="missing-style"):
        convert(
            template=template,
            input_md=source,
            output=output,
            zotero=True,
            zotero_url=url,
            bibliography_style="missing-style",
        )
    assert not output.exists()


def test_citation_flags_without_zotero_exit_2(tmp_path: Path, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    source = tmp_path / "in.md"
    source.write_text("Hello\n", encoding="utf-8")
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(source),
            "--output",
            str(tmp_path / "out.docx"),
            "--bibliography-style",
            "apa",
        ]
    )
    assert code == 2
    assert "require --zotero" in capsys.readouterr().err
    assert not (tmp_path / "out.docx").exists()


def test_remote_zotero_url_is_rejected(tmp_path: Path, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    source = tmp_path / "in.md"
    source.write_text("Hello\n", encoding="utf-8")
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(source),
            "--output",
            str(tmp_path / "out.docx"),
            "--zotero",
            "--zotero-url",
            "https://api.zotero.org",
        ]
    )
    assert code == 2
    assert "local Zotero" in capsys.readouterr().err


def test_help_lists_zotero(capsys) -> None:
    assert main(["--help"]) == 0
    help_text = capsys.readouterr().out
    assert "--zotero" in help_text
    assert "--citations" in help_text


def _refuse_network(*_args, **_kwargs):
    raise AssertionError("Zotero was contacted")


def test_citations_file_writes_fields_without_network(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setattr("urllib.request.urlopen", _refuse_network)
    monkeypatch.setattr("md2docx.zotero.urllib.request.urlopen", _refuse_network)
    monkeypatch.setattr("md2docx.convert.ZoteroLibrary", _refuse_network)
    template = save_placeholder(tmp_path / "brand.dotx")
    output = tmp_path / "out.docx"
    convert(
        template=template,
        input_md=FIXTURE,
        output=output,
        citations_path=API_CITATIONS,
        bibliography_style="chicago-author-date",
    )
    document = _package_text(output, "word/document.xml")
    custom = _package_text(output, "docProps/custom.xml")
    assert "ADDIN ZOTERO_ITEM CSL_CITATION" in document
    assert "ADDIN ZOTERO_BIBL" in document
    assert "CSL_BIBLIOGRAPHY" in document
    assert "http://zotero.org/users/42/items/AAAA0001" in document
    assert "http://zotero.org/users/42/items/BBBB0002" in document
    assert "Synthetic attention scale" in document
    assert "Adler, A. (2020)." in document
    assert "(Adler, 2020)" in document
    assert "(Beck, 2019, p. 12)" in document
    assert "(Adler, 2020; Cole, 2021)" in document
    assert '"locator":"12"' in document
    assert "[@adler2020]" not in document
    assert "http://www.zotero.org/styles/chicago-author-date" in custom
    assert 'name="ZOTERO_PREF"' in custom
    assert 'hasBibliography="1"' in custom


def test_citations_file_accepts_csl_library_shape(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setattr("md2docx.zotero.urllib.request.urlopen", _refuse_network)
    output = _convert_citations(tmp_path, ROOT / "tests" / "fixtures" / "zotero-library.json")
    document = _package_text(output, "word/document.xml")
    assert "http://zotero.org/users/42/items/AAAA0001" in document
    assert '"id":101' in document
    assert "ADDIN ZOTERO_BIBL" in document


def test_citations_file_missing_key_keeps_existing_output(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setattr("md2docx.zotero.urllib.request.urlopen", _refuse_network)
    output = tmp_path / "out.docx"
    output.write_bytes(b"sentinel")
    source = tmp_path / "in.md"
    source.write_text("See [@missing2020].\n", encoding="utf-8")
    with pytest.raises(ConvertError, match="missing2020"):
        convert(
            template=save_placeholder(tmp_path / "brand.dotx"),
            input_md=source,
            output=output,
            citations_path=API_CITATIONS,
        )
    assert output.read_bytes() == b"sentinel"


def test_citations_file_item_without_library_id_writes_nothing(tmp_path: Path) -> None:
    path = tmp_path / "citations.json"
    path.write_text(
        json.dumps(
            {
                "items": {
                    "adler2020": {
                        "key": "AAAA0001",
                        "data": {"itemType": "journalArticle", "title": "Synthetic attention scale"},
                    }
                }
            }
        ),
        encoding="utf-8",
    )
    source = tmp_path / "in.md"
    source.write_text("See [@adler2020].\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    with pytest.raises(ConvertError, match="library id"):
        convert(
            template=save_placeholder(tmp_path / "brand.dotx"),
            input_md=source,
            output=output,
            citations_path=path,
        )
    assert not output.exists()


def test_group_library_uri_and_bibliography_line(tmp_path: Path) -> None:
    path = tmp_path / "citations.json"
    path.write_text(
        json.dumps(
            {
                "items": {
                    "adler2020": {
                        "key": "AAAA0001",
                        "library": {"type": "group", "id": 7},
                        "data": {
                            "itemType": "journalArticle",
                            "title": "Synthetic attention scale",
                            "creators": [
                                {"creatorType": "author", "firstName": "Ada", "lastName": "Adler"}
                            ],
                            "date": "2020",
                        },
                        "bibliography": "Adler, A. (2020). Synthetic attention scale.",
                    },
                    "unused": "not-an-item",
                }
            }
        ),
        encoding="utf-8",
    )
    resolution = load_citation_file(path, ["adler2020"])
    item = resolution.items["adler2020"]
    assert item.uris == ("http://zotero.org/groups/7/items/AAAA0001",)
    assert item.bibliography == "Adler, A. (2020). Synthetic attention scale."
    source = tmp_path / "in.md"
    source.write_text("See [@adler2020].\n\n<!-- bibliography -->\n", encoding="utf-8")
    output = tmp_path / "out.docx"
    convert(
        template=save_placeholder(tmp_path / "brand.dotx"),
        input_md=source,
        output=output,
        citations_path=path,
    )
    document = _package_text(output, "word/document.xml")
    assert "http://zotero.org/groups/7/items/AAAA0001" in document
    assert "Adler, A. (2020). Synthetic attention scale." in document


def test_citations_with_zotero_exits_2(tmp_path: Path, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(FIXTURE),
            "--output",
            str(tmp_path / "out.docx"),
            "--zotero",
            "--citations",
            str(API_CITATIONS),
        ]
    )
    assert code == 2
    assert "Do not combine --citations" in capsys.readouterr().err
    assert not (tmp_path / "out.docx").exists()


def test_citations_bad_json_exits_2(tmp_path: Path, capsys) -> None:
    template = save_placeholder(tmp_path / "brand.dotx")
    bad = tmp_path / "bad.json"
    bad.write_text("{", encoding="utf-8")
    code = main(
        [
            "--template",
            str(template),
            "--input",
            str(FIXTURE),
            "--output",
            str(tmp_path / "out.docx"),
            "--citations",
            str(bad),
        ]
    )
    assert code == 2
    assert "Invalid JSON" in capsys.readouterr().err
    assert not (tmp_path / "out.docx").exists()


def _convert_citations(tmp_path: Path, citations: Path) -> Path:
    template = save_placeholder(tmp_path / "brand.dotx")
    output = tmp_path / "out.docx"
    convert(
        template=template,
        input_md=FIXTURE,
        output=output,
        citations_path=citations,
    )
    return output


def test_duplicate_key_and_bad_front_matter(tmp_path: Path, bbt_url) -> None:
    _server, url = bbt_url
    template = save_placeholder(tmp_path / "brand.dotx")
    source = tmp_path / "in.md"
    source.write_text("See [@duplicate2020].\n", encoding="utf-8")
    with pytest.raises(ConvertError, match="more than one Zotero item"):
        convert(
            template=template,
            input_md=source,
            output=tmp_path / "out.docx",
            zotero=True,
            zotero_url=url,
        )
    source.write_text("---\nzotero: maybe\n---\n\nHello\n", encoding="utf-8")
    with pytest.raises(CliError, match="true or false"):
        convert(
            template=template,
            input_md=source,
            output=tmp_path / "out.docx",
            zotero_url=url,
        )


def test_parser_forms() -> None:
    pieces = split_citation_text(
        "A [@adler2020] B [@beck2019, p. 12] C [@adler2020; @cole2021]."
    )
    cites = [piece for piece in pieces if not isinstance(piece, str)]
    assert pieces[0] == "A "
    assert cites[0].items[0].key == "adler2020"
    assert cites[1].items[0].key == "beck2019"
    assert cites[1].items[0].locator == "12"
    assert cites[1].items[0].label == "page"
    assert [item.key for item in cites[2].items] == ["adler2020", "cole2021"]
    prefix = split_citation_text("[see @adler2020; @cole2021, pp. 3-4]")[0]
    assert prefix.items[0].prefix == "see "
    assert prefix.items[1].locator == "3-4"
    suppressed = split_citation_text("[-@adler2020]")[0]
    assert suppressed.items[0].suppress_author is True
    email = split_citation_text("Write to studio@example.com today.")
    assert email == ["Write to studio@example.com today."]
    bare = split_citation_text("See @adler2020.")
    assert bare[1].author_in_text is True
    assert bare[1].items[0].key == "adler2020"
    assert bare[2] == "."


def test_sqlite_fallback_and_local_api_shape(tmp_path: Path, bbt_url, monkeypatch) -> None:
    server, url = bbt_url
    server.mode = "sqlite"
    data = tmp_path / "zotero-data"
    data.mkdir()
    _seed_sqlite(data / "zotero.sqlite")
    monkeypatch.setenv("MD2DOCX_ZOTERO_DIR", str(data))
    output = _convert(tmp_path, url, "See [@adler2020].\n\n<!-- bibliography -->\n", zotero=True)
    missing = tmp_path / "missing.md"
    missing.write_text("See [@missing2020].\n", encoding="utf-8")
    with pytest.raises(ConvertError, match="^Unresolved citation key: missing2020") as caught:
        convert(
            template=save_placeholder(tmp_path / "brand-missing.dotx"),
            input_md=missing,
            output=tmp_path / "missing.docx",
            zotero=True,
            zotero_url=url,
        )
    assert "could not be read" not in str(caught.value)
    document = _package_text(output, "word/document.xml")
    assert "ADDIN ZOTERO_ITEM CSL_CITATION" in document
    assert "Synthetic attention scale" in document
    assert "http://zotero.org/users/42/items/AAAA0001" in document
    assert '"id":101' in document

    connection = sqlite3.connect(data / "zotero.sqlite")
    try:
        with pytest.raises(ConvertError, match="more than one"):
            read_library(connection, ["shared2020"], library=None)
        with pytest.raises(ConvertError, match="personal library"):
            read_library(connection, ["adler2020"], library="Other group")
    finally:
        connection.close()

    resolved = item_from_local_api(
        {
            "key": "AAAA0001",
            "library": {"id": 1, "type": "user"},
            "data": {
                "key": "AAAA0001",
                "citationKey": "adler2020",
                "itemType": "journalArticle",
                "title": "Synthetic attention scale",
                "date": "2020",
                "publicationTitle": "Journal of Synthetic Measures",
                "creators": [{"creatorType": "author", "firstName": "Ada", "lastName": "Adler"}],
            },
            "citation": "<span>(Adler, 2020)</span>",
            "bib": "<div>Adler, A. (2020). Synthetic attention scale.</div>",
        }
    )
    assert resolved.key == "adler2020"
    assert resolved.item_data["type"] == "article-journal"
    assert resolved.item_data["title"] == "Synthetic attention scale"
    assert resolved.citation == "(Adler, 2020)"
    assert "/" in str(resolved.item_id)


def test_data_dir_from_profile(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.delenv("MD2DOCX_ZOTERO_DIR", raising=False)
    root = tmp_path / "Zotero" / "Zotero"
    profile = root / "Profiles" / "test.default"
    profile.mkdir(parents=True)
    (root / "profiles.ini").write_text(
        "[Profile0]\nName=default\nIsRelative=1\nPath=Profiles/test.default\nDefault=1\n",
        encoding="utf-8",
    )
    library = tmp_path / "library"
    escaped = str(library).replace("\\", "\\\\")
    (profile / "prefs.js").write_text(
        f'user_pref("extensions.zotero.dataDir", "{escaped}");\n',
        encoding="utf-8",
    )
    monkeypatch.setenv("APPDATA", str(tmp_path))
    assert zotero_data_dir() == library


def _seed_sqlite(path: Path) -> None:
    connection = sqlite3.connect(path)
    connection.executescript(
        """
        CREATE TABLE libraries (libraryID INTEGER PRIMARY KEY, type TEXT);
        CREATE TABLE users (userID INTEGER PRIMARY KEY, name TEXT);
        CREATE TABLE itemTypes (itemTypeID INTEGER PRIMARY KEY, typeName TEXT);
        CREATE TABLE items (
            itemID INTEGER PRIMARY KEY, itemTypeID INT, libraryID INT, key TEXT
        );
        CREATE TABLE fields (fieldID INTEGER PRIMARY KEY, fieldName TEXT);
        CREATE TABLE itemDataValues (valueID INTEGER PRIMARY KEY, value TEXT);
        CREATE TABLE itemData (itemID INT, fieldID INT, valueID INT);
        CREATE TABLE creatorTypes (creatorTypeID INTEGER PRIMARY KEY, creatorType TEXT);
        CREATE TABLE creators (
            creatorID INTEGER PRIMARY KEY, firstName TEXT, lastName TEXT, fieldMode INT
        );
        CREATE TABLE itemCreators (
            itemID INT, creatorID INT, creatorTypeID INT, orderIndex INT
        );
        CREATE TABLE deletedItems (itemID INTEGER PRIMARY KEY, dateDeleted TEXT);
        """
    )
    connection.execute("INSERT INTO libraries VALUES (1, 'user')")
    connection.execute("INSERT INTO users VALUES (42, 'synthetic')")
    connection.execute("INSERT INTO itemTypes VALUES (1, 'journalArticle')")
    connection.execute("INSERT INTO fields VALUES (1, 'citationKey')")
    connection.execute("INSERT INTO fields VALUES (2, 'title')")
    connection.execute("INSERT INTO fields VALUES (3, 'date')")
    connection.execute("INSERT INTO creatorTypes VALUES (1, 'author')")
    connection.execute("INSERT INTO creators VALUES (1, 'Ada', 'Adler', 0)")
    _insert_item(
        connection,
        item_id=101,
        item_key="AAAA0001",
        citekey="adler2020",
        title="Synthetic attention scale",
        year="2020",
        value_base=1,
    )
    _insert_item(
        connection,
        item_id=201,
        item_key="DDDD0004",
        citekey="adler2020",
        title="Deleted copy",
        year="2020",
        value_base=10,
    )
    connection.execute("INSERT INTO deletedItems VALUES (201, '2020-01-01')")
    _insert_item(
        connection,
        item_id=301,
        item_key="EEEE0005",
        citekey="shared2020",
        title="First share",
        year="2020",
        value_base=20,
    )
    _insert_item(
        connection,
        item_id=302,
        item_key="FFFF0006",
        citekey="shared2020",
        title="Second share",
        year="2020",
        value_base=30,
    )
    connection.commit()
    connection.close()


def _insert_item(connection, *, item_id, item_key, citekey, title, year, value_base) -> None:
    connection.execute(
        "INSERT INTO items VALUES (?, 1, 1, ?)",
        (item_id, item_key),
    )
    connection.execute(
        "INSERT INTO itemDataValues VALUES (?, ?)",
        (value_base, citekey),
    )
    connection.execute(
        "INSERT INTO itemDataValues VALUES (?, ?)",
        (value_base + 1, title),
    )
    connection.execute(
        "INSERT INTO itemDataValues VALUES (?, ?)",
        (value_base + 2, year),
    )
    connection.execute(
        "INSERT INTO itemData VALUES (?, 1, ?)",
        (item_id, value_base),
    )
    connection.execute(
        "INSERT INTO itemData VALUES (?, 2, ?)",
        (item_id, value_base + 1),
    )
    connection.execute(
        "INSERT INTO itemData VALUES (?, 3, ?)",
        (item_id, value_base + 2),
    )
    connection.execute(
        "INSERT INTO itemCreators VALUES (?, 1, 1, 0)",
        (item_id,),
    )
