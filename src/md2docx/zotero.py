"""Resolve citekeys against a local Zotero desktop.

Order, and the first one that answers wins:

1. Better BibTeX JSON-RPC at ``{origin}/better-bibtex/json-rpc``.
2. The Zotero local API at ``{origin}/api/`` when that preference is on.
3. A copy of the local ``zotero.sqlite`` library, and only after
   ``/connector/ping`` says this Zotero is running.

The origin is loopback only (``MD2DOCX_ZOTERO_URL``, default
``http://127.0.0.1:23119``). There is no API key and no cloud library.
Every request sends ``Zotero-Allowed-Request: 1``; without it Zotero
closes the connection.

The live database is opened from a copy. Zotero keeps ``zotero.sqlite``
in WAL mode, and opening the original returns "database is locked".
"""

from __future__ import annotations

import json
import os
import re
import shutil
import sqlite3
import tempfile
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path

from md2docx import CliError, ConvertError

DEFAULT_ORIGIN = "http://127.0.0.1:23119"
_ALLOWED = "Zotero-Allowed-Request"
_STYLE_PREFIX = "http://www.zotero.org/styles/"

_TYPE_MAP = {
    "journalArticle": "article-journal",
    "magazineArticle": "article-magazine",
    "newspaperArticle": "article-newspaper",
    "book": "book",
    "bookSection": "chapter",
    "conferencePaper": "paper-conference",
    "thesis": "thesis",
    "report": "report",
    "webpage": "webpage",
    "blogPost": "post-weblog",
    "document": "document",
    "manuscript": "manuscript",
    "presentation": "speech",
    "letter": "personal_communication",
    "interview": "interview",
    "film": "motion_picture",
    "videoRecording": "motion_picture",
    "audioRecording": "song",
    "podcast": "song",
    "computerProgram": "software",
    "encyclopediaArticle": "entry-encyclopedia",
    "dictionaryEntry": "entry-dictionary",
}

_FIELD_MAP = {
    "title": "title",
    "publicationTitle": "container-title",
    "bookTitle": "container-title",
    "seriesTitle": "collection-title",
    "volume": "volume",
    "issue": "issue",
    "pages": "page",
    "DOI": "DOI",
    "ISBN": "ISBN",
    "ISSN": "ISSN",
    "publisher": "publisher",
    "place": "publisher-place",
    "url": "URL",
    "edition": "edition",
    "numPages": "number-of-pages",
    "date": None,
    "citationKey": None,
    "abstractNote": None,
    "extra": None,
    "accessDate": None,
    "language": "language",
    "shortTitle": "title-short",
}

_CREATOR_MAP = {
    "author": "author",
    "editor": "editor",
    "translator": "translator",
    "bookAuthor": "container-author",
    "seriesEditor": "collection-editor",
    "reviewedAuthor": "reviewed-author",
    "contributor": "author",
}


@dataclass(frozen=True)
class ResolvedItem:
    """One library item, ready to embed in a Zotero Word field."""

    key: str
    item_id: int | str
    uris: tuple[str, ...]
    item_data: dict
    citation: str | None = None
    bibliography: str | None = None


@dataclass(frozen=True)
class Resolution:
    """Items for the citekeys in the document, plus a formatted list if Zotero made one."""

    items: dict[str, ResolvedItem]
    bibliography_text: str | None = None
    source: str = ""


@dataclass
class ZoteroLibrary:
    """Client for one local Zotero origin."""

    origin: str
    library: str | None = None
    timeout: float = 5.0
    _data_dir: Path | None = field(default=None, repr=False)

    def resolve(
        self,
        keys: list[str],
        *,
        style: str,
        locale: str | None,
    ) -> Resolution:
        """Return one item per key. Missing keys and a silent connector raise."""
        self._ping()
        short = style_name(style)
        bbt = self._from_bbt(keys, short, locale)
        if bbt is not None:
            return bbt
        if self._api_enabled():
            return self._from_api(keys, short, locale)
        try:
            return self._from_sqlite(keys)
        except ConvertError as exc:
            text = str(exc)
            if text.startswith("Unresolved citation") or "more than one Zotero item" in text:
                raise
            if "not the personal library" in text:
                raise
            raise ConvertError(
                "Better BibTeX is not installed and the Zotero local API is not enabled. "
                "Install Better BibTeX, or in Zotero open Settings, Advanced, and allow "
                "other applications on this computer to communicate with Zotero. "
                f"The local library could not be read: {exc}"
            ) from exc

    def _ping(self) -> None:
        status, _body = self._request("GET", "/connector/ping")
        if status != 200:
            raise ConvertError(_down_message(self.origin))

    def _from_bbt(
        self,
        keys: list[str],
        style: str,
        locale: str | None,
    ) -> Resolution | None:
        params: dict = {"citekeys": keys, "asCSL": True, "style": style}
        if self.library:
            params["libraryID"] = self.library
        if locale:
            params["locale"] = locale
        result = self._rpc("item.pandoc_filter", params)
        if result is None:
            return None
        if not isinstance(result, dict):
            raise ConvertError("Better BibTeX returned an unexpected citation payload.")
        errors = result.get("errors") or {}
        for key, count in errors.items():
            if isinstance(count, int) and count > 1:
                raise ConvertError(
                    f"Citation key {key} matches more than one Zotero item."
                )
        raw_items = result.get("items") or {}
        if not isinstance(raw_items, dict):
            raise ConvertError("Better BibTeX returned an unexpected item map.")
        _require_keys(keys, set(raw_items))
        items = {key: item_from_bbt(key, raw_items[key]) for key in keys}
        bibliography = None
        if keys:
            opts: dict = {"contentType": "text", "id": style}
            if locale:
                opts["locale"] = locale
            biblio_params: list = [keys, opts]
            if self.library:
                biblio_params.append(self.library)
            listed = self._rpc("item.bibliography", biblio_params)
            if listed is None:
                raise ConvertError(
                    "Better BibTeX did not return a bibliography. "
                    f"Check that the style {style!r} is available in Zotero."
                )
            if not isinstance(listed, str):
                raise ConvertError("Better BibTeX returned a bibliography that is not text.")
            bibliography = clean_bibliography(listed)
        return Resolution(items=items, bibliography_text=bibliography, source="better-bibtex")

    def _api_enabled(self) -> bool:
        status, _body = self._request("GET", "/api/users/0/items?limit=1")
        return status == 200

    def _from_api(self, keys: list[str], style: str, locale: str | None) -> Resolution:
        items: dict[str, ResolvedItem] = {}
        missing: list[str] = []
        for key in _unique(keys):
            if key in items:
                continue
            found = self._search_api(key, style, locale)
            if not found:
                missing.append(key)
                continue
            if len(found) > 1:
                raise ConvertError(
                    f"Citation key {key} matches more than one Zotero item."
                )
            items[key] = found[0]
        _require_keys(keys, set(items), missing=missing)
        lines = [items[key].bibliography for key in _unique(keys) if items[key].bibliography]
        bibliography = "\n".join(lines) if lines else None
        return Resolution(items=items, bibliography_text=bibliography, source="local-api")

    def _search_api(
        self,
        key: str,
        style: str,
        locale: str | None,
    ) -> list[ResolvedItem]:
        query = {
            "q": key,
            "qmode": "titleCreatorYear",
            "include": "data,citation,bib",
            "style": style,
        }
        if locale:
            query["locale"] = locale
        path = "/api/users/0/items?" + urllib.parse.urlencode(query)
        status, body = self._request("GET", path)
        if status == 403:
            raise ConvertError(
                "The Zotero local API is not enabled. In Zotero open Settings, "
                "Advanced, and allow other applications on this computer to communicate "
                "with Zotero."
            )
        if status != 200:
            raise ConvertError(
                f"Zotero local API returned HTTP {status} while looking up {key}."
            )
        try:
            payload = json.loads(body.decode("utf-8"))
        except json.JSONDecodeError as exc:
            raise ConvertError(f"Zotero local API returned invalid JSON for {key}.") from exc
        if not isinstance(payload, list):
            raise ConvertError(f"Zotero local API returned an unexpected payload for {key}.")
        return [item_from_local_api(entry) for entry in payload if _exact_citation_key(entry, key)]

    def _from_sqlite(self, keys: list[str]) -> Resolution:
        data_dir = self._data_dir or zotero_data_dir()
        return read_library_file(data_dir / "zotero.sqlite", keys, library=self.library)

    def _rpc(self, method: str, params) -> object | None:
        status, body = self._request(
            "POST",
            "/better-bibtex/json-rpc",
            {"jsonrpc": "2.0", "method": method, "params": params, "id": 1},
        )
        if status == 404:
            return None
        if status != 200:
            detail = body.decode("utf-8", errors="replace")[:240]
            raise ConvertError(
                f"Better BibTeX returned HTTP {status} for {method}. {detail}".strip()
            )
        try:
            payload = json.loads(body.decode("utf-8"))
        except json.JSONDecodeError as exc:
            raise ConvertError(f"Better BibTeX returned invalid JSON for {method}.") from exc
        error = payload.get("error")
        if error:
            message = error.get("message") if isinstance(error, dict) else str(error)
            raise ConvertError(f"Better BibTeX error: {message}")
        return payload.get("result")

    def _request(self, method: str, path: str, payload: dict | None = None) -> tuple[int, bytes]:
        url = self.origin.rstrip("/") + path
        data = None if payload is None else json.dumps(payload).encode("utf-8")
        headers = {_ALLOWED: "1", "Accept": "application/json"}
        if data is not None:
            headers["Content-Type"] = "application/json"
        request = urllib.request.Request(url, data=data, headers=headers, method=method)
        try:
            with urllib.request.urlopen(request, timeout=self.timeout) as response:
                return response.status, response.read()
        except urllib.error.HTTPError as exc:
            detail = exc.read() if exc.fp is not None else b""
            return exc.code, detail
        except urllib.error.URLError as exc:
            raise ConvertError(_down_message(self.origin)) from exc


def style_name(style: str) -> str:
    """Short style id when ``style`` is a zotero.org style URI."""
    if style.startswith(_STYLE_PREFIX):
        return style[len(_STYLE_PREFIX) :]
    return style


def item_from_bbt(key: str, raw: dict) -> ResolvedItem:
    """Better BibTeX CSL item (``citation-key`` and ``custom`` stripped)."""
    if not isinstance(raw, dict):
        raise ConvertError(f"Better BibTeX returned an unexpected item for {key}.")
    custom = raw.get("custom") if isinstance(raw.get("custom"), dict) else {}
    uri = str(custom.get("uri") or "")
    if not uri:
        raw_id = raw.get("id")
        if isinstance(raw_id, str) and "/" in raw_id:
            uri = raw_id
    item_id = custom.get("itemID")
    if item_id is None or item_id == "":
        item_id = uri or key
    if isinstance(item_id, str) and item_id.isdigit():
        item_id = int(item_id)
    data = {name: value for name, value in raw.items() if name not in {"citation-key", "custom"}}
    data["id"] = item_id
    uris = (uri,) if uri else ()
    if not uris:
        raise ConvertError(f"Citation key {key} has no Zotero item URI.")
    return ResolvedItem(key=key, item_id=item_id, uris=uris, item_data=data)


def item_from_local_api(entry: dict) -> ResolvedItem:
    """One Zotero local-API item (``include=data,citation,bib``)."""
    if not isinstance(entry, dict):
        raise ConvertError("Zotero local API returned an unexpected item.")
    data = entry.get("data") if isinstance(entry.get("data"), dict) else {}
    key = str(data.get("citationKey") or "")
    item_key = str(data.get("key") or entry.get("key") or "")
    library = entry.get("library") if isinstance(entry.get("library"), dict) else {}
    library_id = library.get("id")
    user_id = library.get("user") or library.get("userID")
    if user_id:
        uri = f"http://zotero.org/users/{user_id}/items/{item_key}"
    else:
        local_id = library_id if library_id is not None else 0
        uri = f"http://zotero.org/users/local/{local_id}/items/{item_key}"
    fields = {name: value for name, value in data.items() if isinstance(value, str)}
    creators = [_creator_from_api(row) for row in data.get("creators") or []]
    item_data = csl_item(str(data.get("itemType") or "document"), fields, creators)
    item_data["id"] = uri
    citation = _plain_markup(entry.get("citation"))
    bibliography = _plain_markup(entry.get("bib"))
    return ResolvedItem(
        key=key,
        item_id=uri,
        uris=(uri,),
        item_data=item_data,
        citation=citation or None,
        bibliography=bibliography or None,
    )


def load_citation_file(path: Path, keys: list[str]) -> Resolution:
    """Items for ``keys`` from a citation JSON file. Zotero is not contacted.

    Unused items in the file are not read. A markdown citekey with no item
    is an error. The item's URI is what Word Refresh looks up later.
    """
    try:
        text = path.read_text(encoding="utf-8")
    except OSError as exc:
        raise CliError(f"Cannot read citation file {path}: {exc}") from exc
    try:
        payload = json.loads(text)
    except json.JSONDecodeError as exc:
        raise CliError(f"Invalid JSON in {path}: {exc.msg}") from exc
    if not isinstance(payload, dict):
        raise CliError(f"Citation file {path} must be a JSON object.")
    items_raw = payload.get("items")
    if not isinstance(items_raw, dict):
        raise CliError(f"Citation file {path} must contain an items object.")
    found: dict[str, ResolvedItem] = {}
    for citekey in _unique(keys):
        raw = items_raw.get(citekey)
        if raw is None:
            continue
        if not isinstance(raw, dict):
            raise CliError(f"Citation {citekey} in {path} must be an object.")
        found[citekey] = item_from_citation_record(citekey, raw)
    _require_keys(keys, set(found))
    return Resolution(items=found, bibliography_text=None, source="file")


def item_from_citation_record(citekey: str, raw: dict) -> ResolvedItem:
    """One file entry: a Zotero API item, or a CSL item with ``custom.uri``."""
    bibliography = raw.get("bibliography")
    if bibliography is not None and not isinstance(bibliography, str):
        raise ConvertError(f"Citation {citekey} bibliography must be text.")
    body = {name: value for name, value in raw.items() if name != "bibliography"}
    if isinstance(body.get("data"), dict):
        item = _item_from_api_record(citekey, body)
    else:
        item = item_from_bbt(citekey, body)
    if not isinstance(bibliography, str) or not bibliography.strip():
        return item
    return ResolvedItem(
        key=item.key,
        item_id=item.item_id,
        uris=item.uris,
        item_data=item.item_data,
        citation=item.citation,
        bibliography=bibliography.strip(),
    )


def _item_from_api_record(citekey: str, raw: dict) -> ResolvedItem:
    """Zotero API item (`key`, `library`, `data`). The citekey is the JSON key."""
    data = raw.get("data")
    if not isinstance(data, dict):
        raise ConvertError(f"Citation {citekey} has no Zotero item.")
    item_key = str(raw.get("key") or data.get("key") or "").strip()
    if not item_key or "/" in item_key or any(char.isspace() for char in item_key):
        raise ConvertError(f"Citation {citekey} has no Zotero item key.")
    uri = _library_uri(raw.get("library"), item_key, citekey)
    fields = {name: value for name, value in data.items() if isinstance(value, str)}
    creators = [
        _creator_from_api(row)
        for row in data.get("creators") or []
        if isinstance(row, dict)
    ]
    item_data = csl_item(str(data.get("itemType") or "document"), fields, creators)
    item_data["id"] = uri
    return ResolvedItem(key=citekey, item_id=uri, uris=(uri,), item_data=item_data)


def _library_uri(library: object, item_key: str, citekey: str) -> str:
    if not isinstance(library, dict):
        raise ConvertError(f"Citation {citekey} has no Zotero library id.")
    lib_id = library.get("id")
    if isinstance(lib_id, bool) or lib_id is None:
        raise ConvertError(f"Citation {citekey} has no Zotero library id.")
    if isinstance(lib_id, str):
        lib_id = lib_id.strip()
        if not lib_id:
            raise ConvertError(f"Citation {citekey} has no Zotero library id.")
    elif not isinstance(lib_id, int):
        raise ConvertError(f"Citation {citekey} has no Zotero library id.")
    kind = str(library.get("type") or "user").strip().lower()
    if kind == "group":
        prefix = "groups"
    elif kind == "user":
        prefix = "users"
    else:
        raise ConvertError(f"Citation {citekey} library type must be user or group.")
    return f"http://zotero.org/{prefix}/{lib_id}/items/{item_key}"


def read_library_file(
    sqlite_path: Path,
    keys: list[str],
    *,
    library: str | None,
) -> Resolution:
    """Copy ``sqlite_path`` (and its WAL) and resolve ``keys`` from the copy."""
    if not sqlite_path.is_file():
        raise ConvertError(f"Zotero library not found: {sqlite_path}")
    temporary = tempfile.TemporaryDirectory(prefix="md2docx-zotero-")
    try:
        dest = Path(temporary.name) / "zotero.sqlite"
        shutil.copy2(sqlite_path, dest)
        for suffix in ("-wal", "-shm"):
            extra = Path(str(sqlite_path) + suffix)
            if extra.is_file():
                shutil.copy2(extra, Path(str(dest) + suffix))
        connection = sqlite3.connect(dest.resolve().as_uri() + "?mode=ro", uri=True)
        try:
            return read_library(connection, keys, library=library)
        finally:
            connection.close()
    finally:
        temporary.cleanup()


def read_library(
    connection: sqlite3.Connection,
    keys: list[str],
    *,
    library: str | None,
) -> Resolution:
    """Resolve citekeys from an already-open Zotero database."""
    library_id = _user_library_id(connection)
    _check_library_hint(library, library_id)
    user_id = _user_id(connection)
    items: dict[str, ResolvedItem] = {}
    for key in _unique(keys):
        item_ids = _item_ids_for_key(connection, key, library_id)
        if not item_ids:
            continue
        if len(item_ids) > 1:
            raise ConvertError(f"Citation key {key} matches more than one Zotero item.")
        items[key] = _item_from_row(connection, item_ids[0], key, user_id, library_id)
    _require_keys(keys, set(items))
    return Resolution(items=items, bibliography_text=None, source="sqlite")


def zotero_data_dir() -> Path:
    """Data directory: ``MD2DOCX_ZOTERO_DIR``, else the profile ``dataDir``, else ``~/Zotero``."""
    override = os.environ.get("MD2DOCX_ZOTERO_DIR")
    if override:
        return Path(override)
    appdata = os.environ.get("APPDATA")
    if appdata:
        root = Path(appdata) / "Zotero" / "Zotero"
        profile = _default_profile_dir(root)
        if profile is not None:
            configured = _pref_path(profile / "prefs.js", "extensions.zotero.dataDir")
            if configured is not None:
                return configured
    return Path.home() / "Zotero"


def csl_item(item_type: str, fields: dict[str, str], creators: list[tuple[str, dict]]) -> dict:
    """CSL ``itemData`` from Zotero fields. Abstracts and notes are left out."""
    data: dict = {"type": _TYPE_MAP.get(item_type, "document")}
    for name, value in fields.items():
        if not value:
            continue
        if name == "date":
            issued = _issued(value)
            if issued:
                data["issued"] = issued
            continue
        mapped = _FIELD_MAP.get(name)
        if mapped:
            data[mapped] = value
    for creator_type, person in creators:
        slot = _CREATOR_MAP.get(creator_type)
        if slot is None:
            continue
        data.setdefault(slot, []).append(person)
    return data


def clean_bibliography(text: str) -> str:
    """One reference per line, HTML removed, blank lines dropped."""
    plain = _strip_tags(text).replace("\r\n", "\n").replace("\r", "\n")
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in plain.split("\n")]
    return "\n".join(line for line in lines if line)


def _creator_from_api(row: dict) -> tuple[str, dict]:
    creator_type = str(row.get("creatorType") or "author")
    if row.get("name"):
        return creator_type, {"literal": str(row["name"])}
    return creator_type, _person(str(row.get("firstName") or ""), str(row.get("lastName") or ""), 0)


def _person(first: str, last: str, field_mode: int) -> dict:
    if field_mode == 1 or (last and not first):
        if field_mode == 1:
            return {"literal": last}
    person = {}
    if last:
        person["family"] = last
    if first:
        person["given"] = first
    return person or {"literal": last or first or "Unknown"}


def _issued(date: str) -> dict | None:
    match = re.match(r"^(\d{4})(?:-(\d{1,2})(?:-(\d{1,2}))?)?$", date.strip())
    if match:
        parts = [int(part) for part in match.groups() if part]
        return {"date-parts": [parts]}
    year = re.search(r"(\d{4})", date)
    if year:
        return {"date-parts": [[int(year.group(1))]]}
    return None


def _exact_citation_key(entry: dict, key: str) -> bool:
    data = entry.get("data") if isinstance(entry, dict) else None
    if not isinstance(data, dict):
        return False
    return data.get("citationKey") == key


def _plain_markup(value: object) -> str:
    if not isinstance(value, str):
        return ""
    return clean_bibliography(value)


def _strip_tags(value: str) -> str:
    text = re.sub(r"<[^>]+>", "", value)
    return (
        text.replace("&amp;", "&")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", '"')
        .replace("&#39;", "'")
        .replace("&nbsp;", " ")
    )


def _require_keys(keys: list[str], found: set[str], missing: list[str] | None = None) -> None:
    absent = missing if missing is not None else [key for key in _unique(keys) if key not in found]
    if not absent:
        return
    if len(absent) == 1:
        raise ConvertError(f"Unresolved citation key: {absent[0]}.")
    raise ConvertError("Unresolved citation keys: " + ", ".join(absent) + ".")


def _unique(keys: list[str]) -> list[str]:
    seen: list[str] = []
    for key in keys:
        if key not in seen:
            seen.append(key)
    return seen


def _user_library_id(connection: sqlite3.Connection) -> int:
    try:
        row = connection.execute(
            "SELECT libraryID FROM libraries WHERE type = 'user' LIMIT 1"
        ).fetchone()
    except sqlite3.Error as exc:
        raise ConvertError(f"Zotero library could not be read ({exc}).") from exc
    if row is None:
        raise ConvertError("Zotero library has no personal library.")
    return int(row[0])


def _check_library_hint(library: str | None, library_id: int) -> None:
    if library is None or not str(library).strip():
        return
    token = str(library).strip().casefold()
    if token in {"user", "my library", str(library_id)}:
        return
    raise ConvertError(
        f"Zotero library {library!r} is not the personal library. "
        "Group libraries need Better BibTeX."
    )


def _user_id(connection: sqlite3.Connection) -> int | None:
    try:
        row = connection.execute("SELECT userID FROM users LIMIT 1").fetchone()
    except sqlite3.Error:
        return None
    if row is None:
        return None
    return int(row[0])


def _item_ids_for_key(
    connection: sqlite3.Connection, key: str, library_id: int
) -> list[int]:
    deleted = _deleted_clause(connection)
    try:
        rows = connection.execute(
            f"""
            SELECT i.itemID
            FROM items i
            JOIN itemData d ON d.itemID = i.itemID
            JOIN fields f ON f.fieldID = d.fieldID AND f.fieldName = 'citationKey'
            JOIN itemDataValues v ON v.valueID = d.valueID
            WHERE v.value = ?
              AND i.libraryID = ?
              {deleted}
            """,
            (key, library_id),
        ).fetchall()
    except sqlite3.Error as exc:
        raise ConvertError(f"Zotero library could not be read ({exc}).") from exc
    return [int(row[0]) for row in rows]


def _deleted_clause(connection: sqlite3.Connection) -> str:
    try:
        connection.execute("SELECT 1 FROM deletedItems LIMIT 1")
    except sqlite3.Error:
        return ""
    return "AND i.itemID NOT IN (SELECT itemID FROM deletedItems)"


def _item_from_row(
    connection: sqlite3.Connection,
    item_id: int,
    citekey: str,
    user_id: int | None,
    library_id: int,
) -> ResolvedItem:
    try:
        row = connection.execute(
            """
            SELECT i.key, t.typeName
            FROM items i
            JOIN itemTypes t ON t.itemTypeID = i.itemTypeID
            WHERE i.itemID = ?
            """,
            (item_id,),
        ).fetchone()
        field_rows = connection.execute(
            """
            SELECT f.fieldName, v.value
            FROM itemData d
            JOIN fields f ON f.fieldID = d.fieldID
            JOIN itemDataValues v ON v.valueID = d.valueID
            WHERE d.itemID = ?
            """,
            (item_id,),
        ).fetchall()
        creator_rows = connection.execute(
            """
            SELECT c.firstName, c.lastName, c.fieldMode, ct.creatorType
            FROM itemCreators ic
            JOIN creators c ON c.creatorID = ic.creatorID
            JOIN creatorTypes ct ON ct.creatorTypeID = ic.creatorTypeID
            WHERE ic.itemID = ?
            ORDER BY ic.orderIndex
            """,
            (item_id,),
        ).fetchall()
    except sqlite3.Error as exc:
        raise ConvertError(f"Zotero library could not be read ({exc}).") from exc
    if row is None:
        raise ConvertError(f"Unresolved citation key: {citekey}.")
    item_key = str(row[0])
    if user_id is None:
        uri = f"http://zotero.org/users/local/{library_id}/items/{item_key}"
    else:
        uri = f"http://zotero.org/users/{user_id}/items/{item_key}"
    fields = {str(name): str(value) for name, value in field_rows}
    creators = [
        (str(creator_type), _person(str(first or ""), str(last or ""), int(mode or 0)))
        for first, last, mode, creator_type in creator_rows
    ]
    item_data = csl_item(str(row[1]), fields, creators)
    item_data["id"] = item_id
    return ResolvedItem(
        key=citekey,
        item_id=item_id,
        uris=(uri,),
        item_data=item_data,
    )


def _default_profile_dir(root: Path) -> Path | None:
    profiles = root / "profiles.ini"
    if not profiles.is_file():
        return None
    blocks: list[dict[str, str]] = []
    current: dict[str, str] | None = None
    for line in profiles.read_text(encoding="utf-8", errors="replace").splitlines():
        stripped = line.strip()
        if stripped.startswith("[") and stripped.endswith("]"):
            current = {}
            blocks.append(current)
            continue
        if current is None or "=" not in stripped:
            continue
        name, value = stripped.split("=", 1)
        current[name.strip()] = value.strip()
    chosen = next((block for block in blocks if block.get("Default") == "1"), None)
    if chosen is None:
        chosen = next((block for block in blocks if "Path" in block), None)
    if chosen is None:
        return None
    path = Path(chosen["Path"])
    if chosen.get("IsRelative", "1") == "1":
        path = root / path
    return path


def _pref_path(prefs: Path, name: str) -> Path | None:
    if not prefs.is_file():
        return None
    text = prefs.read_text(encoding="utf-8", errors="replace")
    pattern = re.compile(
        r'user_pref\("' + re.escape(name) + r'",\s*"((?:\\.|[^"\\])*)"\)'
    )
    match = pattern.search(text)
    if match is None:
        return None
    raw = match.group(1).encode("utf-8").decode("unicode_escape")
    return Path(raw)


def _down_message(origin: str) -> str:
    return (
        f"Zotero is not running at {origin}. Start Zotero. Install Better BibTeX, "
        "or in Zotero open Settings, Advanced, and allow other applications on this "
        "computer to communicate with Zotero."
    )
