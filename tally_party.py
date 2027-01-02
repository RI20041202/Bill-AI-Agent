"""Tally party-ledger lookup, matching, and remembered name mappings."""

from __future__ import annotations

import html
import json
import re
from pathlib import Path
from typing import Callable

PARTY_MAP_FILENAME = "party_ledger_map.json"
PARTY_GROUPS = ("Sundry Creditors", "Sundry Debtors")

_LEDGER_RE = re.compile(r"<LEDGER\b([^>]*)>(.*?)</LEDGER>", re.S | re.I)
_GROUP_RE = re.compile(r"<GROUP\b([^>]*)>(.*?)</GROUP>", re.S | re.I)
_NAME_ATTR_RE = re.compile(r'\bNAME="([^"]*)"', re.I)


def xml_escape(text) -> str:
    return (
        str(text or "")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
        .strip()
    )


def _clean(value) -> str:
    if value is None:
        return ""
    return html.unescape(str(value)).strip()


def norm_name(name: str) -> str:
    return " ".join(_clean(name).split()).lower()


def party_match_key(group: str, extracted_name: str) -> str:
    return f"{group}|{norm_name(extracted_name)}"


def _tag(block: str, name: str) -> str:
    match = re.search(rf"<{name}\b[^>]*>(.*?)</{name}>", block, re.S | re.I)
    return _clean(match.group(1)) if match else ""


def _object_name(attrs: str, body: str) -> str:
    match = _NAME_ATTR_RE.search(attrs or "")
    if match:
        return _clean(match.group(1))
    return _tag(body, "NAME")


def _gstin(body: str) -> str:
    value = _tag(body, "PARTYGSTIN") or _tag(body, "GSTIN")
    return re.sub(r"\s", "", value).upper()


def parse_named_objects(xml_text: str, kind: str) -> list[dict]:
    pattern = _LEDGER_RE if kind.lower() == "ledger" else _GROUP_RE
    objects = []
    seen = set()
    for attrs, body in pattern.findall(xml_text or ""):
        name = _object_name(attrs, body)
        key = norm_name(name)
        if not key or key in seen:
            continue
        seen.add(key)
        objects.append(
            {
                "name": name,
                "parent": _tag(body, "PARENT"),
                "gstin": _gstin(body) if kind.lower() == "ledger" else "",
            }
        )
    return objects


def _belongs_to(start: str, parent_of: dict[str, str], target: str) -> bool:
    target_key = norm_name(target)
    current = start
    seen = set()
    while current:
        key = norm_name(current)
        if key == target_key:
            return True
        if key in seen:
            return False
        seen.add(key)
        current = parent_of.get(key, "")
    return False


def build_party_index(ledgers: list[dict], groups: list[dict]) -> dict[str, list[dict]]:
    parent_of = {norm_name(g["name"]): g.get("parent", "") for g in groups}
    for group_name in PARTY_GROUPS:
        parent_of.setdefault(norm_name(group_name), "")

    index = {group: [] for group in PARTY_GROUPS}
    for ledger in ledgers:
        parent = ledger.get("parent", "")
        for group in PARTY_GROUPS:
            if _belongs_to(parent, parent_of, group) or norm_name(parent) == norm_name(group):
                index[group].append(ledger)
                break
    for group in PARTY_GROUPS:
        index[group].sort(key=lambda item: item["name"].lower())
    return index


def collection_request(company: str, collection_id: str, obj_type: str, fetch: str) -> str:
    company_xml = xml_escape(company)
    return f"""<ENVELOPE>
    <HEADER>
        <VERSION>1</VERSION>
        <TALLYREQUEST>Export</TALLYREQUEST>
        <TYPE>Collection</TYPE>
        <ID>{collection_id}</ID>
    </HEADER>
    <BODY>
        <DESC>
            <STATICVARIABLES>
                <SVEXPORTFORMAT>$$SysName:XML</SVEXPORTFORMAT>
                <SVCURRENTCOMPANY>{company_xml}</SVCURRENTCOMPANY>
            </STATICVARIABLES>
            <TDL>
                <TDLMESSAGE>
                    <COLLECTION NAME="{collection_id}">
                        <TYPE>{obj_type}</TYPE>
                        <FETCH>{fetch}</FETCH>
                    </COLLECTION>
                </TDLMESSAGE>
            </TDL>
        </DESC>
    </BODY>
</ENVELOPE>"""


def _export(cfg: dict, post: Callable, collection_id: str, obj_type: str, fetch: str) -> str:
    response = post(cfg["url"], collection_request(cfg["company"], collection_id, obj_type, fetch))
    if getattr(response, "status_code", 200) != 200:
        raise RuntimeError(f"Tally answered with HTTP {response.status_code}")
    text = response.text or ""
    errors = re.findall(r"<LINEERROR>(.*?)</LINEERROR>", text, re.S | re.I)
    if errors:
        raise RuntimeError("; ".join(_clean(err) for err in errors))
    return text


def fetch_party_index(cfg: dict, post: Callable) -> dict[str, list[dict]]:
    """Fetch ledgers and groups once, then keep only party ledgers under each group."""
    ledger_xml = _export(cfg, post, "AgentPartyLedgers", "Ledger", "Name, Parent, PartyGSTIN, GSTIN")
    group_xml = _export(cfg, post, "AgentLedgerGroups", "Group", "Name, Parent")
    return build_party_index(
        parse_named_objects(ledger_xml, "ledger"),
        parse_named_objects(group_xml, "group"),
    )


def load_party_map(path: Path) -> dict[str, str]:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    if not isinstance(data, dict):
        return {}
    return {str(k): str(v) for k, v in data.items() if str(k).strip() and str(v).strip()}


def save_party_map(path: Path, mapping: dict[str, str]) -> None:
    path.write_text(json.dumps(mapping, indent=2, sort_keys=True), encoding="utf-8")


def remember_party_mapping(path: Path, group: str, extracted_name: str, chosen_name: str) -> dict[str, str]:
    mapping = load_party_map(path)
    extracted_key = norm_name(extracted_name)
    chosen = _clean(chosen_name)
    if extracted_key and chosen and extracted_key != norm_name(chosen):
        mapping[party_match_key(group, extracted_name)] = chosen
        save_party_map(path, mapping)
    return mapping


def find_ledger(ledgers: list[dict], name: str) -> dict | None:
    wanted = norm_name(name)
    if not wanted:
        return None
    for ledger in ledgers:
        if norm_name(ledger["name"]) == wanted:
            return ledger
    return None


def gstin_matches(ledgers: list[dict], gstin: str) -> list[dict]:
    wanted = re.sub(r"\s", "", gstin or "").upper()
    if not wanted:
        return []
    return [ledger for ledger in ledgers if ledger.get("gstin") == wanted]


def _token_overlap(a: str, b: str) -> float:
    left = set(re.findall(r"[a-z0-9]+", norm_name(a)))
    right = set(re.findall(r"[a-z0-9]+", norm_name(b)))
    if not left or not right:
        return 0.0
    return len(left & right) / len(left | right)


def rank_ledgers(
    extracted_name: str,
    gstin: str,
    ledgers: list[dict],
    names_match: Callable[[str, str], bool],
    remembered_name: str = "",
) -> list[dict]:
    gstin_hits = {norm_name(item["name"]) for item in gstin_matches(ledgers, gstin)}
    remembered_key = norm_name(remembered_name)

    def score(ledger: dict) -> tuple:
        name = ledger["name"]
        key = norm_name(name)
        points = 0
        if remembered_key and key == remembered_key:
            points += 300
        if key in gstin_hits:
            points += 200
        if names_match(extracted_name, name):
            points += 100
        points += int(_token_overlap(extracted_name, name) * 50)
        return (-points, name.lower())

    return sorted(ledgers, key=score)


def classify_party(
    extracted_name: str,
    gstin: str,
    group: str,
    index: dict[str, list[dict]],
    party_map: dict[str, str],
    names_match: Callable[[str, str], bool],
) -> dict:
    ledgers = index.get(group, [])
    exact = find_ledger(ledgers, extracted_name)
    if exact:
        return {
            "status": "exact",
            "group": group,
            "extracted": extracted_name,
            "chosen": exact["name"],
            "reason": "exact",
            "preselect": exact["name"],
            "options": ledgers,
        }

    remembered = party_map.get(party_match_key(group, extracted_name), "")
    remembered_ledger = find_ledger(ledgers, remembered) if remembered else None
    gstin_hits = gstin_matches(ledgers, gstin)
    preselect = ""
    reason = ""
    if remembered_ledger:
        preselect = remembered_ledger["name"]
        reason = "remembered"
    elif len(gstin_hits) == 1:
        preselect = gstin_hits[0]["name"]
        reason = "gstin"

    return {
        "status": "confirm",
        "group": group,
        "extracted": extracted_name,
        "chosen": "",
        "reason": reason,
        "preselect": preselect,
        "options": rank_ledgers(extracted_name, gstin, ledgers, names_match, preselect),
    }
