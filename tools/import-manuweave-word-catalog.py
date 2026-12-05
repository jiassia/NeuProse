"""Import factual journal metadata and evidence-backed Word paragraph rules."""
import argparse
import json
from pathlib import Path
import re


JOURNALS = {
    "cn-cims": "计算机集成制造系统",
    "cn-aroc": "计算机应用研究",
    "cn-cjc": "计算机学报",
    "cn-crad": "计算机研究与发展",
    "cn-ecice": "计算机工程",
    "cn-jcad": "计算机辅助设计与图形学学报",
    "cn-jcip": "中文信息学报",
    "cn-joca": "计算机应用",
    "cn-joces": "计算机工程与科学",
    "cn-jos": "软件学报",
    "cn-jsjkx": "计算机科学",
    "cn-emt": "电子测量技术",
    "cn-jcyyy": "机床与液压",
    "cn-xddzjs": "现代电子技术",
    "cn-cgp": "中国全科医学",
    "cn-cjhp": "中国医院药学杂志",
    "cn-foodindustry": "食品工业科技",
    "cn-foodscience": "食品科学",
    "cn-statistics-decision": "统计与决策",
    "int-bmc-public-health": "BMC Public Health",
    "int-frontiers-public-health": "Frontiers in Public Health",
    "int-plos-comp-biol": "PLOS Computational Biology",
    "int-plos-one": "PLOS ONE",
    "int-ncomms": "Nature Communications",
}
FAMILIES = (
    "imported-journals", "international-journals", "chinese-engineering",
    "chinese-medical", "chinese-multidisciplinary", "computer-chinese",
    "computer-wiley", "computer-acm", "computer-ieee", "computer-elsevier",
)


def load(file):
    return json.loads(file.read_text(encoding="utf-8"))


def normalized(name):
    return re.sub(r"[\W_]+", "", name.casefold())


def caption_variant(profile):
    key = profile["id"]
    stage = profile.get("stage") or (profile.get("journal") or {}).get("stage")
    if "initial" in key or stage == "initial_submission":
        return "Initial submission"
    if "revised" in key or stage == "revision":
        return "Revision"
    if "-final-" in key or stage == "publication":
        return "Publication / final manuscript"
    return profile["name"].split(" — ")[-1][:56]


def word_rules(profile):
    rules, sources, rejected = {}, [], []
    declarations = profile.get("template", {}).get("requirements", [])
    for requirement in declarations:
        if not ("docx" in requirement.get("applies_to", []) and requirement.get("certainty") == "verified"):
            continue
        target, prop = requirement["target"], requirement["property"]
        value, src = requirement.get("expected"), requirement.get("source", {})
        locator = src.get("anchor") or src.get("locator", "")
        reason = str(requirement.get("detail", "")) + " " + str(locator)
        file = str(src.get("file", ""))
        url = src.get("url", "")
        if not locator or not isinstance(url, str) or not url.startswith(("https://", "http://")):
            continue
        if re.search(r"recommended|optional|preferred|建议|推荐|可选", reason, re.I):
            rejected.append("recommended")
            continue
        if (re.search(r"\.(?:cls|sty|tex)\b|ctan\.org", file + " " + url, re.I) or
                requirement.get("source_projection", {}).get("unit") == "tex_pt"):
            rejected.append("otherFormat")
            continue
        key, twips, line = None, value, None
        if target == "body" and prop == "line_spacing" and isinstance(value, (int, float)):
            key, twips, line = "bodyLine", round(value * 240), "auto"
            if not 120 <= twips <= 960:
                continue
        elif (target == "body" and prop == "line_spacing_pt" and isinstance(value, (int, float))
              and profile.get("rules", {}).get("body", {}).get("line_spacing_rule") == "exact"):
            key, twips, line = "bodyLine", round(value * 20), "exact"
            if not 20 <= twips <= 2880:
                continue
        elif target == "body" and prop == "alignment" and value in ("both", "justify", "left", "center", "right"):
            key, twips = "bodyAlign", "justify" if value == "both" else value
        elif target == "body" and prop == "space_after_pt" and isinstance(value, (int, float)) and 0 <= value <= 144:
            key, twips = "bodyAfter", round(value * 20)
        elif target == "document" and prop == "line_numbering" and value == "continuous":
            key = "lineNumbering"
        if not key or key in rules:
            continue
        rules[key] = twips
        if line:
            rules["bodyLineRule"] = line
        sources.append({
            "rule": key,
            "title": (file or "ManuWeave evidence")[:180],
            "quote": (src.get("anchor") or f"ManuWeave: {target}.{prop} = {value}")[:260],
            "location": str(src.get("locator", ""))[:100] or "ManuWeave",
            "date": str(src.get("retrieved_at") or profile.get("template", {}).get("source_version") or profile.get("version", ""))[:40],
            **({"url": url} if url.startswith("https://") else {}),
        })
    return rules, sources, rejected


def importer(root):
    catalog = load(root / "computer-catalog.json")
    rows = {}
    for item in catalog["journals"]:
        rows[normalized(item["name"])] = {
            "name": item["name"], "aliases": [item["abbreviation"]] if item.get("abbreviation") else [],
            "listedUrl": item.get("catalog_listed_url"), "catalogId": item["id"], "variants": [],
        }
    for family in FAMILIES:
        for file in sorted((root / family / "profiles").glob("*.json")):
            data = load(file)
            meta = data.get("journal") or {}
            name = data.get("formal_title") or meta.get("title") or next(
                (name for key, name in JOURNALS.items() if data["id"].startswith(key)), None)
            if not name and family == "computer-wiley" and " — " in data["name"]:
                name = data["name"].split(" — ")[0]
            if not isinstance(name, str) or not name:
                continue
            row = next((row for row in rows.values() if row.get("catalogId") == meta.get("catalog_id")
                        and meta.get("catalog_id")), None)
            if row is None and meta.get("publisher") == "ACM":
                row = rows.get(normalized("ACM " + name))
            row = row or rows.setdefault(normalized(name), {"name": name, "aliases": [], "variants": []})
            if any(variant["id"] == data["id"] for variant in row["variants"]):
                continue
            row["aliases"] = list(dict.fromkeys(row["aliases"] + data.get("aliases", [])))[:12]
            rules, sources, rejected = word_rules(data)
            coverage = "partial" if rules else ("otherFormat" if "otherFormat" in rejected else "unsupported")
            summary = "ManuWeave " + str(data.get("template", {}).get("source_version") or data.get("version", ""))
            source_url = data.get("template", {}).get("source_url") or next(
                (source.get("url") for source in data.get("sources", []) if source.get("url")), "")
            notes = [summary[:200], str(data.get("scope") or data["name"])[:200]]
            if source_url:
                notes.append(str(source_url)[:200])
            row["variants"].append({
                "schemaVersion": 1, "revision": 1, "id": data["id"], "name": row["name"][:56],
                "journal": row["name"], "variant": caption_variant(data), "category": "research",
                "origin": "manuweave", "coverage": coverage, "rules": rules, "sources": sources,
                "notes": notes,
            })
    return {"sourceVersion": catalog["version"], "journals": sorted(rows.values(), key=lambda row: row["name"].casefold())}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("manuweave", type=Path)
    parser.add_argument("--output", type=Path, default=Path("apps/docs/src/shared/word-journal-catalog.json"))
    args = parser.parse_args()
    data = importer(args.manuweave / "src/manuweave/data/templates")
    args.output.write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")) + "\n", encoding="utf-8")


if __name__ == "__main__":
    main()
