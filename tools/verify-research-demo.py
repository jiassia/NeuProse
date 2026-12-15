"""Verify the shipped offline research workspace in a checkout or unpacked installer."""

import argparse
import hashlib
import io
import json
import posixpath
import re
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile


FILES = {"Lab-Meeting-Demo.pptx", "lab-template.pptx", "paper.pdf", "experiment-results.xlsx",
         "manuscript-draft.docx", "LICENSE-DEMO.txt"}
PAPER_SHA = "ed60d4b71c36d650757c7adfe1d52afb5b6b125b7b747f74f79d5ad80e94c017"
NP = "{urn:neuprose:presentation:source-excerpts:1}"


def require(ok, message):
    if not ok:
        raise ValueError(message)


def related(archive, source):
    folder, name = posixpath.split(source)
    rels = posixpath.join(folder, "_rels", name + ".rels")
    if rels not in archive.namelist():
        return {}
    return {item.get("Id"): (item.get("Type").rsplit("/", 1)[-1],
                             posixpath.normpath(posixpath.join(folder, item.get("Target"))).lstrip("/"))
            for item in ET.fromstring(archive.read(rels)) if item.get("TargetMode") != "External"}


def audit(folder):
    entries = list(folder.iterdir())
    require({p.name for p in entries} == FILES, "Unexpected or missing files in demo")
    require(all(p.is_file() and not p.is_symlink() for p in entries), "Expected six regular files")
    total = sum(p.stat().st_size for p in entries)
    require(total <= 8_000_000, "Demo exceeds 8 MB")
    hashes = {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in entries}
    require(hashes["paper.pdf"] == PAPER_SHA, "Publisher PDF changed")
    with (ZipFile(folder / "Lab-Meeting-Demo.pptx") as deck, ZipFile(folder / "lab-template.pptx") as master,
          ZipFile(folder / "manuscript-draft.docx") as manuscript):
        ppt_files = set(deck.namelist())
        protected = [n for n in master.namelist() if not n.endswith("/") and
                     n.startswith(("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/"))]
        require(protected and all(n in ppt_files and deck.read(n) == master.read(n) for n in protected),
                "Lab master, layout or theme changed")
        source_images = {manuscript.read(n) for n in manuscript.namelist() if n.startswith("word/media/") and not n.endswith("/")}
        presentation = ET.fromstring(deck.read("ppt/presentation.xml"))
        links = related(deck, "ppt/presentation.xml")
        slides = [links[next(v for k, v in slide.attrib.items() if k.endswith("}id"))][1]
                  for slide in presentation.findall("./{*}sldIdLst/{*}sldId")]
        require(set(slides) == {n for n in ppt_files if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)},
                "Demo contains orphaned slides")
        require(6 <= len(slides) <= 8, "Expected 6–8 slides")
        anchors, images, equations, charts = {}, set(), 0, []
        for position, slide in enumerate(slides, start=1):
            xml = ET.fromstring(deck.read(slide))
            equations += len(xml.findall(".//{*}oMath"))
            rows = [row.get("research") for block in xml.iter(NP + "excerpts")
                    for row in json.loads(block.text or "[]") if row.get("research")]
            require(rows, slide + ": no exact source anchors")
            for row in rows:
                source = row["sourcePath"]
                require(source in hashes and hashes[source] == row.get("sha256") and bool(row.get("anchor")),
                        slide + ": unresolved or changed evidence: " + source)
            anchors[str(position)] = [r["sourcePath"] + " · " + r["anchor"] for r in rows]
            targets = list(related(deck, slide).values())
            notes = [n for kind, n in targets if kind == "notesSlide"]
            require(len(notes) == 1, slide + ": no speaker notes")
            script = "\n".join(n.text or "" for n in ET.fromstring(deck.read(notes[0])).findall(".//{*}t"))
            require(any(label in script for label in ("Question", "问题", "問題")) and
                    any(label in script for label in ("Answer", "回答")), slide + ": no defense Q&A in notes")
            for kind, path in targets:
                if kind == "image":
                    images.add(deck.read(path))
                if kind == "chart":
                    chart = ET.fromstring(deck.read(path))
                    external = chart.find(".//{*}externalData")
                    require(external is not None, path + ": no editable workbook")
                    rid = next(v for k, v in external.attrib.items() if k.endswith("}id"))
                    target_kind, workbook = related(deck, path)[rid]
                    require(target_kind == "package", path + ": missing workbook relationship")
                    with ZipFile(io.BytesIO(deck.read(workbook))) as book:
                        require("xl/workbook.xml" in book.namelist(), path + ": invalid embedded workbook")
                    charts.append(path)
        used = {reference.split(" · ")[0] for references in anchors.values() for reference in references}
        require({"paper.pdf", "experiment-results.xlsx", "manuscript-draft.docx"} <= used, "Missing source types")
        require(equations and charts and source_images & images, "Missing native formula, chart or unmodified Word picture")
        return {"bytes": total, "slides": len(slides), "nativeCharts": len(charts), "nativeEquations": equations,
                "unchangedTemplateParts": len(protected), "sources": anchors, "sha256": hashes}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workspace", type=Path)
    print(json.dumps(audit(parser.parse_args().workspace), ensure_ascii=False, indent=2))
