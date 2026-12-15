"""Search local slide examples and supporting assets without opening Office or using the network."""
import argparse
import hashlib
import json
import os
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path
from zipfile import BadZipFile, ZipFile

BASE = Path(__file__).resolve().parents[1] / "local-materials"
HINTS = {
    "01": ["挑战杯", "创赛", "大创", "技术创新", "核心技术"],
    "02": ["商业模式", "市场分析", "财务预测", "盈利模式"],
    "03": ["融资", "市场规模", "营收", "投资回报"],
    "04": ["答辩", "研究方法", "实践成果", "发展历程"],
    "05": ["课堂", "教学", "课件", "互动", "提问"],
}
# Preserve short design cues in conversational briefs ("帮我做职业生涯规划大赛答辩").
# Include a cue only when the user mentions it, never as a default for a direction.
CUES = set().union(*HINTS.values(), {
    "职业生涯规划", "职业规划", "生涯规划", "成长赛道", "项目背景", "解决方案",
    "竞品分析", "项目痛点", "团队介绍", "时间轴", "封面", "结尾", "轮播", "图文",
    "红金", "科技风", "农业", "芯片", "焊接", "机器人", "非遗", "课堂教学",
})


def inspect_deck(path, previews):
    with ZipFile(path) as z:
        rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
        targets = {r.get("Id"): r.get("Target") for r in rels
                   if r.get("Type", "").endswith("/slide") and r.get("TargetMode") != "External"}
        root = ET.fromstring(z.read("ppt/presentation.xml"))
        slides = []
        for ref in root.findall("./{*}sldIdLst/{*}sldId"):
            rid = next(v for k, v in ref.attrib.items() if k.endswith("}id"))
            part = posixpath.normpath(posixpath.join("ppt", targets[rid])).lstrip("/")
            page = ET.fromstring(z.read(part))
            text = " ".join(t.text.strip() for t in page.iterfind(".//{*}t") if t.text and t.text.strip())
            slides.append({"sample": text[:220], "pictures": len(page.findall(".//{*}pic")),
                           "timing": page.find("{*}timing") is not None,
                           "transition": page.find(".//{*}transition") is not None})
        result = {"slides": slides}
        thumb = "docProps/thumbnail.jpeg"
        if previews and thumb in z.namelist() and z.getinfo(thumb).file_size < 8_000_000:
            data = z.read(thumb)
            if data.startswith(b"\xff\xd8"):
                dest = previews / (hashlib.sha256(data).hexdigest() + ".jpg")
                if not dest.exists():
                    dest.write_bytes(data)
                result["thumbnail"] = dest.name
        return result


def catalog(root, cache=None):
    """The library is read-only. Only an explicit rebuild writes the private cache."""
    if not root.is_dir():
        raise FileNotFoundError(f"本地素材库不可用：{root}")
    items = []
    previews = cache / "previews" if cache else None
    if previews:
        previews.mkdir(parents=True, exist_ok=True)
    for p in sorted(root.rglob("*")):
        if not p.is_file() or p.name.startswith("~$") or not p.resolve().is_relative_to(root.resolve()):
            continue
        item = {"path": p.relative_to(root).as_posix(), "ext": p.suffix.lower(), "size": p.stat().st_size}
        if item["ext"] == ".pptx":
            try:
                item.update(inspect_deck(p, previews))
            except (BadZipFile, KeyError, ET.ParseError, OSError, RuntimeError, StopIteration) as exc:
                item["error"] = str(exc)
        items.append(item)
    return items


def search(items, terms, direction=None, kind="pptx", limit=5):
    def normalize(s):
        return re.sub(r"\s+", "", s).casefold()

    words = {normalize(t) for t in terms if isinstance(t, str) and t.strip()}
    words.update({cue for cue in CUES if any(cue in term for term in words)})
    hints = set(HINTS.get(direction, [])) - words
    hits = []
    for item in items:
        if (kind != "all" and item["ext"] != "." + kind) or "error" in item:
            continue
        path = Path(item["path"])
        name = normalize(path.stem)
        folder = normalize(str(path.parent))
        slides = item.get("slides", [])
        def score(text):
            return sum(8 for t in words if t in text) + sum(1 for t in hints if t in text)
        usable = [(n, s) for n, s in enumerate(slides, 1)
                  if not re.search("视频教程|修改方法|当多个图文重叠|模板修改注意事项", s["sample"][:36])]
        ranked = sorted(((score(normalize(s["sample"])), n) for n, s in usable),
                        key=lambda pair: -pair[0])
        best = ranked[0][0] if ranked else 0
        weight = 3 * score(name) + score(folder) + best
        if not weight and (words or hints):
            continue
        # Distinguish matches to the actual brief from generic direction examples.
        matches = sorted(t for t in words if t in name or t in folder or
                         any(t in normalize(s["sample"]) for _, s in usable))
        hit = {"path": item["path"], "matched_terms": matches}
        if slides:
            hit["pages"] = len(slides)
            pages = [n for val, n in ranked if val][:3]
            if not usable:
                continue
            if not pages:
                pages.append(usable[0][0])
            remaining = [(n, s) for n, s in usable if n not in pages]
            if len(pages) < 2 and remaining:
                pages.append(max(remaining, key=lambda pair: pair[1]["pictures"])[0])
            hit["inspect_pages"] = pages
            hit["page_features"] = [
                {"page": n, **{key: slides[n - 1][key] for key in ("pictures", "timing", "transition")}}
                for n in pages
            ]
            if item.get("thumbnail"):
                hit["cover"] = "previews/" + item["thumbnail"]
        hits.append(((bool(matches), weight), hit))
    return [row for _, row in sorted(hits, key=lambda pair: pair[0], reverse=True)[:limit]]


def lookup(terms, direction=None, kind="pptx", limit=5, rebuild=False):
    root = Path(os.environ.get("PPT_MATERIALS_DIR") or BASE / "精选PPT").resolve()
    index = BASE / "index.json"
    if not root.is_dir():
        return {"status": "unavailable", "candidates": []}
    saved = {}
    if not rebuild and index.is_file():
        try:
            saved = json.loads(index.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            pass
    if saved.get("root") == str(root) and saved.get("version") == 1:
        items = [i for i in saved["items"] if (root / i["path"]).is_file()]
    else:
        items = catalog(root, BASE if rebuild else None)
        if rebuild:
            tmp = index.with_suffix(".tmp")
            tmp.write_text(json.dumps({"version": 1, "root": str(root), "items": items},
                                      ensure_ascii=False, indent=2), encoding="utf-8")
            tmp.replace(index)
    hits = search(items, terms, direction, kind, limit)
    for hit in hits:
        hit["file_path"] = str(root / hit["path"])
        if "cover" in hit and (BASE / hit["cover"]).is_file():
            hit["preview_path"] = str(BASE / hit["cover"])
    return {"status": "candidates_only" if hits else "no_match", "root": str(root),
            "files": len(items), "pages": sum(len(i.get("slides", [])) for i in items),
            "covers": sum("thumbnail" in i for i in items),
            "formats": dict(Counter(i["ext"] for i in items)),
            "errors": [i for i in items if "error" in i], "candidates": hits}


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("terms", nargs="*")
    parser.add_argument("--type", choices=HINTS)
    parser.add_argument("--kind", default="pptx", help="pptx, jpg, ttf, pdf, mp4, all ...")
    parser.add_argument("--limit", type=int, default=5)
    parser.add_argument("--rebuild", action="store_true", help="刷新私有索引和内嵌封面预览")
    args = parser.parse_args()
    print(json.dumps(lookup(args.terms, args.type, args.kind, args.limit, args.rebuild),
                     ensure_ascii=False, indent=2))
