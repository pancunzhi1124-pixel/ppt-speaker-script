"""Read PPTX in presentation order and produce a local, source-bound speaker draft."""
import argparse
import hashlib
import json
import posixpath
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def rels(z, path):
    base, name = posixpath.split(path)
    key = posixpath.join(base, "_rels", name + ".rels")
    if key not in z.namelist():
        return {}
    result = {}
    for rel in ET.fromstring(z.read(key)):
        t = rel.get("Target")
        ext = rel.get("TargetMode") == "External"
        target = t if ext else posixpath.normpath(posixpath.join(base, t)).lstrip("/")
        result[rel.get("Id")] = (rel.get("Type").split("/")[-1], target, ext)
    return result


def texts(s):
    return "\n".join("".join(n.text or "" if n.tag == A+"t" else "\n"
                             for n in para.iter() if n.tag in (A+"t", A+"br")).strip()
                     for para in s.iter(A+"p")).strip()


def step(label):
    return dict(label=label, screen="", effects=[], action="", say="")


def slide(z, path, n):
    root = ET.fromstring(z.read(path))
    links = rels(z, path)
    objects, warnings, media = {}, [], []
    for obj in root.find(P+"cSld/"+P+"spTree").iter():
        if obj.tag not in [P+t for t in ("sp", "pic", "grpSp", "cxnSp", "graphicFrame")]:
            continue
        meta = obj.find("./*/"+P+"cNvPr")
        if meta is None:
            continue
        key = meta.get("id")
        kind = obj.tag.split("}")[-1]
        group = kind == "grpSp"
        hidden = meta.get("hidden") in ("1", "true")
        objects[key] = {"name": meta.get("name"), "kind": kind,
                        "text": "" if group else texts(obj), "hidden": hidden}
        if group:
            objects[key]["children"] = [e.get("id") for e in obj.iter(P+"cNvPr") if e is not meta]
            continue
        for e in obj.iter():
            tag = e.tag.split("}")[-1]
            if tag not in ("videoFile", "audioFile", "media", "hlinkClick", "wavAudioFile", "snd"):
                continue
            rid = e.get(R+"link") or e.get(R+"embed") or e.get(R+"id")
            if not rid:
                continue
            typ, target, ext = links.get(rid, (tag, "", False))
            state = "外链" if ext else "内嵌" if target and target in z.namelist() else "缺失"
            record = dict(id=key, kind=typ, status=state, target=target if not ext else "外部目标")
            if tag == "media" and any(m["id"] == key and m["target"] == record["target"] for m in media):
                continue
            media.append(record)
    if not any(o["text"] for o in objects.values()):
        warnings.append("无可提取文字，查看渲染图并人工校字")
    if any(o["kind"] == "pic" for o in objects.values()):
        warnings.append("检查图片中的艺术字、图示和画面变化")
    if root.find(".//"+P+"transition/"+P+"sndAc") is not None:
        warnings.append("切换含声音设置，核实播放条件")
    if root.find(".//"+P+"pRg") is not None or root.find(".//"+P+"charRg") is not None:
        warnings.append("检测到分段文字，逐次核对实际显示范围")
    if root.find(".//"+P+"transition[@advTm]") is not None:
        warnings.append("有定时换页，核准讲解时间")
    steps, entrances, triggers = [step("进页")], set(), []
    for seq in root.findall('.//'+P+'cTn[@nodeType="mainSeq"]/'+P+'childTnLst'):
        for g in seq:
            conds = g.findall("./"+P+"cTn/"+P+"stCondLst/"+P+"cond")
            manual = any(c.get("delay") == "indefinite" or c.get("evt") in ("onNext", "onClick")
                         for c in conds)
            if not conds:
                manual = bool(g.findall('.//*[@nodeType="clickEffect"]'))
                warnings.append("主序列触发条件不完整，请复核按键")
            if len(conds) > 1 or any(c.get("evt") not in (None, "onNext") for c in conds):
                warnings.append("复合触发条件，按键计数需试放核实")
            if manual:
                steps.append(step(f"按 {len(steps)}"))
            for effect in g.findall(".//*[@presetClass]"):
                kind = effect.get("presetClass")
                ids = list(dict.fromkeys(x.get("spid") for x in effect.iter(P+"spTgt")))
                for key in ids:
                    if key not in objects:
                        warnings.append("含未匹配对象 "+str(key))
                        continue
                    steps[-1]["effects"].append([kind, key])
                    if kind == "entr":
                        entrances.update([key, *objects[key].get("children", [])])
            if not steps[-1]["effects"]:
                warnings.append("出现无法自动解析的步骤，请查看放映")
    for seq in root.findall('.//'+P+'cTn[@nodeType="interactiveSeq"]'):
        triggers.append({"click": [e.get("spid") for e in seq.findall("./"+P+"stCondLst//"+P+"spTgt")],
                         "commands": [e.get("cmd") for e in seq.iter(P+"cmd")],
                         "targets": sorted(set(e.get("spid") for e in seq.iter(P+"spTgt")))})
    def visible(keys):
        return "　".join(objects[k]["text"] for k in dict.fromkeys(keys)
                         if k in objects and objects[k]["text"] and not objects[k]["hidden"])
    entry = [k for k in objects if k not in entrances]
    for j, s in enumerate(steps):
        keys = entry if j == 0 else []
        for kind, key in s["effects"]:
            if kind == "entr":
                keys.extend([key, *objects[key].get("children", [])])
        s["screen"] = visible(keys)
    notes = []
    for kind, target, ext in links.values():
        if kind == "notesSlide" and not ext and target in z.namelist():
            for sp in ET.fromstring(z.read(target)).iter(P+"sp"):
                ph = sp.find(".//"+P+"ph")
                if ph is None or ph.get("type") == "body":
                    notes.append(texts(sp))
    return dict(page=n, hidden=root.get("show") in ("0", "false"), title="",
                steps=steps, bridge="", extra="", media=media, triggers=triggers,
                notes="\n".join(notes), objects=objects, review=list(dict.fromkeys(warnings)))


def inspect(path):
    with path.open("rb") as f:
        sha = hashlib.file_digest(f, "sha256").hexdigest()
    with zipfile.ZipFile(path) as z:
        main = "ppt/presentation.xml"
        links = rels(z, main)
        order = ET.fromstring(z.read(main)).find(P+"sldIdLst")
        pages = [slide(z, links[e.get(R+"id")][1], i) for i, e in enumerate(order, 1)]
    return {"title": path.stem, "sha256": sha, "pages": pages}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    result = inspect(args.source)
    with args.output.open("x", encoding="utf8") as f:
        json.dump(result, f, indent=2, ensure_ascii=False)
    pages = result["pages"]
    print("页数", len(pages), "主序列按键估计", sum(len(p["steps"])-1 for p in pages),
          "含媒体或链接的页", [p["page"] for p in pages if p["media"]])
