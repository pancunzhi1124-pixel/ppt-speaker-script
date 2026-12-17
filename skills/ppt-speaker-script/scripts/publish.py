"""Check a reviewed deck map against a completed script. Produce Word and offline HTML."""
import argparse
import json
import re
from html import escape
from pathlib import Path

CUE = re.compile(r"(【[^】]+】)")


def validate(base, draft):
    if not base["pages"] or len(base["pages"]) != len(draft["pages"]):
        raise ValueError("缺页或多页，请按原始顺序核对")
    if not draft["title"].strip() or base.get("sha256") != draft.get("sha256"):
        raise ValueError("缺标题或来源版本不一致")
    alerts = []
    for a, b in zip(base["pages"], draft["pages"]):
        n = a["page"]
        if n != b["page"] or a.get("hidden", False) != b.get("hidden", False):
            raise ValueError(f"第 {n} 页次序或隐藏状态改变")
        if not b["title"].strip() or not b["bridge"].strip():
            raise ValueError(f"第 {n} 页缺标题、转场或收尾")
        src, dst = a["steps"], b["steps"]
        if not src or [s["label"] for s in src] != [s["label"] for s in dst]:
            raise ValueError(f"第 {n} 页步骤数或按键顺序有误，单击视频请写在操作内")
        for j, (x, y) in enumerate(zip(src, dst)):
            loc = f'{n} 页 {x["label"]}'
            if x["screen"].strip() != y["screen"].strip():
                raise ValueError(loc + " 屏幕原文不一致，请先核对来源")
            if any(not y[k].strip() for k in ("action", "say")):
                raise ValueError(loc + " 缺操作或台词，停讲也请写明")
            if any(v in y["say"] for v in ("TODO", "此处填写", "省略后文", "同上页")):
                raise ValueError(loc + " 仍有占位文字")
            if "【" in CUE.sub("", y["say"]) or "】" in CUE.sub("", y["say"]):
                raise ValueError(loc + " 口播与动作括号不成对")
            voice = CUE.sub("", y["say"])
            for later in src[j+1:]:
                keyword = later["screen"].strip("。！？ \n")
                if 2 <= len(keyword) <= 14 and keyword in voice and keyword not in y["screen"]:
                    alerts.append(loc + " 核对是否提前说出后续屏幕词语 " + keyword)
            if re.search("播放|播视频|放录音|放视频|听音效", y["say"]+y["action"]) and not any(
                    r["status"] == "内嵌" and r["kind"] in ("video", "audio", "media", "audioFile")
                    for r in a.get("media", [])):
                alerts.append(loc + " 未检出内嵌音视频，核实外链、另播或后期插入")
    return list(dict.fromkeys(alerts))


def duration(p, rate):
    content = "".join(s["say"] for s in p["steps"]) + p["bridge"]
    words = len(re.findall(r"[\u3400-\u9fff]|[A-Za-z0-9]+", CUE.sub("", content)))
    pause = sum(float(v) for v in re.findall(r"【停\s*([0-9]+(?:\.[0-9]+)?)\s*秒】", content))
    return round(words * 60 / rate + pause)


def stamp(total):
    return f"{total//60:02d}分{total%60:02d}秒"


def heading(p, rate):
    n = len(p["steps"])-1
    hidden = "（隐藏页）" if p.get("hidden") else ""
    return f'第 {p["page"]} 页{hidden}　{p["title"]}　·　按 {n} 次　约 {stamp(duration(p, rate))}'


def intro(d, rate):
    pages = [p for p in d["pages"] if not p.get("hidden")]
    total = sum(duration(p, rate) for p in pages)
    return (f'共 {len(d["pages"])} 页，常规放映 {len(pages)} 页。按每分钟约 {rate} 字估算，'
            f'主讲约 {stamp(total)}，含标注的停顿，另计媒体、选讲和现场互动。'
            '进页先不按键。每个“按”只推进一次，等画面停稳。只读台词，方括号里的动作不念。')


def word(d, rate, path):
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.oxml.ns import qn

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(1.8)
    sec.top_margin = sec.bottom_margin = Cm(1.7)

    def line(parts, together=False, space=6):
        par = doc.add_paragraph()
        fmt = par.paragraph_format
        fmt.space_after = Pt(space)
        fmt.line_spacing = 1.17
        fmt.keep_together = True
        fmt.keep_with_next = together
        for text, size, color, bold in parts:
            run = par.add_run(text)
            run.font.name = "Calibri"
            run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "微软雅黑")
            run.font.color.rgb = RGBColor.from_string(color)
            run.font.size, run.bold = Pt(size), bold
        return par

    ink, teal, red, grey, brown = "142D42", "06665E", "A43725", "47596A", "804A21"

    def speak(text, size=13):
        return [(s, size-1, red, True) if s.startswith("【") else (s, size, ink, False)
                for s in CUE.split(text) if s]

    line([(d["title"], 22, ink, True)])
    line([(intro(d, rate), 12, teal, True)])
    for section in d.get("prep", []):
        line([(section, 12, ink, False)])
    for page in d["pages"]:
        h = line([(heading(page, rate), 15, teal, True)], True)
        h.paragraph_format.page_break_before = True
        dense = len(page["steps"]) >= 6 or sum(len(s["say"]) for s in page["steps"])>360
        for s in page["steps"]:
            head = [(s["label"]+"　", 12, teal, True),
                  (s["screen"] or "画面变化", 11, brown, True)]
            action = [("〔"+s["action"]+"〕", 10 if dense else 11, grey, False)]
            if dense:
                line(head + action, True, 1)
            else:
                line(head, True, 2)
                line(action, True, 2)
            line(speak(s["say"], 12 if dense else 13), s is page["steps"][-1], 5 if dense else 8)
        if page.get("extra"):
            line([("选讲或备课　", 11, red, True)]+speak(page["extra"], 11), True)
        line([("收尾　" if page is d["pages"][-1] else "过渡　", 11, teal, True)]+speak(page["bridge"]))
    doc.save(str(path))


def html(d, rate, path):
    def voice(s):
        return "".join("<strong>"+escape(t)+"</strong>" if t.startswith("【") else escape(t)
                       for t in CUE.split(s))
    cards = []
    visible = [p for p in d["pages"] if not p.get("hidden")] or d["pages"]
    for p in visible:
        for j, s in enumerate(p["steps"]):
            tail = ""
            if j == len(p["steps"])-1:
                if p.get("extra"):
                    tail += '<details><summary>选讲或备课</summary>'+voice(p["extra"])+'</details>'
                tail += '<footer>'+("收尾" if p is visible[-1] else "过渡")+"　"+voice(p["bridge"])+'</footer>'
            cards.append(f"""<article data-n="{int(p['page'])}" hidden><header>{escape(heading(p,rate))}</header>
<h2>{escape(s['label'])}　{escape(s['screen'] or '画面变化')}</h2>
<aside>〔{escape(s['action'])}〕</aside><div>{voice(s['say'])}</div>{tail}</article>""")
    nav = "".join(f'<option value="{int(p["page"])}">{p["page"]}　{escape(p["title"])}</option>'
                  for p in visible)
    template = Path(__file__).with_name("reader.html").read_text(encoding="utf8")
    parts = dict(title=escape(d["title"]), cards="\n".join(cards), options=nav,
                 prep=escape("\n".join([intro(d, rate)]+d.get("prep", []))))
    path.write_text(re.sub(r"@@([a-z]+)@@", lambda m: parts[m.group(1)], template), encoding="utf8")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("source", type=Path)
    ap.add_argument("script", type=Path)
    ap.add_argument("output", type=Path)
    ap.add_argument("--rate", type=int, default=195)
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args()
    base, draft = [json.loads(f.read_text(encoding="utf-8-sig")) for f in (args.source, args.script)]
    if args.rate <= 0:
        ap.error("语速必须为正")
    issues = validate(base, draft)
    for issue in issues:
        print("复核", issue)
    print("通过结构检查，页数", len(draft["pages"]), "需人工核对", len(issues))
    if not args.check:
        args.output.mkdir(parents=True, exist_ok=True)
        doc, reader = args.output / "逐屏讲解稿.docx", args.output / "离线提词器.html"
        if doc.exists() or reader.exists():
            ap.error("目标目录已有成品，请另选版本目录")
        word(draft, args.rate, doc)
        html(draft, args.rate, reader)
