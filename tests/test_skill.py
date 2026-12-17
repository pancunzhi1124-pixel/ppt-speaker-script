import copy
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import zipfile

SKILL = Path(__file__).resolve().parents[1] / "skills" / "ppt-speaker-script"
sys.path.insert(0, str(SKILL / "scripts"))
import inspect_deck
import preferences
import publish


class SkillTest(unittest.TestCase):
    def setUp(self):
        t = tempfile.TemporaryDirectory()
        self.addCleanup(t.cleanup)
        self.tmp = Path(t.name)
        self.draft = json.loads((SKILL / "references/writing.md").read_text(encoding="utf8")
                                .split("```json")[1].split(chr(96)*3)[0])

    def test_preview_and_missing_consent(self):
        env = dict(os.environ, CODEX_HOME=str(self.tmp), PYTHONUTF8="1")
        for cmd in ("preview", "apply"):
            result = subprocess.run([sys.executable, preferences.__file__, cmd, "add",
                                     "--scope", "课堂", "--text", "留三秒。"],
                                    env=env, capture_output=True)
            self.assertEqual(result.returncode == 0, cmd == "preview")
            self.assertEqual(list(self.tmp.iterdir()), [])

    def test_digest_is_bound_to_one_diff_and_revision(self):
        f = self.tmp / "rules.json"
        add = dict(op="add", scope="培训", text="保留练习时间")
        code = preferences.plan(preferences.read(f), **add)[1]
        with self.assertRaises(ValueError):
            preferences.apply_change(f, dict(add, text="另一条"), code)
        self.assertFalse(f.exists())
        state = preferences.apply_change(f, add, code)
        self.assertEqual(len(state["rules"]), 1)
        edit = dict(op="edit", key="P0001", scope="课堂", text="每次停三秒")
        delete = dict(op="delete", key="P0001")
        stale = preferences.plan(state, **delete)[1]
        state = preferences.apply_change(f, edit, preferences.plan(state, **edit)[1])
        with self.assertRaises(ValueError):
            preferences.apply_change(f, delete, stale)
        self.assertEqual(preferences.read(f)["rules"][0]["text"], edit["text"])
        state = preferences.apply_change(f, delete, preferences.plan(state, **delete)[1])
        self.assertEqual(state["rules"], [])
        self.assertNotIn(edit["text"], f.read_text(encoding="utf8"))

    def test_script_gaps(self):
        for what in ("skip", "repeat", "missing", "screen", "origin"):
            draft = copy.deepcopy(self.draft)
            steps = draft["pages"][0]["steps"]
            if what == "skip":
                steps.pop()
            if what == "repeat":
                steps.append(copy.deepcopy(steps[1]))
            if what == "missing":
                steps[0]["say"] = ""
            if what == "screen":
                steps[0]["screen"] = "另一行"
            if what == "origin":
                draft["sha256"] = "another"
            with self.assertRaises(ValueError):
                publish.validate(self.draft, draft)

    def test_alerts_and_exports(self):
        draft = copy.deepcopy(self.draft)
        draft["pages"][0]["steps"][0]["say"] += "杯底多了水。"
        self.assertGreater(len(publish.validate(self.draft, draft)), len(publish.validate(self.draft, self.draft)))
        draft["title"] = "<script>test</script>"
        page = self.tmp / "demo.html"
        publish.html(draft, 195, page)
        result = page.read_text(encoding="utf8")
        self.assertNotIn(draft["title"], result)
        self.assertEqual(result.count("<article "), 2)
        doc = self.tmp / "demo.docx"
        publish.word(draft, 195, doc)
        with zipfile.ZipFile(doc) as z:
            self.assertIn("杯底多了水", z.read("word/document.xml").decode())

    def test_slide_order_and_bundled_effects(self):
        p, a, r = [s[1:-1] for s in (inspect_deck.P, inspect_deck.A, inspect_deck.R)]
        deck = self.tmp / "synthetic.pptx"
        with zipfile.ZipFile(deck, "w") as z:
            z.writestr("ppt/presentation.xml", f'<p:presentation xmlns:p="{p}" xmlns:r="{r}"><p:sldIdLst><p:sldId r:id="b"/><p:sldId r:id="a"/></p:sldIdLst></p:presentation>')
            z.writestr("ppt/_rels/presentation.xml.rels", '<Relationships><Relationship Id="a" Type="slide" Target="slides/slide1.xml"/><Relationship Id="b" Type="slide" Target="slides/slide2.xml"/></Relationships>')
            for i in [1, 2]:
                shapes = "".join(f'<p:sp><p:nvSpPr><p:cNvPr id="{k}" name="obj"/></p:nvSpPr><p:txBody><a:p><a:r><a:t>{i}-{k}</a:t></a:r></a:p></p:txBody></p:sp>' for k in range(1, 4))
                eff = "".join(f'<p:par><p:cTn presetClass="entr"><p:spTgt spid="{k}"/></p:cTn></p:par>' for k in (2, 3))
                z.writestr(f"ppt/slides/slide{i}.xml", f'<p:sld xmlns:p="{p}" xmlns:a="{a}"><p:cSld><p:spTree>{shapes}</p:spTree></p:cSld><p:timing><p:cTn nodeType="mainSeq"><p:childTnLst><p:par><p:cTn><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>{eff}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:timing></p:sld>')
        data = inspect_deck.inspect(deck)
        self.assertEqual([s["screen"] for s in data["pages"][0]["steps"]], ["2-1", "2-2　2-3"])
        self.assertEqual(data["pages"][1]["steps"][0]["screen"], "1-1")


if __name__ == "__main__":
    unittest.main()
