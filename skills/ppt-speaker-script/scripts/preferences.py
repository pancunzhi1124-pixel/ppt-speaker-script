"""Personal rules. Read/preview do not write. One confirmed change per invocation."""
import argparse
import hashlib
import json
import os
import sys
import tempfile
from pathlib import Path


def location():
    home = Path(os.getenv("CODEX_HOME") or Path.home() / ".codex")
    return home / "personal" / "ppt-speaker-script" / "rules.json"


def read(path):
    if not path.exists():
        return {"version": 1, "revision": 0, "rules": []}
    obj = json.loads(path.read_text(encoding="utf-8"))
    rows = obj["rules"]
    if (obj["version"] != 1 or type(obj["revision"]) is not int
            or not isinstance(rows, list) or len({r["id"] for r in rows}) != len(rows)
            or any(not all(isinstance(r[k], str) and r[k].strip()
                           for k in ("id", "scope", "text")) for r in rows)):
        raise ValueError("偏好格式有误，请保留原件，先修复再继续。")
    return obj


def plan(state, op, key=None, scope=None, text=None):
    rows = state["rules"]
    old = next((r for r in rows if r["id"] == key), None)
    if op not in ("add", "edit", "delete"):
        raise ValueError("未知操作")
    if op == "add":
        if key is not None:
            raise ValueError("新增由系统分配编号")
        key = "P%04d" % (state["revision"] + 1)
    elif not old:
        raise ValueError("找不到指定偏好")
    new = None
    if op == "delete":
        if text is not None or scope is not None:
            raise ValueError("删除只能指定编号")
    else:
        if not (scope and scope.strip() and text and text.strip()):
            raise ValueError("需要明确范围和完整规则")
        if any("\n" in s or "\r" in s for s in (text, scope)):
            raise ValueError("一次只处理一条单行规则")
        new = dict(id=key, scope=scope.strip(), text=text.strip())
        if any(r["scope"] == new["scope"] and r["text"] == new["text"] for r in rows):
            raise ValueError("规则已存在或未改变")
    diff = {"op": op, "before": old, "after": new}
    code = hashlib.sha256(json.dumps([state, diff], sort_keys=True,
                                     ensure_ascii=False).encode()).hexdigest()[:16]
    return diff, code


def apply_change(path, args, confirmation):
    # A digest binds the reviewed change to its base revision. It is not user consent.
    if confirmation != plan(read(path), **args)[1]:
        raise ValueError("确认码不匹配或规则已改变，请重新展示并询问。")
    path.parent.mkdir(parents=True, exist_ok=True)
    lock = path.with_suffix(".lock")
    lock.open("x").close()
    tmp = None
    try:
        state = read(path)
        diff, code = plan(state, **args)
        if code != confirmation:
            raise ValueError("版本已改变，请重新询问。")
        if diff["before"]:
            state["rules"].remove(diff["before"])
        if diff["after"]:
            state["rules"].append(diff["after"])
        state["revision"] += 1
        with tempfile.NamedTemporaryFile(dir=path.parent, mode="w", encoding="utf8",
                                         delete=False) as f:
            tmp = Path(f.name)
            json.dump(state, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(f.name, path)
    finally:
        lock.unlink(missing_ok=True)
        if tmp is not None:
            tmp.unlink(missing_ok=True)
    return state


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("action", choices=["list", "preview", "apply"])
    p.add_argument("op", nargs="?", choices=["add", "edit", "delete"])
    p.add_argument("--id", dest="key")
    p.add_argument("--scope")
    p.add_argument("--text")
    p.add_argument("--confirmed-by-user", dest="confirmation")
    a = vars(p.parse_args())
    action, code = a.pop("action"), a.pop("confirmation")
    path = location()
    if action == "list" and not any(a.values()) and code is None:
        result = read(path)
    elif action == "preview" and not code:
        diff, digest = plan(read(path), **a)
        result = {"proposal": diff, "digest": digest, "written": False}
    elif action == "apply" and code:
        result = apply_change(path, a, code)
    else:
        p.error("请先 preview，逐条询问本人同意后才可 apply --confirmed-by-user 确认码")
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    try:
        main()
    except (ValueError, KeyError, OSError, TypeError) as exc:
        sys.exit(str(exc))
