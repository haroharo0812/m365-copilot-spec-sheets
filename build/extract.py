# -*- coding: utf-8 -*-
"""HTML 成果物から Word 生成用の中間 JSON を抽出する。

使い方:  python build/extract.py
出力  :  build/content/<name>.json
"""
import json
import os
import re
import sys
from html.parser import HTMLParser

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, "build", "content")

VOID = {"br", "img", "meta", "link", "input", "hr", "col", "source"}
SKIP_TAGS = {"nav", "footer", "script", "style", "head"}
SKIP_CLASS = {"docmeta", "toc", "cards", "filter"}


class TreeBuilder(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.root = {"tag": "#root", "attrs": {}, "children": []}
        self.stack = [self.root]

    def handle_starttag(self, tag, attrs):
        node = {"tag": tag, "attrs": dict(attrs), "children": []}
        self.stack[-1]["children"].append(node)
        if tag not in VOID:
            self.stack.append(node)

    def handle_startendtag(self, tag, attrs):
        self.stack[-1]["children"].append({"tag": tag, "attrs": dict(attrs), "children": []})

    def handle_endtag(self, tag):
        if tag in VOID:
            return
        for i in range(len(self.stack) - 1, 0, -1):
            if self.stack[i]["tag"] == tag:
                del self.stack[i:]
                return

    def handle_data(self, data):
        self.stack[-1]["children"].append({"tag": "#text", "text": data})


def classes(node):
    return set((node.get("attrs", {}).get("class") or "").split())


def norm(s):
    return re.sub(r"\s+", " ", s)


def runs_of(node, inherit=None, skip_lists=False):
    """インライン要素を run の配列に変換する。"""
    inherit = inherit or {"b": False, "code": False, "href": None}
    out = []
    for ch in node.get("children", []):
        t = ch.get("tag")
        if t == "#text":
            txt = norm(ch.get("text", ""))
            if txt:
                out.append({"t": txt, **inherit})
            continue
        if skip_lists and t in ("ul", "ol"):
            continue
        if t == "br":
            out.append({"t": "", "br": True, **inherit})
            continue
        nxt = dict(inherit)
        if t in ("strong", "b", "th"):
            nxt["b"] = True
        if t == "code":
            nxt["code"] = True
        if t == "a":
            nxt["href"] = ch["attrs"].get("href")
        if t == "span" and "tag" in classes(ch):
            inner = "".join(r["t"] for r in runs_of(ch, nxt))
            if inner:
                out.append({"t": "［%s］" % inner.strip(), **{**nxt, "b": True}})
            continue
        out.extend(runs_of(ch, nxt, skip_lists))
    # 連続する空白の整理
    merged = []
    for r in out:
        if merged and not r.get("br") and not merged[-1].get("br") \
           and merged[-1].get("b") == r.get("b") and merged[-1].get("code") == r.get("code") \
           and merged[-1].get("href") == r.get("href"):
            merged[-1]["t"] += r["t"]
        else:
            merged.append(dict(r))
    while merged and merged[0]["t"].strip() == "" and not merged[0].get("br"):
        merged.pop(0)
    while merged and merged[-1]["t"].strip() == "" and not merged[-1].get("br"):
        merged.pop()
    if merged:
        merged[0]["t"] = merged[0]["t"].lstrip()
        merged[-1]["t"] = merged[-1]["t"].rstrip()
    return [r for r in merged if r["t"] != "" or r.get("br")]


def px_width(node):
    st = node.get("attrs", {}).get("style") or ""
    m = re.search(r"width\s*:\s*(\d+)px", st)
    return int(m.group(1)) if m else None


def cells_of(tr):
    cells = []
    row_grp = "grp" in classes(tr)
    for c in tr.get("children", []):
        if c.get("tag") not in ("td", "th"):
            continue
        cells.append({
            "runs": runs_of(c),
            "head": c.get("tag") == "th",
            "colspan": int(c.get("attrs", {}).get("colspan", 1) or 1),
            "num": "num" in classes(c),
            "mono": bool(classes(c) & {"id", "src"}),
            "grp": row_grp or "grp" in classes(c),
        })
    return cells


def table_of(node):
    head, body = [], []
    widths = []

    def walk_rows(n, into):
        for ch in n.get("children", []):
            if ch.get("tag") == "tr":
                into.append(cells_of(ch))
            elif ch.get("tag") in ("thead", "tbody", "tfoot"):
                walk_rows(ch, head if ch["tag"] == "thead" else body)

    for ch in node.get("children", []):
        if ch.get("tag") == "thead":
            walk_rows(ch, head)
        elif ch.get("tag") in ("tbody", "tfoot"):
            walk_rows(ch, body)
        elif ch.get("tag") == "tr":
            body.append(cells_of(ch))

    ref = None
    for ch in node.get("children", []):
        if ch.get("tag") == "thead":
            for tr in ch.get("children", []):
                if tr.get("tag") == "tr":
                    ref = tr
                    break
        if ref:
            break
    if ref is None:
        for ch in node.get("children", []):
            if ch.get("tag") in ("tbody",):
                for tr in ch.get("children", []):
                    if tr.get("tag") == "tr":
                        ref = tr
                        break
            if ref:
                break
    if ref is not None:
        for c in ref.get("children", []):
            if c.get("tag") in ("td", "th"):
                widths.append(px_width(c))
    return {"type": "table", "head": head, "rows": body, "widths": widths}


def list_items(node):
    items = []
    for li in node.get("children", []):
        if li.get("tag") != "li":
            continue
        subs = []
        for sub in li.get("children", []):
            if sub.get("tag") in ("ul", "ol"):
                subs.extend(list_items(sub))
        items.append({"runs": runs_of(li, skip_lists=True), "subs": [s["runs"] for s in subs]})
    return items


def blocks_from(node):
    out = []
    for ch in node.get("children", []):
        t = ch.get("tag")
        if t in ("#text",):
            continue
        if t in SKIP_TAGS:
            continue
        cls = classes(ch)
        if cls & SKIP_CLASS:
            continue
        if t in ("h1", "h2", "h3", "h4"):
            out.append({"type": t, "runs": runs_of(ch), "id": ch["attrs"].get("id")})
        elif t == "p":
            out.append({"type": "p", "cls": sorted(cls), "runs": runs_of(ch)})
        elif t in ("ul", "ol"):
            out.append({"type": t, "items": list_items(ch)})
        elif t == "table":
            out.append(table_of(ch))
        elif t in ("div", "section", "body", "html"):
            if "tbl-wrap" in cls:
                for c in ch.get("children", []):
                    if c.get("tag") == "table":
                        out.append(table_of(c))
            elif cls & {"note", "warn"}:
                out.append({"type": "box",
                            "kind": "warn" if "warn" in cls else "note",
                            "blocks": blocks_from(ch)})
            else:
                out.extend(blocks_from(ch))
    return out


def extract(path):
    with open(path, encoding="utf-8") as f:
        html = f.read()
    tb = TreeBuilder()
    tb.feed(html)
    return blocks_from(tb.root)


def main():
    os.makedirs(OUT, exist_ok=True)
    targets = ["01_technical_spec", "03_source_list", "04_release_plan", "02_parameter_sheet"]
    for name in targets:
        src = os.path.join(BASE, name + ".html")
        blocks = extract(src)
        dst = os.path.join(OUT, name + ".json")
        with open(dst, "w", encoding="utf-8") as f:
            json.dump(blocks, f, ensure_ascii=False, indent=1)
        kinds = {}
        for b in blocks:
            kinds[b["type"]] = kinds.get(b["type"], 0) + 1
        print("%-22s blocks=%-4d %s" % (name, len(blocks), kinds))


if __name__ == "__main__":
    main()
