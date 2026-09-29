# -*- coding: utf-8 -*-
"""Microsoft Copilot パラメータシート（Excel 版）ビルダー

入力: build/content/02_parameter_sheet.json, 03_source_list.json
出力: MC-PARAM-2026-01_Microsoft_Copilotパラメータシート_v1.0.xlsx
"""
import json
import os
import re

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CONTENT = os.path.join(BASE, "build", "content")
OUT = os.path.join(BASE, "MC-PARAM-2026-01_Microsoft_Copilotパラメータシート_v1.0.xlsx")

DOC_NO = "MC-PARAM-2026-01"
DOC_TITLE = "Microsoft Copilot（Microsoft 365 Copilot）パラメータシート"
VERSION = "1.0"
ISSUE_DATE = "2026-09-20"
SURVEY_DATE = "2026-09-19"

FONT = "Yu Gothic"
MONO = "Consolas"
ACCENT = "1F4E79"
ACCENT2 = "2B6CB0"
HEAD_FILL = PatternFill("solid", fgColor=ACCENT)
GRP_FILL = PatternFill("solid", fgColor="DCE6F1")
LBL_FILL = PatternFill("solid", fgColor="F0F4F8")
WARN_FILL = PatternFill("solid", fgColor="FFF6DC")
NA_FILL = PatternFill("solid", fgColor="FDECEC")
THIN = Side(style="thin", color="B9C6D4")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
TOP_WRAP = Alignment(vertical="top", wrap_text=True)
TOP_WRAP_C = Alignment(vertical="top", wrap_text=True, horizontal="center")
TOP_WRAP_R = Alignment(vertical="top", wrap_text=True, horizontal="right")


def load(name):
    with open(os.path.join(CONTENT, name + ".json"), encoding="utf-8") as f:
        return json.load(f)


def runs_text(runs):
    out = []
    for r in runs or []:
        if r.get("br"):
            out.append("\n")
        if r.get("t"):
            out.append(r["t"])
    return re.sub(r" *\n *", "\n", "".join(out)).strip()


def first_href(runs):
    for r in runs or []:
        if r.get("href"):
            return r["href"]
    return None


# ---------------------------------------------------------------- データ抽出
GROUPS = []          # [(code, name, declared_count)]
PARAMS = []          # [dict]

tbl = load("02_parameter_sheet")[0]
HEADERS = [runs_text(c["runs"]) for c in tbl["head"][0]]

cur_code, cur_name = None, None
for row in tbl["rows"]:
    if len(row) == 1 and row[0].get("colspan", 1) > 1:
        txt = runs_text(row[0]["runs"])
        m = re.match(r"^([A-Z]{3})\s*(.+?)（(\d+)\s*件）\s*$", txt)
        if m:
            cur_code, cur_name = m.group(1), m.group(2).strip()
            GROUPS.append((cur_code, cur_name, int(m.group(3))))
        continue
    if len(row) < 7:
        continue
    vals = [runs_text(c["runs"]) for c in row]
    PARAMS.append({
        "grp": cur_code or (vals[0].split("-")[0] if "-" in vals[0] else ""),
        "grp_name": cur_name or "",
        "id": vals[0], "name": vals[1], "default": vals[2],
        "range": vals[3], "unit": vals[4], "scope": vals[5], "src": vals[6],
    })

# 出典
SOURCES = []
for b in load("03_source_list"):
    if b["type"] != "table" or not b.get("head"):
        continue
    head = [runs_text(c["runs"]) for c in b["head"][0]]
    if not head or head[0] != "ID" or len(head) < 4:
        continue
    for row in b["rows"]:
        vals = [runs_text(c["runs"]) for c in row]
        url = first_href(row[3]["runs"]) if len(row) > 3 else None
        body = vals[3] if len(vals) > 3 else ""
        parts = body.split("\n", 1)
        SOURCES.append({
            "id": vals[0], "title": vals[1], "date": vals[2],
            "url": url or "", "ref": parts[1].strip() if len(parts) > 1 else "",
        })

print("groups=%d params=%d sources=%d" % (len(GROUPS), len(PARAMS), len(SOURCES)))

# ---------------------------------------------------------------- 共通処理
wb = Workbook()


def style_header(ws, row, ncols, height=30):
    ws.row_dimensions[row].height = height
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = Font(name=FONT, size=9, bold=True, color="FFFFFF")
        cell.fill = HEAD_FILL
        cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
        cell.border = BOX


def set_print(ws, paper=8, title_rows=None, landscape=True):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = paper           # 8 = A3, 9 = A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.page_margins.header = ws.page_margins.footer = 0.25
    if title_rows:
        ws.print_title_rows = title_rows
    ws.oddHeader.left.text = DOC_TITLE
    ws.oddHeader.left.size = 8
    ws.oddHeader.right.text = "%s  v%s" % (DOC_NO, VERSION)
    ws.oddHeader.right.size = 8
    ws.oddFooter.center.text = "&P / &N"
    ws.oddFooter.center.size = 8


# ---------------------------------------------------------------- 1. 表紙
ws = wb.active
ws.title = "表紙"
ws.sheet_view.showGridLines = False
for col, w in (("A", 2.5), ("B", 20), ("C", 16), ("D", 16), ("E", 74), ("F", 2.5)):
    ws.column_dimensions[col].width = w


def kv(row, key, value, key_bold=True):
    """B 列＝ラベル、C:E 結合＝値 の 2 段組を書く。"""
    k = ws.cell(row=row, column=2, value=key)
    k.font = Font(name=FONT, size=9, bold=key_bold, color=ACCENT)
    k.fill = LBL_FILL
    k.alignment = TOP_WRAP
    k.border = BOX
    ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=5)
    v = ws.cell(row=row, column=3, value=value)
    v.font = Font(name=FONT, size=9)
    v.alignment = TOP_WRAP
    for c in range(3, 6):
        ws.cell(row=row, column=c).border = BOX


def section(row, title):
    c = ws.cell(row=row, column=2, value=title)
    c.font = Font(name=FONT, size=11, bold=True, color=ACCENT)


ws["B2"] = "技術調査報告書 別冊"
ws["B2"].font = Font(name=FONT, size=11, bold=True, color=ACCENT)
ws["B4"] = DOC_TITLE
ws["B4"].font = Font(name=FONT, size=18, bold=True, color="16202C")
ws.merge_cells("B4:E4")
ws.row_dimensions[4].height = 30
ws["B5"] = "Microsoft Copilot Parameter Sheet"
ws["B5"].font = Font(name=FONT, size=10, color="55606D")
ws.merge_cells("B5:E5")

info = [
    ("文書番号", DOC_NO),
    ("文書名", DOC_TITLE),
    ("版数", VERSION),
    ("発行日", ISSUE_DATE),
    ("調査基準日", "%s（全出典を同日に参照）" % SURVEY_DATE),
    ("収録件数", "16 区分／%d パラメータ" % len(PARAMS)),
    ("関連文書", "MC-SPEC-2026-01 Microsoft Copilot 技術仕様書（Word 版：本編 22 章／別紙 A リリース計画／別紙 B 出典一覧表）"),
    ("出典", "Microsoft 公式ドキュメント %d 件（うち 53 件は本文を直接確認）" % len(SOURCES)),
    ("記載方針", "一次情報に基づき、公式に確認できない値は［未確認］と明示する。推定値は記載しない。"),
]
r = 7
for k, v in info:
    kv(r, k, v)
    r += 1

r += 1
section(r, "シート構成")
r += 1
sheets = [
    ("表紙", "文書情報・シート構成・凡例・改訂履歴"),
    ("区分一覧", "16 区分の件数（COUNTIF による自動集計）と収録内容"),
    ("パラメータ一覧", "全 %d パラメータ。オートフィルター／ウィンドウ枠固定つき" % len(PARAMS)),
    ("未確認一覧", "公式値を特定できなかったパラメータの抽出"),
    ("出典一覧", "%d 件の出典（URL はハイパーリンク）" % len(SOURCES)),
]
for name, desc in sheets:
    kv(r, name, desc)
    r += 1

r += 1
section(r, "凡例")
r += 1
legend = [
    ("既定値", "初期状態の値。「—」は既定という概念がないもの。"),
    ("設定可能範囲・上限", "変更できる範囲、または変更不可の固定上限。"),
    ("適用スコープ", "その値が評価される単位（テナント／ユーザー／エージェント／サイト／ポリシー等）。"),
    ("［変更不可］", "製品仕様として固定されている項目。"),
    ("［非サポート］", "機能として提供されない項目。該当行を淡赤で示す。"),
    ("［未確認］", "公式一次情報で値を特定できなかった項目。該当行を淡黄で示す。"),
    ("出典列", "別冊「出典一覧表」および本シート「出典一覧」の ID に対応する。"),
]
for k, v in legend:
    kv(r, k, v)
    r += 1

r += 1
section(r, "改訂履歴")
r += 1
for i, h in enumerate(["版数", "改訂日", "改訂者", "改訂内容"]):
    c = ws.cell(row=r, column=2 + i, value=h)
    c.font = Font(name=FONT, size=9, bold=True, color="FFFFFF")
    c.fill = HEAD_FILL
    c.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
    c.border = BOX
r += 1
rev_rows = [["1.0", ISSUE_DATE, "—", "初版発行。Microsoft 公式ドキュメント（参照日 %s）に基づき新規作成。" % SURVEY_DATE]]
for _ in range(3):
    rev_rows.append(["", "", "", ""])
for row_vals in rev_rows:
    for i, v in enumerate(row_vals):
        c = ws.cell(row=r, column=2 + i, value=v)
        c.font = Font(name=FONT, size=9)
        c.alignment = TOP_WRAP_C if i < 3 else TOP_WRAP
        c.border = BOX
    r += 1

r += 1
kv(r, "注記", ("本シートの値はすべて Microsoft 公式ドキュメント（参照日 %s）に基づく。"
               "数値・提供状況は変更されうるため、適用前に『出典一覧』シートの URL および "
               "Microsoft 365 管理センターの Message center で最新の記載を確認すること。" % SURVEY_DATE))
set_print(ws, paper=9, landscape=False)

# ---------------------------------------------------------------- 2. 区分一覧
ws = wb.create_sheet("区分一覧")
cols = [("区分", 9), ("対象", 34), ("件数", 8), ("主な収録内容", 96)]
CONTENTS = {
    "LIC": "3 階層の体験モデル、前提ライセンス全一覧、E7 の GA 日と構成、E3／E5／E7 の機能差、Copilot Chat の対象ライセンス",
    "ARC": "サービス境界、プロンプト処理、対話データの保存と削除、セマンティックインデックスの対象・更新頻度・保存場所・除外手順",
    "MDL": "モデルの 3 分類、モデルセレクター、Anthropic の地域別既定、Data Retention モデルの保持期間、監査ログへの記録",
    "REQ": "必須／推奨要件、メールボックス要件、OS・ブラウザー、Teams Phone、プライバシー設定の影響",
    "NET": "WSS 必須ドメイン、ワイルドカード部分許可の非サポート、Copilot アプリの全エンドポイント、配信最適化ポート",
    "APP": "アプリ別機能、Teams 会議ポリシーの 4 値と文字起こしの組み合わせ、ファイル数・サイズ上限、対応形式",
    "CHT": "Web 検索ポリシーの 3 択、生成検索クエリの扱い、Pages／Notebooks の保存構造と上限、Cowork のスキル数",
    "AGT": "マニフェスト v1.8 の全上限値、ケイパビリティ別制約、ナレッジソース別ライセンス要否、Agent Builder の上限",
    "CON": "同期型・セルフサーブ・フェデレーテッドの比較、MCP、ACL、管理の委任",
    "CST": "RPM／RPH クォータ、ナレッジソース 500、指示 8,000 文字、SharePoint／OneDrive／Dataverse の上限",
    "ADM": "管理センター 4 タブの全設定と既定値、Agent 設定、Frontier、Cloud Policy と反映遅延",
    "BIL": "従量課金の 2 系統、Auto-apply new services、課金ポリシー、Copilot Studio メーターの単価",
    "SEC": "EDP の適用範囲と除外、有害コンテンツ対策、DLP の条件・アクション・反映時間、RCD と RSS",
    "CMP": "監査ログの属性と AppHost、保持の内部処理と所要日数、eDiscovery、規制・認証",
    "RPT": "使用状況レポートの遅延・定義・計上差、Copilot Dashboard のライセンス別機能とプライバシーしきい値",
    "GOV": "GCC／GCC High／DoD の機能別提供可否、データレジデンシー、LLM 呼び出しのルーティング",
}
ws["A1"] = "パラメータ区分一覧"
ws["A1"].font = Font(name=FONT, size=13, bold=True, color=ACCENT)
ws["A2"] = "「件数」は『パラメータ一覧』シートを COUNTIF で集計している（行を追加・削除すると自動で更新される）。"
ws["A2"].font = Font(name=FONT, size=9, color="55606D")
for i, (h, w) in enumerate(cols, start=1):
    ws.cell(row=4, column=i, value=h)
    ws.column_dimensions[get_column_letter(i)].width = w
style_header(ws, 4, len(cols))
r = 5
for code, name, _declared in GROUPS:
    ws.cell(row=r, column=1, value=code).font = Font(name=MONO, size=9, bold=True, color=ACCENT)
    ws.cell(row=r, column=2, value=name).font = Font(name=FONT, size=9)
    ws.cell(row=r, column=3, value='=COUNTIF(パラメータ一覧!$A:$A,$A%d)' % r).font = Font(name=FONT, size=9)
    ws.cell(row=r, column=4, value=CONTENTS.get(code, "")).font = Font(name=FONT, size=9)
    for c in range(1, 5):
        ws.cell(row=r, column=c).border = BOX
        ws.cell(row=r, column=c).alignment = TOP_WRAP_C if c in (1, 3) else TOP_WRAP
    r += 1
ws.cell(row=r, column=2, value="合計").font = Font(name=FONT, size=9, bold=True)
ws.cell(row=r, column=3, value="=SUM(C5:C%d)" % (r - 1)).font = Font(name=FONT, size=9, bold=True)
for c in range(1, 5):
    ws.cell(row=r, column=c).border = BOX
    ws.cell(row=r, column=c).fill = LBL_FILL
    ws.cell(row=r, column=c).alignment = TOP_WRAP_C if c in (1, 3) else TOP_WRAP
ws.freeze_panes = "A5"
set_print(ws, paper=9, title_rows="4:4")

# ---------------------------------------------------------------- 3. パラメータ一覧
ws = wb.create_sheet("パラメータ一覧")
PCOLS = [("区分", 7), ("区分名", 22), ("ID", 11), ("パラメータ", 34),
         ("既定値", 22), ("設定可能範囲・上限", 74), ("単位", 9),
         ("適用スコープ", 13), ("出典", 11)]
ws["A1"] = "Microsoft Copilot パラメータ一覧（%d 件）" % len(PARAMS)
ws["A1"].font = Font(name=FONT, size=13, bold=True, color=ACCENT)
ws["A2"] = ("凡例：［変更不可］＝製品仕様として固定／［非サポート］＝機能として提供されない（淡赤）／"
            "［未確認］＝公式一次情報で値を特定できなかった（淡黄）。出典 ID は『出典一覧』シートに対応。")
ws["A2"].font = Font(name=FONT, size=9, color="55606D")
for i, (h, w) in enumerate(PCOLS, start=1):
    ws.cell(row=4, column=i, value=h)
    ws.column_dimensions[get_column_letter(i)].width = w
style_header(ws, 4, len(PCOLS))

r = 5
for p in PARAMS:
    vals = [p["grp"], p["grp_name"], p["id"], p["name"], p["default"],
            p["range"], p["unit"], p["scope"], p["src"]]
    blob = p["range"] + p["default"]
    fill = WARN_FILL if "未確認" in blob else (NA_FILL if "非サポート" in blob else None)
    for i, v in enumerate(vals, start=1):
        c = ws.cell(row=r, column=i, value=v)
        mono = i in (1, 3, 9)
        c.font = Font(name=MONO if mono else FONT, size=9,
                      bold=(i == 3), color=ACCENT if i in (1, 3) else "16202C")
        c.alignment = TOP_WRAP_C if i in (1, 7, 9) else TOP_WRAP
        c.border = BOX
        if fill:
            c.fill = fill
    r += 1
last = r - 1
ws.auto_filter.ref = "A4:%s%d" % (get_column_letter(len(PCOLS)), last)
ws.freeze_panes = "D5"
set_print(ws, paper=8, title_rows="4:4")

# ---------------------------------------------------------------- 4. 未確認一覧
ws = wb.create_sheet("未確認一覧")
ws["A1"] = "公式一次情報で値を特定できなかったパラメータ"
ws["A1"].font = Font(name=FONT, size=13, bold=True, color=ACCENT)
ws["A2"] = "設計値として用いる場合は、必ず『出典一覧』の URL で再確認すること。推定値は記載していない。"
ws["A2"].font = Font(name=FONT, size=9, color="55606D")
UCOLS = [("区分", 7), ("ID", 11), ("パラメータ", 38), ("公式記載の状況", 96), ("出典", 11)]
for i, (h, w) in enumerate(UCOLS, start=1):
    ws.cell(row=4, column=i, value=h)
    ws.column_dimensions[get_column_letter(i)].width = w
style_header(ws, 4, len(UCOLS))
r = 5
un = [p for p in PARAMS if "未確認" in (p["range"] + p["default"])]
for p in un:
    for i, v in enumerate([p["grp"], p["id"], p["name"], p["range"], p["src"]], start=1):
        c = ws.cell(row=r, column=i, value=v)
        c.font = Font(name=MONO if i in (1, 2, 5) else FONT, size=9,
                      bold=(i == 2), color=ACCENT if i in (1, 2) else "16202C")
        c.alignment = TOP_WRAP_C if i in (1, 5) else TOP_WRAP
        c.border = BOX
        c.fill = WARN_FILL
    r += 1
ws.freeze_panes = "A5"
set_print(ws, paper=9, title_rows="4:4")

# ---------------------------------------------------------------- 5. 出典一覧
ws = wb.create_sheet("出典一覧")
ws["A1"] = "出典一覧（%d 件）" % len(SOURCES)
ws["A1"].font = Font(name=FONT, size=13, bold=True, color=ACCENT)
ws["A2"] = "すべて Microsoft 公式ドキュメント。参照日は %s。S-53／S-54 は記事本文を取得できていない（検証レベル B）。" % SURVEY_DATE
ws["A2"].font = Font(name=FONT, size=9, color="55606D")
SCOLS = [("ID", 8), ("原題", 62), ("文書日付／更新日", 16), ("URL", 60), ("主な参照箇所", 62)]
for i, (h, w) in enumerate(SCOLS, start=1):
    ws.cell(row=4, column=i, value=h)
    ws.column_dimensions[get_column_letter(i)].width = w
style_header(ws, 4, len(SCOLS))
r = 5
for s in SOURCES:
    ws.cell(row=r, column=1, value=s["id"]).font = Font(name=MONO, size=9, bold=True, color=ACCENT)
    ws.cell(row=r, column=2, value=s["title"]).font = Font(name=FONT, size=9)
    ws.cell(row=r, column=3, value=s["date"] or "—").font = Font(name=FONT, size=9)
    c = ws.cell(row=r, column=4, value=s["url"])
    if s["url"]:
        c.hyperlink = s["url"]
        c.font = Font(name=FONT, size=8, color="0563C1", underline="single")
    else:
        c.font = Font(name=FONT, size=8)
    ws.cell(row=r, column=5, value=s["ref"]).font = Font(name=FONT, size=9)
    for i in range(1, 6):
        ws.cell(row=r, column=i).border = BOX
        ws.cell(row=r, column=i).alignment = TOP_WRAP_C if i in (1, 3) else TOP_WRAP
    r += 1
ws.auto_filter.ref = "A4:E%d" % (r - 1)
ws.freeze_panes = "A5"
set_print(ws, paper=8, title_rows="4:4")

wb.save(OUT)
print("written:", OUT, "%.0f KB" % (os.path.getsize(OUT) / 1024))
print("未確認 rows:", len(un))
