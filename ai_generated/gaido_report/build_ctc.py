"""GAiDo 試用評価報告（部内導入の判断材料）を CTC ブランドテンプレートで作る。

使い方: python3 build_ctc.py <CTCブランド_PowerPointテンプレート.pptx> <出力.pptx>
内容は元の報告書（GAiDO_report_integrated_202612.pptx）に書かれた事実だけを使う。
"""
import sys

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

TPL, DST = sys.argv[1], sys.argv[2]

NAVY = RGBColor(0x01, 0x3C, 0x85)
BLUE = RGBColor(0x00, 0x5C, 0xCA)
TXT = RGBColor(0x22, 0x22, 0x22)
SUB = RGBColor(0x59, 0x59, 0x59)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT = RGBColor(0xEB, 0xF2, 0xFB)
LIGHT2 = RGBColor(0xF3, 0xF4, 0xF6)
GRAY = RGBColor(0xB4, 0xB9, 0xC2)
LINE = RGBColor(0xCA, 0xCA, 0xCA)

L, R = 398026, 11794000
W = R - L
TOP, LEFT, CENTER, RIGHT = MSO_ANCHOR.TOP, PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.RIGHT
MIDDLE = MSO_ANCHOR.MIDDLE

prs = Presentation(TPL)

# テンプレートの見本スライドを外し、使うレイアウトだけを残す
sld_lst = prs.slides._sldIdLst
for el in list(sld_lst):
    prs.part.drop_rel(el.rId)
    sld_lst.remove(el)
master = prs.slide_masters[0]
by_name = {lay.name: lay for lay in master.slide_layouts}
L_COVER = by_name["表紙（White）"]
L_BODY = by_name["本文ページ（White）_1"]
L_BACK = by_name["裏表紙（White）"]
for lay in list(master.slide_layouts):
    if lay not in (L_COVER, L_BODY, L_BACK):
        master.slide_layouts.remove(lay)


# ---------- 描画の部品 ----------
def fill_tf(tf, paras, size=14, color=TXT, bold=False, align=LEFT, space=0):
    """paras の各要素は文字列か dict（text / runs / bullet / size / bold / color / align / space）。"""
    first = True
    for item in paras:
        if isinstance(item, str):
            item = {"text": item}
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        runs = item.get("runs") or [(item.get("text", ""), {})]
        psize = item.get("size", size)
        if item.get("bullet"):
            runs = [("・", {})] + list(runs)
            ind = int(Pt(psize))
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(ind))
            pPr.set("indent", str(-ind))
        for text, fmt in runs:
            r = p.add_run()
            r.text = text
            f = r.font
            f.size = Pt(fmt.get("size", psize))
            f.bold = fmt.get("bold", item.get("bold", bold))
            f.color.rgb = fmt.get("color", item.get("color", color))
        p.alignment = item.get("align", align)
        sp = item.get("space", space)
        if sp and p is not tf.paragraphs[0]:
            p.space_before = Pt(sp)


def text(slide, x, y, w, h, paras, anchor=TOP, margins=(0, 0, 0, 0), **kw):
    tb = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left, tf.margin_top, tf.margin_right, tf.margin_bottom = (Emu(m) for m in margins)
    tf.vertical_anchor = anchor
    fill_tf(tf, paras, **kw)
    return tb


def box(slide, x, y, w, h, fill=None, line=None, shape=MSO_SHAPE.RECTANGLE, paras=None,
        anchor=MIDDLE, margins=(120000, 60000, 120000, 60000), **kw):
    s = slide.shapes.add_shape(shape, Emu(x), Emu(y), Emu(w), Emu(h))
    st = s._element.find(qn("p:style"))
    if st is not None:
        s._element.remove(st)
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Emu(12700)
    if paras is not None:
        tf = s.text_frame
        tf.word_wrap = True
        tf.margin_left, tf.margin_top, tf.margin_right, tf.margin_bottom = (Emu(m) for m in margins)
        tf.vertical_anchor = anchor
        fill_tf(tf, paras, **kw)
    return s


def _border(cell, color="CACACA", w=12700):
    tcPr = cell._tc.get_or_add_tcPr()
    for i, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
        ln = etree.Element(qn(tag), w=str(w), cap="flat", cmpd="sng", algn="ctr")
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr"), val=color)
        etree.SubElement(ln, qn("a:prstDash"), val="solid")
        tcPr.insert(i, ln)


def cell_set(cell, paras, fill=None, anchor=MIDDLE, **kw):
    _border(cell)
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    else:
        cell.fill.background()
    cell.margin_left = cell.margin_right = Emu(110000)
    cell.margin_top = cell.margin_bottom = Emu(50000)
    cell.vertical_anchor = anchor
    tf = cell.text_frame
    tf.word_wrap = True
    fill_tf(tf, paras, **kw)


def table(slide, x, y, col_ws, row_hs):
    gf = slide.shapes.add_table(len(row_hs), len(col_ws), Emu(x), Emu(y), Emu(sum(col_ws)), Emu(sum(row_hs)))
    tbl = gf.table
    tblPr = tbl._tbl.tblPr
    tblPr.set("firstRow", "0")
    tblPr.set("bandRow", "0")
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = etree.SubElement(tblPr, qn("a:tableStyleId"))
    sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # スタイルなし・罫線なし
    for i, w in enumerate(col_ws):
        tbl.columns[i].width = Emu(w)
    for i, h in enumerate(row_hs):
        tbl.rows[i].height = Emu(h)
    return tbl


def header_row(tbl, labels):
    for c, lab in enumerate(labels):
        cell_set(tbl.cell(0, c), [lab], fill=NAVY, size=13, bold=True, color=WHITE)


def body_slide(title, lead):
    s = prs.slides.add_slide(L_BODY)
    for ph in list(s.placeholders):
        if ph.placeholder_format.idx == 16:
            ph.text = title
        else:
            ph._element.getparent().remove(ph._element)
    text(s, L, 850000, W, 420000, [lead], size=16, bold=True, color=BLUE, anchor=MIDDLE)
    return s


def note(slide, lines, y=5960000, h=330000):
    text(slide, L, y, W, h, lines, size=10, color=SUB)


def band(slide, y, h, paras, fill=LIGHT, bar=BLUE, **kw):
    box(slide, L, y, W, h, fill=fill)
    if bar is not None:
        box(slide, L, y, 70000, h, fill=bar)
    text(slide, L + 220000, y, W - 300000, h, paras, anchor=MIDDLE, **kw)


# ---------- 1. 表紙 ----------
s = prs.slides.add_slide(L_COVER)
for ph in list(s.placeholders):
    idx = ph.placeholder_format.idx
    if idx == 0:
        ph.text = "GAiDo 試用評価報告"
    elif idx == 15:
        ph.text_frame.text = "部内導入の判断材料"
        ph.text_frame.add_paragraph().text = "2026年10月・12月の試用結果から"
    elif idx == 18:
        ph.text = "2026年12月"
    elif idx == 13:
        ph.text = "報告：川北"
    else:
        ph._element.getparent().remove(ph._element)

# ---------- 2. 結論 ----------
s = body_slide("結論：開発SE・技術SEから導入を推奨します",
               "推奨する理由は3つです。使用量が多いため、効果が見込める業務に絞って始めます")
reasons = [
    ("①", "開発作業を最後までこなせる",
     ["コードの作成・テスト・修正・GitHubへの登録まで完走", "テストは19件・59件とも成功"]),
    ("②", "社内資料を根拠付きで使える",
     ["SharePointとBoxの資料を横断して比較", "資料番号とページを根拠に提示"]),
    ("③", "Copilotと比べても劣らない",
     ["新規資料の出来は概ね同等以上", "既存PPTの再利用はGAiDoが優位"]),
]
gap, y0, hh, bh = 180000, 1400000, 560000, 1640000
cw = (W - 2 * gap) // 3
for i, (num, head, lines) in enumerate(reasons):
    x = L + i * (cw + gap)
    box(s, x, y0, cw, hh, fill=BLUE,
        paras=[{"runs": [(f"理由{num}　", {"size": 14}), (head, {"size": 16})]}],
        color=WHITE, bold=True, margins=(150000, 0, 80000, 0))
    box(s, x, y0 + hh, cw, bh, fill=LIGHT, anchor=TOP,
        paras=[{"text": t, "bullet": True} for t in lines],
        size=16, color=TXT, space=8, margins=(150000, 160000, 120000, 80000))

cy = 3800000
box(s, L, cy, 1250000, 3 * 600000 + 2 * 80000, fill=NAVY,
    paras=["導入時の", "注意点"], size=16, bold=True, color=WHITE, align=CENTER)
cautions = [
    ("使用量が通常のClaudeの約4〜7倍", "対象業務を絞り、Sonnet／エフォート中を標準にする"),
    ("営業用途はCopilotと機能が重なる", "営業は用途を選んで使う"),
    ("機密資料・原本・コードの品質", "人が確認する前提で使う"),
]
rx = L + 1250000 + 120000
lw, aw = 4200000, 420000
rw = R - (rx + lw + aw + 2 * 100000)
for i, (issue, act) in enumerate(cautions):
    y = cy + i * (600000 + 80000)
    box(s, rx, y, lw, 600000, fill=LIGHT2, paras=[issue], size=14, bold=True, color=NAVY,
        margins=(150000, 0, 100000, 0))
    box(s, rx + lw + 100000, y + 170000, aw, 260000, fill=GRAY, shape=MSO_SHAPE.RIGHT_ARROW)
    box(s, rx + lw + aw + 200000, y, rw, 600000, fill=None, line=LINE, paras=[act], size=14,
        color=TXT, margins=(150000, 0, 100000, 0))
note(s, ["評価は2026年10月・12月の試用の範囲です。大規模開発・実案件での効果は未検証です。"])

# ---------- 3. 評価の概要 ----------
s = body_slide("評価の概要：2回の試用で確かめました",
               "10月は資料作成をClaude・Copilotと比べ、12月は社内資料の活用と開発の実行を確かめました")
cols = [1250000, 4950000, 1500000, W - 1250000 - 4950000 - 1500000]
tbl = table(s, L, 1420000, cols, [450000] + [620000] * 6)
header_row(tbl, ["時期", "試したこと", "比較相手", "確かめたこと"])
rows = [
    ("公開データシート（Cisco・Apresia）の要約とExcel比較表の作成", "通常のClaude", "使用量（残り利用枠の減り方）"),
    ("社内のwhitelabel資料を検索し、機能整理・競合比較表・顧客向け骨子を作成", "Copilot", "生成物の出来"),
    ("SharePointの既存PPTを指定し、同じプロンプトで資料を作成", "Copilot", "引用の忠実さ"),
    ("SharePoint・Boxの社内資料の検索と横断分析", "－", "検索・抽出・横断分析ができるか"),
    ("CSV品質チェックツールの作成からGitHubへの登録まで", "－", "開発作業を最後までこなせるか"),
    ("社内の見積ガイドラインの計算式をPythonで実装", "－", "社内仕様書から実装・検証できるか"),
]
for r, (a, b, c) in enumerate(rows, start=1):
    cell_set(tbl.cell(r, 1), [a], size=13)
    cell_set(tbl.cell(r, 2), [b], size=13, align=CENTER)
    cell_set(tbl.cell(r, 3), [c], size=13)
for r0, r1, label in ((1, 3, ["2026年", "10月"]), (4, 6, ["2026年", "12月"])):
    tbl.cell(r0, 0).merge(tbl.cell(r1, 0))
    cell_set(tbl.cell(r0, 0), label, fill=LIGHT, size=15, bold=True, color=NAVY, align=CENTER)
note(s, ["10月の条件：Claude・GAiDoともSonnet 5.5／エフォート中、Claude Pro。各条件1回。"
         "12月は川北による追加テストの実施記録です。"])

# ---------- 4. 理由① ----------
s = body_slide("理由①：開発作業を最後までこなせます",
               "コードの作成からテスト・修正・GitHubへの登録まで完走しました（2026年12月）")
cg = 250000
colw = (W - cg) // 2
cases = [
    {
        "head": "事例1：CSV品質チェックツール",
        "desc": "Python標準ライブラリで作成し、GitHubへ登録",
        "kpi": [("19件", "テストがすべて成功"), ("1回", "異常系の不具合を修正"), ("PR #1", "作成（未マージ）")],
        "bul": ["正常・異常データで動作を確認", "テストを7件から19件に増やした", "2つのブランチをpushし、PRを作成"],
    },
    {
        "head": "事例2：社内の見積ガイドラインを実装",
        "desc": "見積ガイドラインの一般式5機能をPythonに変換",
        "kpi": [("59件", "テストがすべて成功"), ("4か所", "変異テストで誤りを検出"), ("1回", "人の承認・介入")],
        "bul": ["GitHubへの保存は未実施（ローカルのみ）", "単位換算・社内標準値・FP計算は推測せず対象外"],
    },
]
for i, c in enumerate(cases):
    x = L + i * (colw + cg)
    box(s, x, 1400000, colw, 500000, fill=BLUE, paras=[c["head"]], size=16, bold=True, color=WHITE,
        margins=(150000, 0, 100000, 0))
    box(s, x, 1900000, colw, 3650000, fill=LIGHT)
    ix, iw = x + 150000, colw - 300000
    text(s, ix, 2000000, iw, 340000, [c["desc"]], size=14, bold=True, color=NAVY, anchor=MIDDLE)
    if i == 0:
        steps = ["生成", "実行", "テスト", "修正", "GitHub"]
        sw = iw // len(steps)
        for k, lab in enumerate(steps):
            box(s, ix + k * sw, 2440000, sw - 20000, 560000, fill=BLUE if k < 4 else NAVY,
                shape=MSO_SHAPE.CHEVRON if k else MSO_SHAPE.PENTAGON)
            tb = text(s, ix + k * sw + (90000 if k else 0), 2440000, sw - 20000 - (90000 if k else 0) - 90000,
                      560000, [lab], size=12, bold=True, color=WHITE, align=CENTER, anchor=MIDDLE)
            tb.text_frame.word_wrap = False
    else:
        text(s, ix, 2400000, iw, 640000,
             ["①対象ステップ数　②アクティビティ別工数・作業期間",
              "③適正工期（Boehm）　④規模補正比（Brooks）", "⑤原価見積"],
             size=12, color=TXT)
    tw = (iw - 2 * 120000) // 3
    for k, (big, cap) in enumerate(c["kpi"]):
        box(s, ix + k * (tw + 120000), 3150000, tw, 1050000, fill=WHITE,
            paras=[{"text": big, "size": 26, "bold": True, "color": BLUE}, {"text": cap, "size": 11}],
            color=TXT, align=CENTER, margins=(50000, 40000, 50000, 40000))
    text(s, ix, 4330000, iw, 1150000, [{"text": t, "bullet": True} for t in c["bul"]], size=13, space=4)
note(s, ["留意：事例1はGitHubの権限（PAT）が足りず一度停止し、権限を調整して再開しました。"
         "事例2は原本PDFとの目視照合をしておらず、仕様の正確性は別途確認が必要です。"], y=5640000, h=560000)

# ---------- 5. 理由② ----------
s = body_slide("理由②：社内資料を根拠付きで活用できます",
               "SharePointとBoxの資料を横断して読み、資料番号とページを根拠に比較しました（2026年12月）")
sg = 450000
cw = (W - 2 * sg) // 3
cards = [
    ("SharePoint", BLUE, ["検索で30件がヒットし、上位5件を取得", "5件とも本文の抽出に成功", "約20秒（回答の生成時間を除く）"]),
    ("Box Drive", BLUE, ["5件の本文を読み取り", "約1分（探索・変換を含む）", "全文検索ではなく、フォルダを探索して取得"]),
    ("横断分析", NAVY, ["SharePoint 3件とBox 3件を比較", "NW・GPU・管理ソフト等を比較", "資料番号とページを根拠として提示"]),
]
for i, (head, col, lines) in enumerate(cards):
    x = L + i * (cw + sg)
    box(s, x, 1420000, cw, 520000, fill=col, paras=[head], size=17, bold=True, color=WHITE, align=CENTER)
    box(s, x, 1940000, cw, 1950000, fill=LIGHT, anchor=TOP,
        paras=[{"text": t, "bullet": True} for t in lines], size=15, space=8,
        margins=(150000, 180000, 120000, 80000))
text(s, L + cw, 2450000, sg, 500000, ["＋"], size=28, bold=True, color=GRAY, align=CENTER, anchor=MIDDLE)
box(s, L + 2 * cw + sg + 70000, 2530000, sg - 140000, 360000, fill=GRAY, shape=MSO_SHAPE.RIGHT_ARROW)
band(s, 4200000, 700000,
     ["使いどころ：SharePointとBoxを組み合わせた技術提案のたたき台づくり（技術SE・プリセールス）"],
     size=15, bold=True, color=NAVY)
note(s, ["制約：図・仕様表・複雑なExcelの抽出は不完全です。一部のBoxフォルダで一覧の取得に失敗し、"
         "途中までしか読めなかった資料もあります。"])

# ---------- 6. 理由③ ----------
s = body_slide("理由③：Copilotと比べても劣りません",
               "新規資料の出来は概ね同等以上で、既存PPTの再利用ではGAiDoが優れていました（2026年10月）")
cols = [2150000, 3450000, 1250000]
tbl = table(s, L, 1420000, cols, [450000] + [580000] * 5)
header_row(tbl, ["課題", "結果", "優位"])
rows = [
    ("既存PPTの引用", "元の見た目を活かして資料を作成", "GAiDo"),
    ("機能整理", "GAiDoの表が良いと評価", "GAiDo"),
    ("Cisco・Apresia比較", "両者に長所がある", "同等"),
    ("顧客向け5枚骨子", "大差なし", "同等"),
    ("全体（Copilotが採点）", "GAiDoが優位", "GAiDo"),
]
for r, (a, b, c) in enumerate(rows, start=1):
    cell_set(tbl.cell(r, 0), [a], size=13, bold=True, color=NAVY)
    cell_set(tbl.cell(r, 1), [b], size=13)
    win = c == "GAiDo"
    cell_set(tbl.cell(r, 2), [c], fill=BLUE if win else LIGHT2, size=13, bold=True,
             color=WHITE if win else SUB, align=CENTER)
px = L + sum(cols) + 250000
pw = R - px
text(s, px, 1420000, pw, 420000, ["既存PPTの引用で差が出た理由"], size=15, bold=True, color=NAVY, anchor=MIDDLE)
for k, (who, fillc, col, lines) in enumerate([
    ("Copilot", LIGHT2, SUB, ["SharePoint上のPPTのテキストを取得", "元の図形・配置はそのままコピーできない",
                              "参考情報として再構成"]),
    ("GAiDo", LIGHT, BLUE, ["PPTXファイルそのものを取得", "PDF・画像にしてレイアウトを確認",
                            "見た目を活かして新しいPPTを作成"]),
]):
    box(s, px, 1880000 + k * 1530000, pw, 1430000, fill=fillc, anchor=TOP,
        paras=[{"text": who, "size": 14, "bold": True, "color": col}]
        + [{"text": t, "bullet": True, "space": 4} for t in lines],
        size=12.5, margins=(150000, 110000, 100000, 60000))
band(s, 5020000, 620000, ["標準のSkill・Ruleが組み込まれている点は利点です。一方、生成品質はプロンプトに依存します"],
     size=14, bold=True, color=NAVY)
note(s, ["各条件1回。評価にCopilotによる採点を含み、人によるブラインド評価ではありません。"
         "各ツールの内部処理の説明は、ツール自身の回答に基づきます。"])

# ---------- 7. 注意点① 使用量 ----------
s = body_slide("注意点①：使用量が通常の約4〜7倍です",
               "利用枠は通常のClaudeアプリと共有です。便利な反面、利用枠を多く消費します")
lw = 6000000
text(s, L, 1400000, lw, 420000, ["10月の測定（残り利用枠の減り方）"], size=15, bold=True, color=NAVY, anchor=MIDDLE)
for k, (task, g, mult) in enumerate([("要約", "4%", "約4倍"), ("Excel比較表", "7%", "約7倍")]):
    y = 1880000 + k * 1330000
    box(s, L, y, lw, 1230000, fill=LIGHT2)
    text(s, L + 150000, y + 90000, 2500000, 340000, [task], size=14, bold=True, color=NAVY)
    text(s, L + 150000, y + 430000, 1500000, 720000,
         [{"text": "通常のClaude", "size": 11, "color": SUB}, {"text": "1%", "size": 24, "bold": True, "color": SUB}])
    box(s, L + 1700000, y + 700000, 450000, 300000, fill=GRAY, shape=MSO_SHAPE.RIGHT_ARROW)
    text(s, L + 2350000, y + 430000, 1500000, 720000,
         [{"text": "GAiDo", "size": 11, "color": BLUE}, {"text": g, "size": 24, "bold": True, "color": BLUE}])
    text(s, L + 3900000, y + 250000, lw - 4050000, 850000, [mult], size=34, bold=True, color=BLUE,
         align=RIGHT, anchor=MIDDLE)
hx = L + lw + 250000
hw = R - hx
box(s, hx, 1400000, hw, 3060000, fill=LIGHT2, anchor=TOP, margins=(170000, 140000, 150000, 80000),
    paras=[
        {"text": "重い処理の例（Opus・超高エフォート）", "size": 14, "bold": True, "color": NAVY},
        {"text": "約7,950万トークン", "size": 28, "bold": True, "color": BLUE, "space": 6},
        {"text": "パラメータシート作成のチャットで処理したトークン数（AIによる集計）", "size": 11, "color": SUB},
        {"text": "97%は会話の読み直し。実際の出力は約0.4%（約30万）", "bullet": True, "space": 10},
        {"text": "要因（仮説）：会話が44万トークンまで増え、読み直しは115回。調査エージェント2つが約6割",
         "bullet": True, "space": 6},
    ], size=14)
band(s, 4700000, 680000, ["対策：Sonnet／エフォート中を標準にし、作業単位でチャットを分ける"],
     fill=NAVY, bar=None, size=16, bold=True, color=WHITE)
note(s, ["10月は残り利用枠の表示（1%刻み）を各条件1回比べました。12月はトークン数を取得できず、同じ条件での比較はできていません。"
         "トークン数の集計と要因はAIの説明に基づき、独立した検証はしていません。"], y=5560000, h=600000)

# ---------- 8. 注意点② 運用と品質 ----------
s = body_slide("注意点②：品質と権限は人の確認が必要です",
               "機密資料・原本・コード品質は、人が確認する前提で使います")
cols = [1900000, 5150000, W - 1900000 - 5150000]
tbl = table(s, L, 1420000, cols, [450000] + [780000] * 4)
header_row(tbl, ["課題", "試用で起きたこと", "導入時の対応"])
rows = [
    ("権限の設定", "GitHubの権限（PAT）が足りず、一度停止した", "認証・権限は人が設定し、PATは最小権限にする"),
    ("成果物の品質", "PRは作成したが未マージ。見積の計算式は、原本PDFとの目視照合をしていない",
     "PRは人がレビューし、仕様の正確性を別途確認する"),
    ("資料の読み取り", "図・仕様表・複雑なExcelの抽出が不完全。一部のBoxフォルダで一覧の取得に失敗した",
     "原本を人が確認する"),
    ("AIの動き方", "起動時のSkill読み込みが負荷になっている可能性がある（仮説）。Context7（ライブラリ資料の参照）の利用ルールを守らない場面があった",
     "Skill起動コストを点検する"),
]
for r, (a, b, c) in enumerate(rows, start=1):
    cell_set(tbl.cell(r, 0), [a], size=13, bold=True, color=NAVY)
    cell_set(tbl.cell(r, 1), [b], size=12.5)
    cell_set(tbl.cell(r, 2), [c], size=12.5)
band(s, 5130000, 620000, ["導入時に点検すること：PATの最小権限、PRのレビュー、機密区分、Skill起動コスト"],
     size=15, bold=True, color=NAVY)

# ---------- 9. 対象業務 ----------
s = body_slide("対象業務：開発・技術業務から始めます",
               "全社員一律ではなく、効果を確認できた業務から広げます")
cols = [2450000, 1400000, W - 2450000 - 1400000]
tbl = table(s, L, 1420000, cols, [450000] + [800000] * 4)
header_row(tbl, ["対象", "評価", "試用で確認できたこと"])
rows = [
    ("開発SE", "優先", "コード作成・テスト・修正・GitHubでの変更管理まで実行できた（理由①）"),
    ("技術SE／プリセールス", "優先", "社内技術資料の横断分析、仕様書から検証コードを作成できた（理由①②）。PoC・技術提案の準備に有望"),
    ("営業", "選択的", "資料検索・比較・PPT再利用は有用。ただしCopilotと機能が重なり、追加価値は案件・用途次第"),
    ("管理部門", "追加検証", "計算・業務ツール化の可能性はある。実業務では未検証"),
]
tag = {"優先": (BLUE, WHITE), "選択的": (LIGHT, BLUE), "追加検証": (LIGHT2, SUB)}
for r, (a, b, c) in enumerate(rows, start=1):
    cell_set(tbl.cell(r, 0), [a], size=14, bold=True, color=NAVY)
    f, col = tag[b]
    cell_set(tbl.cell(r, 1), [b], fill=f, size=14, bold=True, color=col, align=CENTER)
    cell_set(tbl.cell(r, 2), [c], size=13)
note(s, ["評価は今回の試用からの判断で、職種別の生産性を比べた試験ではありません。"])

# ---------- 10. 次のアクション ----------
s = body_slide("次のアクション：対象を絞って効果を測ります",
               "全社一律導入の効果は未検証のため、開発SE・技術SEの実案件で効果を確かめます")
ag = 400000
cw = (W - 2 * ag) // 3
steps = [
    ("01", "適用対象を絞る", "小規模Python開発、技術PoC、仕様書ベースの検証から始める"),
    ("02", "効果を測る", "人の作業時間、介入回数、品質、利用枠の減り方を同じ条件で記録"),
    ("03", "運用を整える", "PATの最小権限、PRのレビュー、機密区分、Skill起動コストを点検"),
]
for i, (num, head, desc) in enumerate(steps):
    x = L + i * (cw + ag)
    box(s, x, 1450000, cw, 2150000, fill=LIGHT, anchor=TOP, margins=(200000, 180000, 160000, 100000),
        paras=[{"text": num, "size": 28, "bold": True, "color": BLUE},
               {"text": head, "size": 19, "bold": True, "color": NAVY, "space": 4},
               {"text": desc, "size": 16, "color": TXT, "space": 12}])
    if i < 2:
        box(s, x + cw + 60000, 2340000, ag - 120000, 380000, fill=GRAY, shape=MSO_SHAPE.RIGHT_ARROW)
band(s, 3950000, 850000, ["判断：開発SE・技術SEでの利用を推奨します"], fill=NAVY, bar=None,
     size=20, bold=True, color=WHITE, align=CENTER)
note(s, ["出典：GAiDo試用評価（2026年10月8–9日）／追加テスト（2026年12月、川北による実施記録）"])

# ---------- 11. 裏表紙 ----------
prs.slides.add_slide(L_BACK)

prs.save(DST)
print("saved", DST, len(prs.slides), "slides")
