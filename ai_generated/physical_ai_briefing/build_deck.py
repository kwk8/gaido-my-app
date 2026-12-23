"""フィジカル AI 説明会（20 分）のデッキを組み立てる。

土台: Lite3 前脚逆立ちトレーニング備忘録.pptx の CTC フォーマット（レイアウト・マスター）
流用: Frontier 報告資料（抜粋版）の 2・3 枚目、オフィスツアー用資料の 2〜7 枚目、Lite3 資料の 2・3 枚目
使い方: python3 -I build_deck.py <読み込み元フォルダ> <出力 pptx>
"""
import copy
import io
import os
import re
import sys
import glob

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.opc.package import Part
from pptx.parts.media import MediaPart
from pptx.util import Emu, Inches, Pt

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NAVY, BLUE, CYAN, GREEN = "003D86", "005CCA", "01B1C9", "009244"
TEXT, GRAY, PALE = "262626", "595959", "EAF1FB"

SRC_DIR, OUT_PATH = sys.argv[1], sys.argv[2]


def find(pattern):
    hits = glob.glob(os.path.join(SRC_DIR, pattern))
    if len(hits) != 1:
        raise SystemExit(f"素材が 1 件に決まりません: {pattern} -> {hits}")
    return hits[0]


def rgb(hex_):
    return RGBColor.from_string(hex_)


# ---------------------------------------------------------------- 複製の道具
def clone_shapes(dst_slide, src_slide, skip_names=(), skip_placeholders=True):
    """src_slide の図形を dst_slide へ複製する。画像・動画の関係も張り直す。"""
    relmap, partcache = {}, {}
    pkg = dst_slide.part.package

    def map_rid(rid):
        if rid in relmap:
            return relmap[rid]
        rel = src_slide.part.rels[rid]
        if rel.is_external:
            new = dst_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            tp = rel.target_part
            if rel.reltype.endswith("/image"):
                _, new = dst_slide.part.get_or_add_image_part(io.BytesIO(tp.blob))
            else:
                key = str(tp.partname)
                if key not in partcache:
                    ext = os.path.splitext(key)[1]
                    pn = pkg.next_partname("/ppt/media/media%d" + ext)
                    partcache[key] = MediaPart(pn, tp.content_type, pkg, tp.blob)
                new = dst_slide.part.relate_to(partcache[key], rel.reltype)
        relmap[rid] = new
        return new

    dst_tree = dst_slide.shapes._spTree
    for el in src_slide.shapes._spTree:
        tag = etree.QName(el).localname
        if tag in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        name = el.xpath("string(.//p:cNvPr/@name)")
        if name in skip_names:
            continue
        if skip_placeholders and el.xpath(".//p:nvPr/p:ph")[:1] and tag == "sp":
            continue
        new_el = copy.deepcopy(el)
        for node in new_el.iter():
            for key in list(node.attrib):
                if key.startswith("{%s}" % R_NS) and node.get(key):
                    node.set(key, map_rid(node.get(key)))
        dst_tree.append(new_el)


def src_title(src_slide):
    for sh in src_slide.shapes:
        if sh.name == "タイトル" or (sh.is_placeholder and sh.placeholder_format.type in (1, 3)):
            return sh.text_frame.text
    return ""


def strip_no(text):
    return re.sub(r"^\s*\d+\.\s*", "", " ".join(text.split()))


# ---------------------------------------------------------------- 図形の道具
def drop_placeholder(slide, idx):
    for ph in list(slide.placeholders):
        if ph.placeholder_format.idx == idx:
            ph._element.getparent().remove(ph._element)


def set_title(slide, text):
    t = slide.shapes.title
    t.text_frame.text = text
    # 複製した図形の id と重ならないようにする
    t._element.xpath(".//p:cNvPr")[0].set("id", "9000")


def add_text(slide, x, y, w, h, paras, size=14, color=TEXT, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, space_after=0):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    if isinstance(paras, str):
        paras = [paras]
    for i, p_ in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        if space_after:
            para.space_after = Pt(space_after)
        run = para.add_run()
        run.text = p_
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = rgb(color)
    return tb


def add_box(slide, x, y, w, h, fill, paras, size=16, color="FFFFFF", bold=True,
            shape=MSO_SHAPE.ROUNDED_RECTANGLE, align=PP_ALIGN.CENTER):
    sh = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(fill)
    sh.line.fill.background()
    sh.shadow.inherit = False
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    if isinstance(paras, str):
        paras = [paras]
    for i, p_ in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        run = para.add_run()
        run.text = p_
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = rgb(color)
    return sh


def add_table(slide, x, y, w, col_w, rows, size=13, row_h=0.6):
    shape = slide.shapes.add_table(len(rows), len(col_w), Inches(x), Inches(y),
                                   Inches(w), Inches(row_h * len(rows)))
    tbl = shape.table
    for i, cw in enumerate(col_w):
        tbl.columns[i].width = Inches(cw)
    for r, row in enumerate(rows):
        tbl.rows[r].height = Inches(row_h)
        for c, val in enumerate(row):
            cell = tbl.cell(r, c)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.1)
            cell.fill.solid()
            if r == 0:
                cell.fill.fore_color.rgb = rgb(NAVY)
            else:
                cell.fill.fore_color.rgb = rgb(PALE if r % 2 else "FFFFFF")
            tf = cell.text_frame
            tf.word_wrap = True
            run = tf.paragraphs[0].add_run()
            run.text = val
            run.font.size = Pt(size)
            run.font.bold = (r == 0) or (c == 0)
            run.font.color.rgb = rgb("FFFFFF" if r == 0 else TEXT)
    return shape


def set_notes(slide, text):
    text = re.sub(r"【[^】]*分[^】]*】", "", text)
    slide.notes_slide.notes_text_frame.text = text


def mp4_size(path):
    import struct
    data = open(path, "rb").read()
    pos = 0
    while True:
        i = data.find(b"tkhd", pos)
        if i < 0:
            return None
        v = data[i + 4]
        base = i + (80 if v == 0 else 92)
        a = struct.unpack(">i", data[i + (44 if v == 0 else 56):i + (48 if v == 0 else 60)])[0]
        w, h = struct.unpack(">II", data[base:base + 8])
        w, h = w >> 16, h >> 16
        if w and h:
            return (h, w) if a == 0 else (w, h)
        pos = i + 4


# ---------------------------------------------------------------- 素材を開く
prs = Presentation(find("20261002_Lite3前脚逆立ち*.pptx"))
frontier = Presentation(find("+Frontier_*.pptx"))
tour = Presentation(find("20261106_オフィスツアー用*.pptx"))

layouts = {l.name: l for l in prs.slide_layouts}
L_COVER, L_TOC = layouts["表紙（White）"], layouts["目次（White）"]
L_BODY, L_BACK = layouts["本文ページ（White）_1"], layouts["裏表紙（White）"]

# Lite3 資料は 2・3 枚目（タスクの目的・トレーニング成果）だけ残す
lite_slides = list(prs.slides)
lite_result = lite_slides[2]
for i, sid in enumerate(list(prs.slides._sldIdLst)):
    if i == 2:
        continue
    prs.part.drop_rel(sid.rId)
    prs.slides._sldIdLst.remove(sid)
# 新しく足すスライドの部品名と重ならないよう、残した 2 枚の部品名を付け直す
from pptx.opc.packuri import PackURI
lite_result.part.partname = PackURI("/ppt/slides/slide1.xml")


def body_slide(title):
    s = prs.slides.add_slide(L_BODY)
    drop_placeholder(s, 15)
    set_title(s, title)
    return s


def cloned_slide(src_prs_slide, title=None, skip=("タイトル", "ページ番号")):
    s = prs.slides.add_slide(L_BODY)
    drop_placeholder(s, 15)
    clone_shapes(s, src_prs_slide, skip_names=skip)
    set_title(s, title if title is not None else strip_no(src_title(src_prs_slide)))
    return s


# ---------------------------------------------------------------- 1 表紙
cover = prs.slides.add_slide(L_COVER)
cover.shapes.title.text_frame.text = "フィジカル AI の取り組みのご紹介"
for ph in list(cover.placeholders):
    idx = ph.placeholder_format.idx
    if idx == 15:
        ph.text_frame.text = "情通 G フィジカル AI WG の現状・デモ・sim to real"
    elif idx == 13:
        ph.text_frame.text = "情通 G フィジカル AI WG"
    elif idx == 14:
        ph.text_frame.text = "川北"
    elif idx != 0:
        drop_placeholder(cover, idx)
set_notes(cover, "【1 分以内】CES・台湾ベンダー面談を控え、情通 G のフィジカル AI WG が何をしているかを共有する、と最初に言う。"
                 "市場トレンド（ロボット・エッジ・GPU）は王さんのパートなので、ここでは触れない。")

# ---------------------------------------------------------------- 2 目次
toc = prs.slides.add_slide(L_TOC)
toc.shapes.title.text_frame.text = "本日の流れ"
for ph in toc.placeholders:
    idx = ph.placeholder_format.idx
    if idx == 15:
        ph.text_frame.text = "01\n02\n03\n04\n05"
    elif idx == 17:
        ph.text_frame.text = ("現状と狙い\n"
                              "デモのご紹介\n"
                              "sim to real の概要\n"
                              "前脚逆立ちトレーニング\n"
                              "まとめ")
set_notes(toc, "5 つの話題で進める。先に「何を売ろうとしているか」を話し、次にデモを見せ、最後に sim to real の概要と逆立ちの取り組みを話す。")

# ---------------------------------------------------------------- 3〜4 現状と狙い
def build_direction():
    from PIL import Image
    s = body_slide("フィジカル AI プラットフォームチームの目指す方向性")
    # 左: 市場の進展
    add_text(s, 0.6, 1.15, 5.6, 0.4, "フィジカル AI 市場の進展", size=17, color=NAVY, bold=True)
    add_text(s, 0.6, 1.6, 5.6, 0.7,
             "市場規模：フィジカル AI の世界市場は、2040 年までに約 60 兆円に達すると予想されている",
             size=14)
    pic = [x for x in frontier.slides[1].shapes if x.shape_type == 13][0]
    img = Image.open(io.BytesIO(pic.image.blob)).convert("RGB")
    img = img.crop((0, 40, img.width, img.height))   # 元画像の見出しは別に付ける
    buf = io.BytesIO()
    img.save(buf, "PNG")
    buf.seek(0)
    s.shapes.add_picture(buf, Inches(0.6), Inches(2.6), width=Inches(5.0))
    add_text(s, 0.6, 2.3, 5.6, 0.3, "フィジカル AI 市場（ベースシナリオ、単位：兆円）", size=12, color=NAVY, bold=True)
    add_text(s, 0.6, 5.03, 5.6, 0.3, "出典：CTC フィジカル AI 導入ロードマップ", size=10, color=GRAY)
    add_text(s, 0.6, 5.38, 5.6, 1.5,
             ["主要因",
              "① 技術面：AI の進展により、多様な動作の実現や、人と接する等の複雑な環境への対応が可能になる",
              "② 経済面：部品の低価格化・共通化で導入コストが下がり、新市場・新用途へ導入が広がる"],
             size=13)
    # 右: 現場でのロボット活用の変化
    add_text(s, 6.6, 1.15, 6.2, 0.4, "現場でのロボット活用の変化", size=17, color=NAVY, bold=True)
    add_text(s, 6.6, 1.6, 6.2, 0.95,
             "ロボットは「限られた場所で、単体で、定型作業を行う存在」から、"
             "「多様な現場で、人・機器・システムと連携しながら、複合業務を担う存在」へ変化する",
             size=13)
    add_table(s, 6.6, 2.65, 6.15, [0.95, 2.4, 2.8], [
        ["分類", "現状", "今後"],
        ["活動場所", "限られた環境で活用。決まった現場・決まった作業条件が前提",
         "製造・物流・小売・医療介護・建設等、より多様で複雑な現場へ広がる"],
        ["活動方法", "ロボット単体、または限定的な機器との関係が中心",
         "人・他ロボット・周辺機器・ソフトウェア・他システムと連携する"],
        ["活動内容", "決まったタスクを実行。ロボットによる判断・処理は限定的",
         "複合タスクを担い、状況に応じて判断・行動する"],
    ], size=11, row_h=0.68)
    add_box(s, 6.6, 5.5, 6.15, 1.15, NAVY,
            ["CTC が提供する価値",
             "多様な現場での運用や複数ロボット・周辺機器・他システムを束ね、"
             "現場がフィジカル AI を安心・安全に使い続けられる環境・状態の提供"],
            size=14, shape=MSO_SHAPE.RECTANGLE)
    add_text(s, 6.6, 6.68, 6.2, 0.3, "参考資料：経済産業省 AI ロボティクス検討会 事務局検討資料",
             size=10, color=GRAY)
    return s


fr_direction = build_direction()
set_notes(fr_direction,
          "【4 分】フィジカル AI は「単体で定型作業」から「多様な現場で、人・機器・システムと連携して複合業務を担う存在」へ変わる。\n"
          "市場は 2040 年に約 60 兆円の予想（出典: CTC フィジカル AI 導入ロードマップ）。\n"
          "CTC が出す価値は最下段の 1 文。ここが「何を売ろうとしているか」の答え。\n"
          "※市場規模・要因の詳細は王さんのトレンドの話に任せ、ここは 1 文で流す。")
fr_platform = cloned_slide(frontier.slides[2])
for sh in fr_platform.shapes:
    if sh.has_text_frame and sh.text_frame.text.startswith("フィジカルAIプラットフォーム：多様な現場"):
        sh.left, sh.width = Inches(0.5), Inches(12.3)
        sh.text_frame.word_wrap = True
        for para in sh.text_frame.paragraphs:
            for run in para.runs:
                run.font.size = Pt(16)
for sh in fr_platform.shapes:
    if sh.has_text_frame and sh.text_frame.text.strip() == "マルチベンダーロボット群の運用":
        for para in sh.text_frame.paragraphs:
            for run in para.runs:
                run.font.size = Pt(13)
set_notes(fr_platform,
          "【4 分】構成要素は、ロボットサービス領域（調達・販売・保険・メンテナンス。ロボット事業者が中心）と、"
          "xOps 領域（AI/MLOps・DataOps・RobOps・SecOps・SafeOps。SIer が中心）に分かれる。\n"
          "赤枠の RobOps（マルチベンダーロボット群の運用）が「現在取組中」。次のパートのデモはここに当たる。\n"
          "方針: ロボットサービス領域はエコパートナーと協業、xOps 領域は製品取扱 or 開発を検討。")

# ---------------------------------------------------------------- 5〜10 デモ
t = tour.slides
demo_platform = cloned_slide(t[1])
set_notes(demo_platform,
          "【1 分】前のページの構想を 1 枚にまとめた図。データ・フィジカル AI プラットフォーム・エッジデバイスの 3 層。\n"
          "今日のデモは、この中の RobOps（エッジデバイスを統合運用する部分）。")
def build_intdash():
    s = body_slide("RobOps の基盤：アプトポッド社の intdash")
    pic = [x for x in frontier.slides[6].shapes if x.shape_type == 13][0]
    ratio = pic.image.size[1] / pic.image.size[0]
    buf = io.BytesIO(pic.image.blob)
    s.shapes.add_picture(buf, Inches(0.6), Inches(1.35), width=Inches(6.6))
    add_text(s, 0.6, 1.35 + 6.6 * ratio + 0.05, 6.6, 0.3,
             "intdash の全体概要（アプトポッド社の資料）", size=10, color=GRAY)
    add_text(s, 7.5, 1.25, 5.3, 0.4, "アプトポッド社", size=17, color=NAVY, bold=True)
    add_text(s, 7.5, 1.7, 5.3, 1.0,
             ["2006 年 12 月設立。IoT 関連のソフトウェア開発・販売と、IoT クラウドサービスの運営を行う"],
             size=14)
    add_text(s, 7.5, 2.75, 5.3, 0.4, "intdash（RobOps プラットフォーム）", size=17, color=NAVY, bold=True)
    add_text(s, 7.5, 3.2, 5.3, 1.6,
             ["ロボット・ドローン・車両・センサーなどのデータを、リアルタイムにクラウドへ集める",
              "双方向通信に対応し、集めたデータの可視化や、遠隔からの操作ができる"],
             size=14)
    add_text(s, 7.5, 4.85, 5.3, 0.4, "選んだ理由", size=17, color=NAVY, bold=True)
    add_text(s, 7.5, 5.3, 5.3, 1.4,
             ["ベンダー 6 社（国内 3 社、海外 3 社）を比較した",
              "選定のポイント：RobOps の機能、IoT データの収集、国内でのデータ保存",
              "6 月下旬から、アプトポッド社で実機検証を行った"],
             size=14)
    return s


intdash = build_intdash()
set_notes(intdash,
          "デモに出てくる intdash を、デモの前に紹介する。\n"
          "アプトポッド社の intdash は、ロボットやカメラ、センサーのデータを集めて、見える化と遠隔操作ができる RobOps の基盤。\n"
          "ベンダー 6 社を比較し、RobOps の機能・IoT データ収集・国内データ保存を選定ポイントに、アプトポッド社を選んだ。\n"
          "次のデモは、この intdash の上で動いている。")
demo1 = cloned_slide(t[2])
set_notes(demo1,
          "【1 分】Demo1。見回りロボットが異変・障害物を検知し、int dash 経由でメッセージを共有。"
          "エージェントが受け取り、監視カメラが自動でズームして確認する。\n"
          "ポイント: 別ベンダーのロボットとカメラが、機器間の連携で動く。")
demo1_video = cloned_slide(t[3])
set_notes(demo1_video,
          "【1.5 分】Demo1 の実機映像（動画。クリックで再生）。左上がロボットのカメラ、左下が PTZ カメラ。"
          "ロボットのバッテリーや移動軌跡も同じ画面で見える。")
demo1_dash = cloned_slide(t[4])
set_notes(demo1_dash,
          "【1 分】ロボット自体の健康状態のモニタリング画面。関節の角度・温度、バッテリー、トピックの受信状況。"
          "ロボットのテレメトリを集めて見える化している。")
demo2 = cloned_slide(t[5])
set_notes(demo2,
          "【1 分】Demo2。インターネット越しにロボットを操作する。カメラ映像を見ながらコマンドを送る。"
          "状況に応じて自律動作とリモートコントロールを使い分ける。")
demo3 = cloned_slide(t[6])
set_notes(demo3,
          "【1.5 分】Demo3。ロボットのカメラ映像から人の動作（ゼスチャ）を判断し、ロボットを制御する。"
          "ロボットにセンサー等を載せると、様々なデータを集められる、という見せ方。")

# ---------------------------------------------------------------- sim to real の概要（4 枚）
def src_note(slide, text):
    add_text(slide, 0.9, 6.75, 11.5, 0.3, text, size=9, color=GRAY)


# なぜ sim to real をやるのか
why = body_slide("sim to real の概要：なぜやるのか")
add_text(why, 0.9, 1.15, 11.55, 0.5,
         "実機だけでは学習させにくい。そこで、まずシミュレーションで学習させる",
         size=20, color=NAVY, bold=True)
tbl = add_table(why, 0.9, 1.8, 11.55, [1.9, 4.8, 4.85], [
    ["観点", "実機だけで学習すると", "シミュレーションなら"],
    ["時間と回数",
     "実機は 1 台で、実時間でしか進まない。今回の学習量（約 12 日分の経験）を集めるには、休まず動かしても約 12 日かかる",
     "4,096 体を同時に動かし、約 12 日分の経験を約 3.5 時間で集めた。試行は約 2.6 万回分"],
    ["費用と安全",
     "データ集めに時間と費用がかかる。転倒を繰り返すと、ロボットが壊れる危険がある",
     "転んでも壊れない。逆立ちは、倒れては最初からやり直す試行を重ねて覚える"],
    ["条件の自由度",
     "質量や摩擦を変えたり、外から押したりするのは、手間も危険もある",
     "質量・摩擦のばらつきや、ランダムな押しを、設定だけで加えられる（NVIDIA の Spot の例）"],
    ["やり直し",
     "設計を変えるたびに、実機で試し直す必要がある",
     "今回は設計を 4 回見直し、18 本の学習を 2 日間で回した"],
], size=13, row_h=0.9)
tbl.table.rows[0].height = Inches(0.45)
add_box(why, 0.9, 5.95, 11.55, 0.65, NAVY,
        "ただし、シミュレーションと実機には差がある。この差を「reality gap」と呼ぶ",
        size=18, shape=MSO_SHAPE.RECTANGLE)
src_note(why, "出典：Zhao ほか（arXiv 2009.13303）、Lite3 前脚逆立ちトレーニング備忘録（学習規模・期間）、NVIDIA 開発者ブログ（Spot）")
set_notes(why,
          "実機だけで学習するのが難しい理由と、シミュレーションを使う利点を、4 つの観点で比べる。\n"
          "時間と回数：今回の逆立ちの学習は、シミュレーション内で約 294 時間（約 12 日分）の経験を、4,096 体の並列で約 3.5 時間で集めた。試行は約 2.6 万回分（全試行が 40 秒走り切った場合の数。途中で転倒すればその分増える）。実機 1 台では、実時間でしか進まない。\n"
          "費用と安全：実機でのデータ集めは遅く、費用がかかり、安全のリスクもある（Zhao ほかの調査論文の要旨）。シミュレーションなら転んでも壊れない。\n"
          "条件の自由度：NVIDIA の Spot の解説では、質量や摩擦をばらつかせ、ランダムに押す外乱を加えて学習している。\n"
          "やり直し：今回は設計を v1 から v4 まで 4 回見直し、本番規模の学習 18 本を 2026 年 9 月 30 日〜10 月 1 日の 2 日間で回した。\n"
          "最後に「ただし、シミュレーションと実機には差がある（reality gap）」と次のページにつなぐ。\n"
          "https://arxiv.org/abs/2009.13303 / https://developer.nvidia.com/blog/closing-the-sim-to-real-gap-training-spot-quadruped-locomotion-with-nvidia-isaac-lab/")

# 難しさと主な手法
how = body_slide("sim to real の概要：実機との差と対策")
add_text(how, 0.9, 1.2, 5.4, 0.4, "なぜ難しいか：差が出る場所", size=17, color=NAVY, bold=True)
add_table(how, 0.9, 1.7, 5.4, [1.7, 3.7], [
    ["差の種類", "例"],
    ["物理", "摩擦、質量、地面の状態"],
    ["アクチュエータ", "動きの遅れ、トルクの上限"],
    ["センサー", "ノイズ、測定の誤差"],
    ["見た目", "照明、色、背景"],
], size=13, row_h=0.62)
add_text(how, 6.8, 1.2, 5.6, 0.4, "主な手法", size=17, color=NAVY, bold=True)
add_table(how, 6.8, 1.7, 5.65, [2.0, 3.65], [
    ["手法", "考え方"],
    ["ドメインランダマイゼーション", "学習中に質量・摩擦などをばらつかせ、差に強い動きにする"],
    ["システム同定", "実機のデータを使い、シミュレータの値を実機に合わせる"],
    ["ドメイン適応", "シミュレーションと実機のデータの差を縮める"],
    ["模倣学習・蒸留", "手本の動きを真似させ、学習を安定させる"],
], size=12, row_h=0.72)
add_box(how, 0.9, 5.5, 11.55, 0.7, PALE,
        "差を小さくする工夫を組み合わせて、実機で動く動きにする",
        size=15, color=NAVY)
src_note(how, "出典：arXiv 2009.13303（Zhao ほか）、arXiv 2111.00956（Muratore ほか）、arXiv 2504.17857（Spot、パラメータ調整の例）")
set_notes(how,
          "差が出る場所は、物理・アクチュエータ・センサー・見た目の 4 つ。\n"
          "主な手法は 4 つ。Zhao らの調査論文は、ドメインランダマイゼーション、ドメイン適応、模倣学習、メタ学習、知識蒸留を挙げている。システム同定はランダマイゼーションの論文（Muratore ら）などで扱われている。\n"
          "例：NVIDIA の Spot 解説では、質量や摩擦をばらつかせ、ランダムに押す外乱も加えて学習している（ランダマイゼーションの例）。RAI Institute の Spot の論文は、実機とシミュレーションのデータを比べ、進化戦略（CMA-ES）で未知のパラメータを調整している（システム同定の例）。\n"
          ""
          "https://arxiv.org/abs/2009.13303 / https://arxiv.org/abs/2111.00956 / https://arxiv.org/abs/2504.17857")

# シミュレーションとは（sim to real の最初のスライド）
sim_intro = body_slide("シミュレーションとは：現実の前に、仮想空間で試す")
add_box(sim_intro, 0.9, 1.2, 11.55, 1.15, PALE,
        ["現実の物理（動き・接触・衝突）やセンサーを仮想空間で再現し、",
         "実物を使う前に、設計・学習・テスト・検証を行うこと"],
        size=18, color=NAVY, shape=MSO_SHAPE.RECTANGLE)
add_text(sim_intro, 0.9, 2.5, 11.5, 0.4,
         "NVIDIA Omniverse は、シミュレーションできる 3D の世界を作るためのライブラリ群。主な使い方は次のとおり",
         size=14, color=GRAY)
examples = [
    (CYAN, "ロボット", "物理とセンサーのシミュレーションで、認識・動き・接触を再現する"),
    (BLUE, "自動運転車", "カメラ・ライダー・レーダーによる認識を、仮想空間でテストする"),
    (NAVY, "工場・設備", "デジタルツイン（仮想のモデル）で、稼働前に運用をテスト・最適化する"),
    (GREEN, "合成データ", "物理ベースのセンサーデータを作り、AI の学習やテストに使う"),
]
for i, (col, head, body) in enumerate(examples):
    x = 0.9 + i * 2.9
    add_box(sim_intro, x, 3.0, 2.7, 0.65, col, head, size=15, shape=MSO_SHAPE.RECTANGLE)
    add_box(sim_intro, x, 3.65, 2.7, 1.6, PALE, "", size=14, shape=MSO_SHAPE.RECTANGLE)
    add_text(sim_intro, x + 0.1, 3.75, 2.5, 1.45, body, size=15)
add_text(sim_intro, 0.9, 5.35, 11.5, 0.4,
         "活用企業の例：Skild AI（ロボットの学習）、Siemens（デジタル工場・製造）、Lightwheel（合成データの生成）",
         size=13, color=TEXT)
add_box(sim_intro, 0.9, 5.95, 11.55, 0.7, NAVY,
        "ロボットでは、シミュレーションで AI を学習・検証し、実機に載せる。これが sim to real",
        size=18, shape=MSO_SHAPE.RECTANGLE)
src_note(sim_intro, "出典：NVIDIA Omniverse https://www.nvidia.com/en-us/omniverse/")
set_notes(sim_intro,
          "sim to real の最初のスライド。まず「シミュレーションとは何か」を説明する。\n"
          "NVIDIA Omniverse のページの説明：シミュレーションに使える 3D の世界を作るためのライブラリ群。物理（動き・接触・衝突）やセンサーを再現し、実物を使う前に設計やふるまいをテストする。"
          "フィジカル AI では、設計・学習・テスト・検証に使う。\n"
          "例：ロボット（認識・動き・接触）、自動運転車（カメラ・ライダー・レーダーによる認識のテスト）、"
          "工場・設備のデジタルツイン（稼働前に運用をテスト・最適化）、合成データ（物理ベースのセンサーデータで AI を学習・テスト）。\n"
          "活用企業：Skild AI は Isaac と Omniverse でロボットの学習・シミュレーションを行う。Siemens は Omniverse をデジタル工場・製造の流れに位置づけている。Lightwheel はシミュレーションと基盤モデルで、フィジカル AI のデータ生成を支える。\n"
          "最後に、ロボットではこのシミュレーションで AI を学習させ、実機に載せる。これが sim to real、と次につなぐ。\n"
          "https://www.nvidia.com/en-us/omniverse/")

# 使われ方とツール（1 枚）
use = body_slide("補足：sim to real の使われ方と主なツール")
add_text(use, 0.9, 1.15, 11.5, 0.4, "使われ方：四足ロボットやヒューマノイドで、実機に載せる例が出ている", size=15, color=NAVY, bold=True)
add_table(use, 0.9, 1.6, 11.55, [2.6, 6.2, 2.75], [
    ["対象のロボット", "内容", "使ったツール"],
    ["Spot（Boston Dynamics 社）",
     "強化学習で歩行の方策を作り、実機に載せた。標準のコントローラの最高速度を 3 倍超える結果を報告している。NVIDIA も同じ手順を公開している",
     "NVIDIA Isaac Lab"],
    ["Unitree Go1・ヒューマノイドなど",
     "歩行・転倒回復・逆立ちなどが、シミュレーションから実機へ移ったと報告している。ヒューマノイドやロボットハンドも対象",
     "MuJoCo / MJX（MuJoCo Playground）"],
], size=12, row_h=0.75)
add_text(use, 0.9, 3.95, 11.5, 0.4, "主な提供元とツール", size=15, color=NAVY, bold=True)
add_table(use, 0.9, 4.4, 11.55, [2.4, 3.2, 5.95], [
    ["提供元", "ツール", "特徴"],
    ["NVIDIA", "Isaac Sim / Isaac Lab（Omniverse 上）", "物理ベースの仮想環境で、ロボットのシミュレーション・テスト・合成データ生成を行う"],
    ["Google DeepMind", "MuJoCo / MJX / MuJoCo Playground", "汎用の物理エンジン（オープンソース）。MJX は GPU 上で動く版"],
    ["Gazebo プロジェクト", "Gazebo Sim", "オープンソースのロボットシミュレータ"],
], size=11, row_h=0.5)
src_note(use, "報告値は論文・ベンダー自身によるもの。出典は発表者ノートに記載（arXiv 2504.17857、arXiv 2502.08844、NVIDIA 開発者ブログ ほか）")
set_notes(use,
          "使われ方の実例と、使われているツールをまとめて紹介する。数値や性能は、論文やベンダー自身の報告で、第三者の検証ではない。\n"
          "1. Spot：RAI Institute らの論文。強化学習の歩行方策を実機 Spot に展開。標準コントローラの最高速度の 3 倍超と報告。 https://arxiv.org/abs/2504.17857\n"
          "   NVIDIA も、Isaac Lab で学習した方策を Spot 実機（Jetson Orin 搭載）に載せる手順を公開。 https://developer.nvidia.com/blog/closing-the-sim-to-real-gap-training-spot-quadruped-locomotion-with-nvidia-isaac-lab/\n"
          "2. MuJoCo Playground：論文に「Unitree Go1 で、ジョイスティック・転倒回復・逆立ちの方策を実機に展開」と記載。 https://arxiv.org/abs/2502.08844\n"
          "ツール：NVIDIA の Isaac Sim は Omniverse のライブラリの上に作られたシミュレーション基盤、Isaac Lab はロボット学習向けの参照アプリ。 https://developer.nvidia.com/isaac/sim\n"
          "Google DeepMind が保守する MuJoCo は汎用物理エンジン（Apache 2.0）。 https://github.com/google-deepmind/mujoco\n"
          "Gazebo はオープンソースのロボットシミュレータ（Apache 2.0）。 https://github.com/gazebosim/gz-sim\n"
          "※ Unity、Genesis などは、聞かれたときに補足する。")

# ---------------------------------------------------------------- 成果（シミュレーション）スライド
lite_result.shapes.title.text_frame.text = "シミュレーションでのトレーニング成果"
set_notes(lite_result,
          "左がトレーニング前（4 足歩行のみ可能）、右がトレーニング後（逆立ちで状態を維持）。動画で見せる。")

# ---------------------------------------------------------------- 14 試行錯誤の経過
trial = body_slide("補足：うまくいくまでの経過（v1 から v4）")
add_table(trial, 0.9, 1.3, 11.55, [2.2, 4.8, 4.55], [
    ["段階", "変えたこと", "結果"],
    ["v1 初期設計", "静止姿勢から開始。蹴り上げは報酬ボーナスで表現", "6 本すべて成功率 0%。何もしない姿勢に落ち着いた"],
    ["v2 再設計", "歩行中の状態から開始。進捗に報酬を与え、成功後も終了させない", "到達率 96〜100%。10 秒中 約 9.4 秒を保持（6 本中 5 本）"],
    ["v3 20 秒へ延長", "安定性のペナルティを追加。試行時間を 10 秒から 20 秒へ", "1 本は 20 秒中 19.21 秒を保持。もう 1 本は到達率 15.6%"],
    ["v4 40 秒へ延長（最終）", "試行時間を 20 秒から 40 秒へ。4 通りの乱数で学習", "4 本中 2 本が到達率 100%。最終版は 40 秒中 39.16 秒を保持"],
], size=13, row_h=0.78)
add_box(trial, 0.9, 5.55, 11.55, 0.55, PALE,
        "報酬の付け方を誤ると、AI は楽な抜け道を覚える（v1 は何もしなくても点数がほぼ満点だった）",
        size=15, color=NAVY)
add_text(trial, 0.9, 6.25, 11.55, 0.4,
         "本番規模の学習は合計 18 本、実時間で約 12.4 時間（2026 年 9 月 30 日〜10 月 1 日）。",
         size=12, color=GRAY)
set_notes(trial,
          "【1.5 分】最初の設計は全滅（成功率 0%）。原因は、何もしなくても点数が取れる報酬だったこと。\n"
          "報酬と開始状態を作り直した v2 で大幅に改善し、保持時間を延ばした v3・v4 で約 40 秒の保持に到達。\n"
          "学び: 報酬の設計が結果を左右する。同じ設定でも乱数で成否が分かれるため、複数回学習して選ぶ。")

# ---------------------------------------------------------------- 橋のページ
bridge = body_slide("ロボットを運用する話から、動きを作る話へ")
add_box(bridge, 0.9, 1.5, 5.3, 0.7, BLUE, "ここまで：ロボットを運用する（RobOps）", size=16, shape=MSO_SHAPE.RECTANGLE)
add_box(bridge, 0.9, 2.2, 5.3, 2.4, PALE,
        ["・見回りロボットの異変検知と、カメラとの連携", "・インターネット越しのリモート操作", "・ゼスチャによる制御",
         "→ 動いているロボットを、つなぎ、見守り、操作する"],
        size=14, color=TEXT, bold=False, shape=MSO_SHAPE.RECTANGLE, align=PP_ALIGN.LEFT)
add_box(bridge, 6.15, 3.15, 0.5, 0.5, GRAY, "", shape=MSO_SHAPE.RIGHT_ARROW)
add_box(bridge, 7.1, 1.5, 5.3, 0.7, GREEN, "これから：ロボットの動きを作る（sim to real）", size=16, shape=MSO_SHAPE.RECTANGLE)
add_box(bridge, 7.1, 2.2, 5.3, 2.4, PALE,
        ["・シミュレーションで、ロボットの動き（AI のモデル）を学習させる",
         "・学習した動きを、実機に載せて動かす",
         "→ ロボットに新しい動きを覚えさせる"],
        size=14, color=TEXT, bold=False, shape=MSO_SHAPE.RECTANGLE, align=PP_ALIGN.LEFT)
add_box(bridge, 0.9, 5.0, 11.5, 0.9, PALE,
        "プラットフォーム構想の「AI/MLOps（ロボットのモデルを開発・更新）」に近い領域",
        size=16, color=NAVY)
set_notes(bridge,
          "ここまでのデモは、動いているロボットを運用する話（RobOps）だった。\n"
          "ここからは、ロボットの動きそのものをどう作るかの話。構想の図でいう AI/MLOps（ロボットのモデルを開発・更新）に近い領域。\n"
          "※「AI/MLOps に含まれる」とは言い切らず、「近い」と言う。チーム内の位置づけは未確認。")

# ---------------------------------------------------------------- 題材と成果（1 枚）
case = body_slide("ここから CTC の取り組み：前脚逆立ちを学習させる")
add_text(case, 0.9, 1.15, 11.5, 0.5, "四足ロボット Lite3（DeepRobotics 社製）に、新しい動きを覚えさせる",
         size=18, color=NAVY, bold=True)
add_text(case, 0.9, 1.9, 5.6, 0.4, "なぜこの題材か", size=17, color=NAVY, bold=True)
add_text(case, 0.9, 2.4, 5.6, 3.3,
         ["・手本が無い：逆立ちの動作データや公式サンプルが無い",
          "・人が設計しにくい：4 脚から 2 脚へ接触が切り替わり、勢いでバランスを取る",
          "・シミュレーションで試しやすい：約 3.5 時間で、約 2.6 万エピソード相当を試せた"],
         size=16, space_after=10)
add_text(case, 6.9, 1.9, 5.5, 0.4, "覚えさせる動き", size=17, color=NAVY, bold=True)
phases = [(CYAN, "4 足歩行"), (BLUE, "後ろ脚で\n蹴り上げ"), (NAVY, "前脚二足で\n逆立ち"), (GREEN, "しばらく\nバランス保持")]
for i, (col, txt) in enumerate(phases):
    add_box(case, 6.9 + i * 1.4, 2.4, 1.25, 1.0, col, txt.split("\n"), size=11)
for i in range(3):
    add_box(case, 6.9 + i * 1.4 + 1.25, 2.8, 0.15, 0.2, GRAY, "", shape=MSO_SHAPE.RIGHT_ARROW)
kpis = [(BLUE, "100%", "逆立ち到達率\n（128 エピソード）"), (GREEN, "39.16 秒", "平均保持時間（40 秒中）")]
for i, (col, big, small) in enumerate(kpis):
    sh = add_box(case, 6.9 + i * 2.85, 3.75, 2.7, 1.5, col, big, size=30)
    for line in small.split("\n"):
        para = sh.text_frame.add_paragraph()
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = line
        run.font.size = Pt(11)
        run.font.color.rgb = rgb("FFFFFF")
add_text(case, 6.9, 5.3, 5.5, 0.5,
         "シミュレーション内の評価値。保持は、倒れきるまでの時間", size=11, color=GRAY)
add_box(case, 0.9, 5.95, 11.55, 0.7, PALE,
        "シミュレーションで学習し、実機の Lite3 に載せて、逆立ちに成功した", size=18, color=NAVY)
set_notes(case,
          "ここからが、情通 G で実際にやってみた話。\n"
          "題材は Lite3 の前脚逆立ち。手本が無く、人が制御を設計しにくい動きなので、シミュレーションでの学習が向いている。\n"
          "覚えさせる動きは、4 足歩行から、後ろ脚で蹴り上げ、前脚二足で逆立ちし、しばらくバランスを保つこと。\n"
          "結果：シミュレーションでは、逆立ち到達率 100%（128 エピソード）、平均保持 39.16 秒（40 秒中）。数値はシミュレーション内の評価。\n"
          "学習した方策は、実機の Lite3 にも載せ、逆立ちに成功した。\n"
          "シミュレーションでは、約 3.5 時間の学習で約 2.6 万エピソード相当を試せた。")

# ---------------------------------------------------------------- 実機の動画
real = prs.slides.add_slide(L_BODY)
drop_placeholder(real, 15)
set_title(real, "実機での結果：Lite3 が前脚で逆立ち")
from PIL import Image
VIDEO = find("逆立ち.mp4")
vw, vh = mp4_size(VIDEO) or (1920, 1080)
box_w, box_h = 11.0, 5.0
scale = min(box_w / vw, box_h / vh)
w_in, h_in = vw * scale, vh * scale
POSTER = sys.argv[3] if len(sys.argv) > 3 else None
if POSTER and os.path.exists(POSTER):
    pbuf = open(POSTER, "rb")
else:
    pbuf = io.BytesIO()
    Image.new("RGB", (64, 36), (0, 0, 0)).save(pbuf, "PNG")
    pbuf.seek(0)
real.shapes.add_movie(VIDEO, Inches((13.333 - w_in) / 2), Inches(1.3), Inches(w_in), Inches(h_in),
                      poster_frame_image=pbuf, mime_type="video/mp4")
add_text(real, 0.9, 1.3 + h_in + 0.1, 11.5, 0.4,
         "シミュレーションで学習した方策を、実機の Lite3 に載せた", size=14, color=GRAY, align=PP_ALIGN.CENTER)
set_notes(real,
          "シミュレーションで学習した方策を、実機の Lite3 に載せた映像（約 17 秒）。\n"
          "ここで見てほしいのは、シミュレーションで覚えた動きが、実機でも出ていること。")

# ---------------------------------------------------------------- 課題
issue = body_slide("逆立ちで見えた課題")
add_table(issue, 0.9, 1.3, 11.55, [2.4, 9.15], [
    ["項目", "内容"],
    ["差への備え", "学習中の入力にノイズを加え、センサーの誤差に備えた（ドメインランダマイゼーションに近い考え方）"],
    ["入力ノイズ", "学習と評価に使ったノイズは、人工的なもの。実機のセンサーのノイズとは性質が違う"],
    ["保持時間の見方", "39.16 秒（シミュレーション）は「倒れきるまで」の時間。逆立ちらしい姿勢を保てた時間は約 27〜28 秒で、試行ごとのばらつきが大きい"],
    ["学習のばらつき", "同じ設定でも、乱数の初期値で成否が分かれる（v4 は 4 本中 2 本が成功）。複数回学習して選ぶ必要がある"],
], size=14, row_h=0.85)
add_box(issue, 0.9, 5.9, 11.55, 0.6, PALE,
        "シミュレーションと実機の差をどう埋めるかが、sim to real の難しさ",
        size=15, color=NAVY)
set_notes(issue,
          "成果を誇張しない。39.16 秒は倒れきるまでの時間で、逆立ちらしい姿勢の時間は約 27〜28 秒。\n"
          "ノイズは人工的なもので、実機のセンサーとは性質が違う。\n"
          "逆立ちは実機でも成功したが、一般には、シミュレーションと実機の差が sim to real の難しさになる。")

# ---------------------------------------------------------------- 16 まとめ
fin = body_slide("まとめ")
add_box(fin, 0.9, 1.3, 11.55, 1.2, NAVY,
        "多様な現場での運用や複数ロボット・周辺機器・他システムを束ね、"
        "現場がフィジカル AI を安心・安全に使い続けられる環境・状態を提供する",
        size=18, shape=MSO_SHAPE.RECTANGLE)
cards = [
    (CYAN, "現状と狙い", "プラットフォーム構想のうち、まず RobOps（マルチベンダーロボット群の運用）に取り組み中"),
    (BLUE, "デモ", "見回りロボットの異変検知とカメラ連携、リモート操作、ゼスチャ制御で RobOps の動きを確認"),
    (GREEN, "sim to real", "前脚逆立ちをシミュレーションで学習し、実機でも成功。一般に、シミュレーションと実機の差を埋めることが難しい"),
]
for i, (col, head, body) in enumerate(cards):
    x = 0.9 + i * 3.95
    add_box(fin, x, 2.9, 3.65, 0.55, col, head, size=17, shape=MSO_SHAPE.RECTANGLE)
    add_box(fin, x, 3.45, 3.65, 2.2, PALE, body, size=15, color=TEXT, bold=False,
            shape=MSO_SHAPE.RECTANGLE)
set_notes(fin,
          "【1 分】3 点で締める。やっていること（RobOps から着手）、デモで見せたこと、sim to real の到達点と課題。\n"
          "台湾のベンダー面談では、RobOps・実機連携・sim to real の観点で何を聞くかを共有できると良い。")

# ---------------------------------------------------------------- 17 裏表紙
back = prs.slides.add_slide(L_BACK)

# ---------------------------------------------------------------- 並べ替え
order = [cover, toc, fr_direction, fr_platform, demo_platform, intdash, demo1, demo1_video,
         demo1_dash, demo2, demo3, bridge, sim_intro, why, how, case, lite_result, real,
         issue, fin, use, trial, back]
lst = prs.slides._sldIdLst
order_ids = [s.slide_id for s in order]
by_slide = {}
for sid in list(lst):
    by_slide[sid.id] = sid
    lst.remove(sid)
for sid_ in order_ids:
    lst.append(by_slide[sid_])

prs.save(OUT_PATH)
print("saved", OUT_PATH, len(order), "slides")
