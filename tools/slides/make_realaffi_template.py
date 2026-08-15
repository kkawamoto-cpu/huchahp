#!/usr/bin/env python3
"""リアルアフィリエイト稼働マニュアルの標準テンプレート（レイアウト見本）を生成する。

Huchaフォーマット（13.333×7.5in）の上に、稼働マニュアル用の11ページ構成を載せたもの。
ロゴはFPRを使用し、Huchaロゴ・Hucha名義・コピーライトは出さない（CLAUDE.md 参照）。

FPRロゴはリポジトリに置いていないため、Google Drive の既存 pptx から抽出して
fpr.png として同じ場所に置いてから実行する（抽出方法は CLAUDE.md に記載）。
実案件の単価・承認率・クライアント名はこのファイルに書かないこと。
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from hucha_slides import Deck, PP_ALIGN, MSO_ANCHOR, BLUE, INK, GRAY, WHITE, M, CW

HERE = os.path.dirname(os.path.abspath(__file__))
FPR = os.path.join(HERE, 'fpr.png')
if not os.path.exists(FPR):
    sys.exit('fpr.png が見つかりません。CLAUDE.md の手順で抽出して配置してください。')

TOTAL = 11
d = Deck(total=TOTAL, year=2026, logo_dark=FPR, org='', copyright='')


# ── 01 表紙（FPRロゴは右上・指標カード3枚）
s = d._new()
d.box(s, 0, 0, 0.17, 7.5, fill=BLUE)
d.logo(s, dark=True, x=11.28, y=0.46, w=1.30)
d.txt(s, M + 0.15, 1.92, 8.0, 0.26, [[('REAL AFFILIATE  /  OPERATION MANUAL', {'spc': 3.0})]],
      size=10, bold=True, color=BLUE)
d.txt(s, M + 0.15, 2.34, 11.0, 0.78, '〇〇〇〇（案件名）', size=30, bold=True, color=INK)
d.box(s, M + 0.15, 3.32, 2.2, 0.045, fill=BLUE)
d.txt(s, M + 0.15, 3.62, 10.8, 0.30,
      '既存の接点があるお客様へ、対面・LINE・SNS・メルマガを通じてご案内する成果報酬型キャンペーン',
      size=13, color=GRAY)
for i, (lab, val) in enumerate([('成果条件', '〇〇完了'), ('平均承認率', '〇〇%'), ('主要条件', '〇〇')]):
    cx = M + 0.15 + i * 3.45
    d.box(s, cx, 4.42, 3.15, 1.06, fill=WHITE, line=BLUE, lw=1.25, radius=0.06)
    d.txt(s, cx, 4.62, 3.15, 0.22, lab, size=10, color=GRAY, align=PP_ALIGN.CENTER)
    d.txt(s, cx, 4.90, 3.15, 0.38, val, size=19, bold=True, color=BLUE, align=PP_ALIGN.CENTER)
d.txt(s, M + 0.15, 5.76, 11.2, 0.22, '※ 締め日・お支払い条件　※広告主様の最新条件を必ずご確認のうえご案内ください',
      size=9, color=GRAY)
d.txt(s, M + 0.15, 6.40, 4.0, 0.24, '2026.00', size=10.5, color=GRAY)
d.txt(s, 13.333 - M - 2.0, 7.32, 1.55, 0.22, f'{TOTAL}ページ中1ページ', size=7.5,
      color=GRAY, align=PP_ALIGN.RIGHT)

# ── 02 案件概要（特徴カード4枚＋成果発生フロー）
s = d.content('〇〇〇〇とは', eyebrow='OVERVIEW')
y = d.lead(s, '案件を一言で表すリード文を置きます。')
y = d.body(s, ['補足の説明を2行程度で。誰に、どういう文脈でご案内すべき案件かを明記します。',
               '訴求の中心になる要素をここで示します。'], y)
y = d.cards(s, y + 0.10, [('特徴①', '説明文を1〜2行で。'), ('特徴②', '説明文を1〜2行で。'),
                          ('特徴③', '説明文を1〜2行で。'), ('特徴④', '説明文を1〜2行で。')], h=1.30)
d.txt(s, M, y + 0.02, CW, 0.28, '成果発生までの流れ', size=12, bold=True, color=INK)
y = d.flow(s, y + 0.42, ['ご案内\n（対面・LINE・SNS等）', 'WEBフォームで\nお申込み',
                         '審査・確認\n（広告主様にて実施）', '成果発生'], h=0.80)
d.note(s, y + 0.06, '※ お客様に必ず先にお伝えすべき条件（費用等）があればここに赤字で明記します。', tone='red')

# ── 03 ターゲット層（表＋横棒グラフ＋声かけのポイント）
s = d.content('ターゲット層', eyebrow='TARGET')
y = d.lead(s, '4つの層に共通するニーズを一文で示します。')
y = d.table(s, y + 0.06, [2.5, 3.5, 3.8, 1.4], [
    ['ターゲット', '具体的な属性', 'ニーズ・課題', '期待度'],
    ['ターゲット①', '属性の説明', 'ニーズの説明', '★★★★★'],
    ['ターゲット②', '属性の説明', 'ニーズの説明', '★★★★★'],
    ['ターゲット③', '属性の説明', 'ニーズの説明', '★★★★'],
    ['ターゲット④', '属性の説明', 'ニーズの説明', '★★★'],
], rh=0.42, aligns=[PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.CENTER])
d.txt(s, M, y + 0.22, 5.0, 0.28, '想定ターゲット比率', size=12, bold=True, color=INK)
d.bar_chart(s, y + 0.60, [('ターゲット①', 35), ('ターゲット②', 30), ('ターゲット③', 20),
                          ('ターゲット④', 15)], h=1.55, unit='%', x=M, w=6.1, label_w=1.9)
d.txt(s, 7.35, y + 0.22, 5.0, 0.28, '声かけのポイント', size=12, bold=True, color=INK)
d.box(s, 7.35, y + 0.60, 5.23, 1.55, fill=None, line=None)
d.box(s, 7.35, y + 0.60, 5.23, 1.55, fill=None, line=None)
d.txt(s, 7.55, y + 0.60, 4.83, 1.55,
      ['「最初のひと言」をそのまま書きます。', '',
       '※ どこから会話に入るか、何を避けるかを注記します。'],
      size=10.5, color=INK, space=1.45, anchor=MSO_ANCHOR.MIDDLE)
d.note(s, y + 2.34, '※ ご案内を行わないケースを赤字で明記します。', tone='red')

# ── 04 トスアップの流れ（4つの質問＋CVフロー）
s = d.content('トスアップの流れ', eyebrow='PROCESS')
y = d.lead(s, '4つの質問で興味づけを行い、自然にご提案へつなげます。')
y = d.steps(s, y + 0.06, [
    ('① 現状把握', '「現状をうかがう質問」'),
    ('② 理由の深掘り', '「理由をうかがう質問」'),
    ('③ 予定の確認', '「今後の予定をうかがう質問」'),
    ('④ 興味づけ', '「ギャップを提示する一言」'),
])
d.note(s, y, '※ 既存のお知り合い・ご友人・お客様との会話の中で、①〜④を順に投げかけます。')
d.txt(s, M, y + 0.42, 5.0, 0.28, '成果発生の条件（CVフロー）', size=12, bold=True, color=INK)
y = d.flow(s, y + 0.80, ['ヒアリング完了', 'WEBフォーム入力', '審査・確認', '成果発生'], h=0.72)
y = d.callout(s, y + 0.10, '結果をお約束しない旨を明記します。', tone='red')
d.txt(s, M, y + 0.04, CW, 0.26, '承認率に直結する要点を一文で。', size=11, bold=True, color=BLUE)

# ── 05 トークスクリプト（1/2）＝ ①〜③
s = d.content('トークスクリプト（1/2）', eyebrow='SCRIPT')
y = d.lead(s, 'どこから会話に入るかを一文で示します。')
y = d.script_box(s, y - 0.06, '① 現状把握', ['「現状をうかがう質問をそのまま書きます」'])
y = d.script_box(s, y, '② 理由の深掘り', ['「理由をうかがう質問」', '　→ この質問で何を掴むかを書きます。'])
y = d.script_box(s, y, '③ 予定の確認', ['「今後の予定をうかがう質問」', '　→ この質問で何を掴むかを書きます。'])
d.txt(s, M, y + 0.04, 2.6, 0.28, '質問の狙い', size=12, bold=True, color=INK)
y = d.chips(s, y + 0.36, ['狙い①', '狙い②', '狙い③', '狙い④'], ink=BLUE, line=BLUE, size=11)
d.note(s, y + 0.04, '※ この段階で触れない話題があれば明記します。', tone='red')

# ── 06 トークスクリプト（2/2）＝ ④＋クロージング
s = d.content('トークスクリプト（2/2）', eyebrow='SCRIPT')
y = d.script_box(s, 1.02, '④ 興味づけ（ギャップの提示）',
                 ['「相場と実際の差を、自己開示の形で提示する一言」',
                  '「そこから商材の説明へ自然につなげる一言」', ''])
y = d.script_box(s, y, 'ご提案・クロージング',
                 ['「持っておく価値をお伝えする一言。結果はお約束しない」',
                  '「お申込み方法と、注意点をお伝えする一言」', ''])
d.txt(s, M, y + 0.04, 5.0, 0.28, 'ターゲット別 アプローチ例', size=12, bold=True, color=INK)
d.table(s, y + 0.42, [2.9, 8.9], [
    ['ターゲット', 'アプローチ例'],
    ['ターゲット①', '「そのターゲットに響く一言」'],
    ['ターゲット②', '「そのターゲットに響く一言」'],
    ['ターゲット③', '「そのターゲットに響く一言」'],
    ['ターゲット④', '「そのターゲットに響く一言」'],
], rh=0.34, aligns=[PP_ALIGN.LEFT, PP_ALIGN.LEFT])

# ── 07 NGワード集（ヘッダは黒・NGワードは赤）
s = d.content('NGワード集', eyebrow='NG WORDS')
from hucha_slides import RED
y = d.lead(s, '以下の表現は絶対に使用しないでください。', color=RED)
y = d.table(s, y + 0.06, [3.3, 4.6, 3.9], [
    ['NGワード', '理由', '言い換え例'],
    ['「NG表現①」', '規約・法令上の理由を簡潔に', '「言い換えた表現」'],
    ['「NG表現②」', '規約・法令上の理由を簡潔に', '「言い換えた表現」'],
    ['「NG表現③」', '規約・法令上の理由を簡潔に', '「言い換えた表現」'],
    ['「NG表現④」', '規約・法令上の理由を簡潔に', '「言い換えた表現」'],
], rh=0.72, aligns=[PP_ALIGN.LEFT] * 3)
d.callout(s, y + 0.24, '最も重要な一線を一文で示します。')

# ── 08 禁止事項（表＋適切な表現例）
s = d.content('禁止事項', eyebrow='PROHIBITED')
y = d.lead(s, '違反が判明した場合の措置を一文で示します。', color=RED)
y = d.table(s, y + 0.06, [3.6, 8.2], [
    ['禁止事項', '詳細'],
    ['禁止事項①', '詳細の説明'],
    ['禁止事項②', '詳細の説明'],
    ['禁止事項③', '詳細の説明'],
    ['禁止事項④', '詳細の説明'],
], rh=0.46, aligns=[PP_ALIGN.LEFT, PP_ALIGN.LEFT])
d.txt(s, M, y + 0.26, 4.0, 0.28, '適切な表現例', size=12, bold=True, color=INK)
oy = y + 0.66
for i in range(3):
    d.txt(s, M + 0.10, oy, 0.32, 0.28, '○', size=11, color=BLUE, anchor=MSO_ANCHOR.MIDDLE)
    d.txt(s, M + 0.46, oy, CW - 0.5, 0.28, f'「適切な言い回しの例 {i + 1}」', size=11,
          color=BLUE, anchor=MSO_ANCHOR.MIDDLE)
    oy += 0.40

# ── 09 Q&A集（5問）
s = d.content('Q&A集（想定質問と回答）', eyebrow='Q & A')
d.qa(s, 1.02, [(f'想定される質問 {i + 1}', '回答を1〜2行で簡潔に記載します。') for i in range(5)])

# ── 10 運用ルール・お支払い条件
s = d.content('運用ルール・お支払い条件', eyebrow='OPERATION')
y = d.lead(s, '運用上いちばん重要な期日を一文で示します。')
y = d.table(s, y + 0.06, [3.6, 8.2], [
    ['項目', '内容'],
    ['対象商材', '商材名・主要条件'],
    ['平均承認率', '〇〇%'],
    ['締め日・お支払い', '〇日締め ／ 〇月末お支払い'],
    ['想定件数の提出期日', '提出期日'],
], rh=0.46, aligns=[PP_ALIGN.LEFT, PP_ALIGN.LEFT])
y = d.callout(s, y + 0.22, '取れ漏れ（トラッキング漏れ）の取り扱いを明記します。')
d.txt(s, M, y + 0.14, 4.0, 0.28, '否認条件（全項目）', size=12, bold=True, color=INK)
y = d.chips(s, y + 0.54, ['否認条件①', '否認条件②', '否認条件③', '否認条件④', '否認条件⑤'])
y = d.chips(s, y, ['否認条件⑥', '否認条件⑦', '否認条件⑧', '否認条件⑨', '否認条件⑩'])
d.note(s, y + 0.08, '※ 遡って否認・成果取消の対象となる旨を明記します。', tone='red')

# ── 11 まとめ
s = d.content('まとめ', eyebrow='SUMMARY')
y = d.bullets(s, [f'まとめの要点 {i + 1}' for i in range(4)], 1.10, gap=0.46)
d.txt(s, M, y + 0.16, 4.0, 0.28, '稼働時の注意事項', size=12, bold=True, color=INK)
ny = y + 0.56
for i in range(3):
    d.txt(s, M + 0.10, ny, CW - 0.2, 0.28, f'※　注意事項 {i + 1}', size=10.5, color=GRAY,
          anchor=MSO_ANCHOR.MIDDLE)
    ny += 0.34
d.txt(s, M, ny + 0.16, 4.0, 0.28, '否認条件', size=12, bold=True, color=INK)
ny = d.chips(s, ny + 0.56, [f'否認条件{i + 1}' for i in range(5)])
d.callout(s, ny + 0.10, '締めのメッセージを一文で。')

out = os.path.join(HERE, 'リアルアフィ稼働マニュアルテンプレート.pptx')
d.save(out)
print('saved:', out, d.n, 'slides')
