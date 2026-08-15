# CLAUDE.md

## リポジトリ概要

株式会社Hucha のコーポレートサイト（静的HTML）。ルート直下の `*.html` が各ページ、`assets/` に
CSS・JS・画像。ビルド工程はなく、HTMLを直接編集する。

**注意：本リポジトリは公開サイトとして配信される。** 単価・承認率・クライアント名などの商流情報を
含むファイルをコミットしないこと。稼働マニュアル等の成果物はリポジトリに置かず、ファイルとして
直接受け渡すか Google Drive に格納する。

---

# 資料作成要件（スライド作成の共通ルール）

**このリポジトリでの作業に限らず、ユーザーから依頼されたスライド・提案書・マニュアルの作成すべてに
適用する。** 以下は恒久的な指示であり、依頼のたびに確認しない。

## 1. ブランドカラー

| 用途 | HEX |
|---|---|
| 基調（黒） | `#000000` |
| 本文テキスト（墨） | `#221815` |
| ブランドネイビー | `#004E91` |
| background / 反転文字 | `#FFFFFF` |
| アクセント（藤） | `#BEAFC1` |

- 背景は**白ベース**、文字は**黒が基本**。
- 図表にはブランドカラーを使用してよい。
- **強調は赤または青のみ**（赤は警告・禁止事項、青は要点・肯定）。
- **グラデーション・影・AIっぽい装飾は一切使わない。** 日本政府・官公庁資料のような
  硬質でプロフェッショナルなトーンを保つ。

## 2. タイポグラフィ

- 漢字・ひらがな・カタカナ：**Meiryo UI**
- 英数字：**Segoe UI**
- python-pptx では run ごとに `a:latin` / `a:ea` / `a:cs` の `typeface` を明示指定する
  （`font.name` だけでは日本語字形に反映されない）。
- **3つに同じフォント名を入れないこと。** 和欧で振り分ける：

  | 要素 | typeface |
  |---|---|
  | `a:ea` | Meiryo UI（和文） |
  | `a:latin` / `a:cs` | Segoe UI（英数字） |

  こうすることで「ANA JCBカード」のように和欧が混在する run でも字種ごとに
  正しく切り替わる。3つとも Meiryo UI にすると和文中の英数字までMeiryo UIになる。

## 3. レイアウト・寸法

**Hucha名義の資料はすべて 13.333 × 7.5 in（960 × 540 pt / 16:9）に統一する。**
参考資料『人材開発支援助成金_Hucha』は 1440 × 810 pt だが、同じ16:9のため
2/3スケールでそのまま移植できる。PowerPoint標準の16:9であり、フォントサイズが
常識的な値に収まるためこちらを基準とする。

| 要素 | 位置・寸法 |
|---|---|
| 左右マージン | 0.75 in（コンテンツ幅 11.833 in） |
| ページタイトル | 上 0.23 in ／ 19pt Bold |
| アイブロウ（英字ラベル） | タイトル上・8.5pt Bold・ブルー・字間広め＋左に縦バー |
| タイトル下の青罫線 | y = 0.787 in ／ 太さ 2pt ／ **左端(x=0)から 9.15 in まで** |
| 本文開始 | y = 1.02 in |
| ロゴ | 左下（x 0.42 / y 6.85 / 幅 0.95 in） |
| コピーライト | 最下部中央・8pt |
| ノンブル | 右下・7.5pt・「◯ページ中◯ページ」 |

- **余白を十分に確保し、視認性を最優先**する。要素を詰め込まない。
- 図やグラフを適宜作成し、文章だけで説明しない。
- ロゴは資料の隅に配置し、**背景を透過**させる。背景色に応じて種類を使い分ける。
- 参考資料の右上にあるグラデーション円は**再現しない**（「装飾・グラデーション排除」の
  要件が優先される）。

## 4. コンテンツ量のガイドライン

- 1スライドの箇条書きは**最大4〜5項目**
- 表は**最大5行×5列**
- 長文は簡潔に要約する
- 図表のサイズは適切に縮小する
- 収まらない場合は**2スライドに分割**する

## 5. ロゴの使い分け

| 資料の種別 | 使用ロゴ |
|---|---|
| リアルアフィリエイト稼働マニュアル | **FPRロゴのみ**（Huchaロゴは使用しない） |
| 上記以外（Hucha名義の提案書・社内資料など） | Huchaロゴ |

- 明るい背景 → 濃色ロゴ `assets/logo-dark.png`
- 暗い背景 → 白ヌキロゴ `assets/logo-white.png`
- いずれも透過PNG。
- FPRロゴはリポジトリに置いていない。Google Drive の
  「リアルアフィリエイト稼働マニュアル」フォルダ内の既存 pptx から抽出する：

  ```python
  from pptx import Presentation
  for s in Presentation(src).slides:
      for sh in s.shapes:
          if sh.shape_type == 13:  # PICTURE
              open('fpr.png', 'wb').write(sh.image.blob)
  ```

  抽出できるのは白背景のJPEG。暗い背景に載せる場合は、白画素を透過・墨文字を白・
  青マークを明るい青に置換した白ヌキ版を生成して使う。

## 6. 参照フォーマット

デザインの拠り所となる既存資料。新規作成時はまず該当フォーマットを読み込んで踏襲する。

- **Huchaフォーマット（統一版）** — `tools/slides/hucha_slides.py` に実装済み。
  新規作成時はこのモジュールを使い、レイアウトを手組みしないこと。
  レイアウト見本は `tools/slides/Huchaスライドテンプレート.pptx`、
  生成コードは `tools/slides/make_template.py`。

  ```python
  import sys; sys.path.insert(0, 'tools/slides')
  from hucha_slides import Deck, PP_ALIGN, BLUE, RED

  d = Deck(total=12, year=2026)          # total は先に確定させる（フッターに使うため）
  d.title_slide([...], subtitle=..., eyebrow=..., date=...)
  d.section(1, '章タイトル', '説明')
  s = d.content('ページタイトル', eyebrow='BUSINESS', note='CONFIDENTIAL')
  y = d.lead(s, 'リード文')             # 下に青のアンダーラインバー
  y = d.bullets(s, [...], y)            # 青の四角ビュレット
  d.cards(s, y, [(見出し, 本文), ...])   # 角丸の枠線カード
  d.table(s, y, [列幅...], [[行...]])    # ヘッダ青地・白文字
  d.flow(s, y, [...])                   # → 連結・最終ステップのみ青反転
  d.bar_chart(s, y, [(ラベル, 値), ...]) / d.column_chart(...)
  d.callout(s, y, '強調文', tone='blue'|'red')
  d.note(s, y, '※ 注記')
  d.save('out.pptx')
  ```

  各メソッドは次の要素のy座標を返すので、積み上げて配置する。
  `text_w(text, size)` で描画幅を概算できる（はみ出しの自己点検用）。

- **リアルアフィリエイト稼働マニュアル（FPR版）** — 『キレイライン矯正 稼働マニュアル』
  10×5.625in（16:9）。`#004E91` / `#221815` / `#F2F2F2` / `#CCCCCC` / `#CC0000`。
  タイトル＋細罫線＋右上FPRロゴ＋右下ノンブルの共通ヘッダ。ネイビーヘッダのテーブル、
  STEPカード、グレーのスクリプトボックス、キーワードチップ、Q/Aバッジ、
  「→」連結フロー（最終ステップのみネイビー反転）。
  標準構成：表紙／案件概要／ターゲット層／トスアップの流れ／トークスクリプト(1-2)／
  NGワード集／禁止事項／Q&A集／まとめ。

---

# スライド生成の作業手順

`python-pptx` で生成し、**必ずPDFに変換して全ページを目視確認してから納品する。**
テキストの折り返し・図形の重なりはコード上では検出できない。

```bash
pip install python-pptx
apt-get update && apt-get install -y libreoffice-impress poppler-utils
soffice --headless --norestore --convert-to pdf deck.pptx
pdftoppm -png -r 80 deck.pdf page      # 生成された page-NN.png を Read で確認
```

- この環境の LibreOffice は初期状態では **core/common しか入っておらず**、Impress が無いため
  pptx を読み込めない（`Error: source file could not be loaded`）。上記の追加インストールが必要。
- python-pptx の run テキストに `\n` を入れても段落として扱われず行揃えが崩れる。
  改行は段落に分割すること。
- 納品は pptx と PDF の両方。
- この環境には Meiryo UI が無く、LibreOffice が不適切なフォントで代替してPDFの日本語が
  崩れる。日本語フォントを入れ、Meiryo UI のエイリアスを張ってから変換すること：

  ```bash
  apt-get install -y fonts-noto-cjk
  mkdir -p /root/.config/fontconfig && cat > /root/.config/fontconfig/fonts.conf <<'EOF'
  <?xml version="1.0"?><!DOCTYPE fontconfig SYSTEM "fonts.dtd">
  <fontconfig>
    <match target="pattern"><test name="family"><string>Meiryo UI</string></test>
      <edit name="family" mode="assign" binding="strong"><string>Noto Sans CJK JP</string></edit></match>
  </fontconfig>
  EOF
  fc-cache -f
  ```

  pptx側の指定はあくまで Meiryo UI のままで、PowerPoint で開けば正しく表示される。
  字形を厳密に確認したいときは PowerPoint からの書き出しを案内する。

# 事実確認

外部サイト（広告主の公式ページ等）はプロキシで遮断されることがある。一次情報を取れなかった
数値・条件は**推測で書かない**。「要確認」と明示し、確認先をユーザーに伝える。
