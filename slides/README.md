# AFODS／UFRM 事業戦略サマリー（スライド）

Word 2ファイルの内容を、既存デッキ『AFODS／UFRM 資本政策シミュレーション』の
スライドフォーマットに載せ替えて再構成した全30ページの資料。

## 成果物

| ファイル | 内容 |
| --- | --- |
| `AFODS_UFRM_事業戦略サマリー.pptx` | 編集可能な本体（PowerPoint） |
| `AFODS_UFRM_事業戦略サマリー.pdf` | 配布用PDF（Linux上のLibreOffice出力によるプレビュー） |
| `src/deck.py` | 版面・配色・級数の共通ライブラリ |
| `src/build.py` | ページ内容の定義と生成スクリプト |

## 原典

- `AFODS_UFRM_Global_Market_Commercial_Strategy_Report_JP_v1_3_PreRevenue.docx`
- `AFODS_UFRM_Startup_Strategy_JP_v3_3_PreRevenue_Execution_FINAL_2026.docx`

## 版面仕様（参照PDFから実測）

- スライド 720 × 405 pt（16:9）／左右マージン 36 pt・版面幅 648 pt
- 章ラベル 11 pt Bold（紺）／大見出し 19 pt Bold／リード文 12 pt
- 紺のルール 2.2 pt ＋ 灰のヘアライン 0.7 pt（上端 59.0 pt）
- 本文領域 99.0 〜 366.0 pt／フッタ罫線 370.1 pt
- 配色：紺 `#004E91`／赤 `#C00000`／本文 `#1A1A1A`／灰 `#666666`
  ／罫線 `#D9D9D9`／淡灰 `#F5F5F5`／淡青 `#EDF2F8`
- 書体：和文（日本語）Meiryo UI／欧文（英数字）Segoe UI
  - 全ランの `a:ea` に Meiryo UI、`a:latin` に Segoe UI を指定
  - `a:endParaRPr` にも同じ指定を入れ、追記した文字も和欧混植を保つ
  - `theme1.xml` の majorFont／minorFont と `script="Jpan"` も同じ書体に統一
  - 同梱PDFはLinux上のLibreOffice出力のため Noto Sans CJK で代替描画されている。
    Meiryo UI／Segoe UI が入った環境でPPTXを開けば指定どおりに表示される

## 生成方法

```bash
pip install python-pptx
python3 src/build.py          # pptx を出力し、版面落ちを警告
```

`src/deck.py` の `table()` は各セルの文字幅を em 単位で推定して行高を決めるため、
表内の文字が枠に潜ったり、フッタ罫線を踏んだりしない。
`build.py` は生成時に本文領域の下限（366 pt）超過を `WARN` として報告する。
