# SlideNarratorJP

SlideNarratorJPは、PowerPoint講義資料から日本語の音声付きオンデマンド教材を生成するPython/uvプロジェクトです。GitHub CopilotなどのAIエージェントと連携して講義台本を作成・精査し、教員が確認・修正した `narration.md` を正本として扱います。Pythonパッケージ名とCLIコマンドは `slidenarrator` です。現在の開発版にはv1.1.0第1段階の変更が含まれますが、v1.1.0は未リリースです。

**現段階はmacOS専用です。** Windows対応は今後の課題であり、まだサポートしません。Linux対応はv1.1.0の対象外です。

**English:** SlideNarratorJP creates narrated PowerPoint lectures with Copilot-assisted scripts. The unreleased v1.1.0 development version uses VOICEVOX for Japanese and macOS `say` for English passages. Currently only macOS is supported.

## 特徴

- PPTXからスライドのテキスト、座標、埋め込み画像、GIF、既存ノートなどを抽出します。
- 既存ノートを尊重し、不足する台本はCopilotが作成して教員が確認します。
- 日本語はVOICEVOX、指定した英文はmacOS標準の `say` を使い、1スライドにつき1 WAVを生成します。
- 標準のケースBでは、教員確認済みの日本語台本をCopilotが文脈に沿ってひらがなへ変換し、不要な単語間スペースを入れず一文ずつ合成します。ケースC（漢字かな交じり文＋発音補正）も選択できます。
- 発音辞書とページ単位の音声キャッシュを利用し、確定した日本語台本を出力PPTXの発表者ノートに保存します。
- 入力PPTXを変更せず、音声の実測時間に基づいて自動ページ送りを設定します。

## 動作環境とインストール

- macOS、Python 3.12以上
- [uv](https://docs.astral.sh/uv/)
- Copilot Skillを利用できるVS CodeとGitHub Copilot
- [VOICEVOX](https://voicevox.hiroshiba.jp/)（既定API: `http://127.0.0.1:50021`）
- 英文音声にはmacOS標準の `say` と `afconvert` を利用します。既定の英語話者はSamanthaです。

```sh
git clone https://github.com/shintaromori/SlideNarratorJP.git
cd SlideNarratorJP
uv sync --locked
```

VOICEVOXを起動し、ローカルAPIに接続できることを確認します。エンジンのURLや話者などは `config.toml` で設定できます。

```sh
curl http://127.0.0.1:50021/version
```

本体はスライドのPDF変換や画像レンダリングを行いません。CopilotはPowerPointの実画面、Computer Use、MCPなど、利用可能な適切な手段で全スライドを視覚的に確認します。抽出したテキストや画像はその補助であり、視覚的な確認の代わりにはなりません。

## Copilot Skill

このプロジェクトをVS Codeで開くと、[`.github/skills/slidenarrator/SKILL.md`](.github/skills/slidenarrator/SKILL.md) と[v1.1.0正式仕様書](docs/SlideNarrator_v1.1.0_SPEC.md)をCopilotの講義制作に利用できます。Copilot Chatで `/slidenarrator` を実行するか、講義教材の生成を自然言語で依頼してください。

## 基本の使い方

| ディレクトリ | 役割 |
| --- | --- |
| `Input/` | 教員が用意した入力PPTX。原本は変更しません。 |
| `Output/` | 完成した音声付きPPTX。 |
| `Work/` | 講義ごとの解析結果、台本、音声、生成履歴。 |

1. 講義PPTXを `Input/` に置きます。複数ある場合は `--pptx` で対象を指定します。
2. Copilot Chatで `/slidenarrator` を実行し、講義教材の生成を依頼します。
3. `Work/<講義名>-<識別子>/narration.md` をVS Codeで確認・修正します。
4. 確認が終わったらCopilotに生成を指示します。
5. 完成したPPTXは `Output/` に保存されます。

手動でCLIを実行する場合:

```sh
uv run slidenarrator analyze
uv run slidenarrator status
```

`analyze` はスライド解析結果、埋め込み画像、台本Markdownの初期ファイルを `Work/` に作成します。PPTXの発表者ノートがある場合、初回に `narration.md` へスライドごとに抽出します。既存の台本や補正稿は再実行時に上書きしません。標準ケースBの入力先として `narration_kana.md` も作成します。Copilotは教員確認済みの `narration.md` からこのファイルを作成し、内容を照合してから合成します。既存のスペース付きケースA台本はケースBとして再利用せず、元ファイルや音声を保護して別のWork領域に作成します。取り込まれた台本や旧版の確認記録は自動承認されず、正本との照合後に `mark-kana-current` が必要です。

講義時間の目安は必要に応じて指定します。内容を不自然に引き延ばす指示にはなりません。

```sh
uv run slidenarrator analyze --target-minutes 20
```

## 台本Markdown

各Markdownは次の形式で、スライド番号とタイトルごとに区切ります。

```markdown
# 講義タイトル

## Slide 1: スライドタイトル

ここに確認済みの日本語講義台本を書きます。

## Slide 2: 次のタイトル

次のスライドの台本です。
```

- `narration.md` は日本語台本の正本です。既存ノートから抽出した台本もこのファイルで管理します。Copilotは確認済みの文章を勝手に書き換えません。
- 不足するページはCopilotが台本を作成・精査し、教員確認後に生成します。適切な既存ノートをそのまま利用する場合を除き、新規・修正台本は承認を記録します。
- 標準のケースBでは、`narration.md` を正本としてCopilotが文脈を踏まえた `narration_kana.md` を作ります。通常の日本語文は連続したひらがなで記述し、不要な単語間スペース、読点、改行を追加しません。意味、順序、必要な句読点、段落構成は維持します。
- 人名・専門用語・数値・数式・単位・コードは文脈に応じて読み上げ表記に変換します。発音辞書は特殊な読みやアクセントなど必要な箇所に使い、すべての用語を登録することは前提としません。英語の文章は既存の英語音声合成仕様に従います。
- 変換後は正本と照合し、読み間違い、欠落、内容の変更を確認・修正してから `mark-kana-current` を記録します。教員確認済みの `narration.md` は読み補正のために変更しません。
- ケースCは `--reading-mode japanese` または `[workflow] reading_mode = "japanese"` で選択できます。漢字かな交じり文を使い、必要なページでは `narration_speech.md` で読みを補正します。
- `narration_speech.md` には補正対象ページの**読み上げ文全体**を記述します。記載しないページには正本が使われます。補正稿と正本の対応を確認し、対象ページを `mark-speech-current` で記録します。どちらかを変更した場合は再確認・再記録が必要です。
- `narration_kana.md` は標準のケースB読み上げ台本です。単語間のスペースは発音辞書の適用や誤読防止に必要な場合だけ例外的に許容します。空白を単語境界に使うケースAとは、台本内容とキャッシュ識別情報で区別します。
- 英文音声が必要な文章は英語の綴りを保ちます。連続する2語以上の英字は英文候補として自動検出されるため、製品名などが誤判定された場合は日本語読みを補正稿または辞書に指定します。
- スライド見出し以外の本文は読み上げる文章として記述し、装飾記法や箇条書き記号は使わず、段落は空行で区切ります。
- 既存のひらがなノートは初回解析時に読み上げ台本へ取り込まれる場合があります。ケースBの規則に合うことを確認し、古いスペース付き台本をそのまま標準として使わないでください。
- `status` は一部の数式記号など補正が必要な表記を示し、未補正のページは生成を停止します。自動検出は網羅的ではないため、数値や専門用語を含めて読みを確認してください。

必要なら確認状態をCLIから記録できます。

```sh
uv run slidenarrator approve-scripts --pages 3,5
uv run slidenarrator mark-speech-current --pages 5  # 任意の補正稿を使う場合
```

## 音声生成・埋め込み

既定値はVOICEVOXの四国めたん・ノーマル（スタイルID `2`）、話速 `1.0`、音高 `0.0`、抑揚 `1.0`、音量 `1.0`、文末の間 `0.5` 秒、段落間 `1.2` 秒、スライド間 `1.0` 秒です。`config.toml` または実行時オプションで変更できます。

英文音声は`config.toml`の`[english_tts]`で設定します。既定のエンジンは`macos_say`、話者は`Samantha`、言語切り替え時の間隔は`0.25`秒です。英文部分はmacOS `say`で合成し、VOICEVOX音声に合わせてWAV形式と音量を整えて結合します。日本語のみのページには`say`を起動しません。

音声付きPPTXの表紙には、利用規約に従い、実際に使用した話者の `VOICEVOX:<話者名>` クレジットを表示します。利用前に、[VOICEVOXの利用規約](https://voicevox.hiroshiba.jp/term/)と[四国めたん等の音声ライブラリ利用規約](https://zunko.jp/con_ongen_kiyaku.html)を確認してください。話者を変更する場合は、使用する音声ライブラリの規約も確認してください。[VOICEVOX:四国めたん](https://voicevox.hiroshiba.jp/product/shikoku_metan/)

```sh
uv run slidenarrator synthesize
uv run slidenarrator synthesize --pages 2
uv run slidenarrator embed
uv run slidenarrator play --list
```

ケースBの音声は `Work/<講義>/audio/kana/<PPTX名>/`、ケースCは `Work/<講義>/audio/japanese/<PPTX名>/` にページごとに保存されます。v1.0.0のケースA音声がある `Work/<講義>/audio/<PPTX名>/` は保持され、新方式で上書き・再利用されません。同じ入力・実際の読み上げ台本・辞書・音声設定・方式の音声を再利用し、変更されたページだけを再生成します。ケースAとBは台本本文の違いでキャッシュを区別し、Cは方式と保存先も分けます。過去のWAVバージョンも `Work/<講義>/audio/versions/` に保持します。Workの中間生成物を自動削除するCLIはありません。

ケースCをコマンドごとに指定する場合、`status`、`synthesize`、`embed`、`play` のそれぞれに `--reading-mode japanese` を付けます。ケースBは既定のため通常は指定不要です。最終的な再生時間はWAVの実測値で確認します。

埋め込み時は、確認済みの日本語台本を出力PPTXの発表者ノートへ設定します。元PPTXは変更せず、Outputに存在するファイルも上書きしません。スライドショーの「タイミングを使用」と「ナレーションの再生」を有効にし、音声終了後のページ送り時間はWAVの実再生時間と `slide_pause` の合計にします。既存の `p:transition` は `mc:AlternateContent` のChoice/Fallbackを含めて更新し、クリックによるページ送りも有効にします。

`status` と `embed` は生成物の数、ノート、WAV埋め込み、PowerPointパッケージ、ページ送り時間を検証します。Mac版PowerPointでの実再生確認は別途必要です。

## 発音辞書

辞書はJSON形式でGit管理します。適用順は共通、分野別、講義別です。後のレイヤーは同じIDの項目を置き換えられます。

- `dictionaries/common.json`
- `dictionaries/disciplines/`
- `dictionaries/lectures/`

有効な分野別・講義別辞書は `config.toml` の `[dictionaries]` にパスを追加します。既定の共通辞書には次の4名を `confirmed`, `accent_type: 0` で登録しています。

```toml
[dictionaries]
common = "dictionaries/common.json"
discipline = ["dictionaries/disciplines/statistics.json"]
lecture = ["dictionaries/lectures/statistics-lecture-12.json"]
```

- アラン・チューリング
- ジョン・フォン・ノイマン
- ジョン・マッカーシー
- アーサー・サミュエル

`accent_type: null` の項目は警告してスキップしますが、教材生成を停止しません。未登録の専門用語・人名はCopilotが初期値を提案します。教員から修正指示があった場合は該当項目を更新して `confirmed` にします。VOICEVOX辞書との不一致は上書きせず、明示的な確認を求めます。

新しい読みを登録するには、共通辞書などの `entries` に項目を追加します。表層形と読みはカタカナ、別名は漢字かな交じり文を含む読み上げ台本で使用する表記を指定し、初期アクセントは `provisional` とします。読みとアクセントを確認した項目は `confirmed` に変更します。

```json
{
  "id": "sample-term",
  "surface": "データサイエンス",
  "pronunciation": "データサイエンス",
  "aliases": ["でーたさいえんす"],
  "accent_type": 0,
  "preview_accents": ["flat", "head", "tail"],
  "word_type": "PROPER_NOUN",
  "priority": 5,
  "status": "provisional"
}
```

既存項目の読みやアクセントを修正する場合は該当項目を編集し、ほかの確認済み項目を維持します。辞書の変更後は `uv run slidenarrator sync-dictionary` でVOICEVOXに反映します。同じ表層形に異なる設定がVOICEVOX側ですでに登録されている場合は同期が停止するため、対象項目をVOICEVOX側で確認・修正してから再同期してください。

複合語を複数のアクセント句として登録する場合は、親項目の読みを各句の連結にし、`accent_phrases` に句ごとのsurface・読み・accent_typeを指定します。必要な句間の区切りは辞書による置換で保持し、VOICEVOXユーザー辞書には各句を個別登録します。通常の日本語文に不要なスペースは入れません。

```json
{
  "surface": "ヤマダタロウ",
  "pronunciation": "ヤマダタロウ",
  "accent_type": null,
  "accent_phrases": [
    {"surface": "ヤマダ", "pronunciation": "ヤマダ", "accent_type": 0},
    {"surface": "タロウ", "pronunciation": "タロウ", "accent_type": 0}
  ]
}
```

```sh
uv run slidenarrator preview
uv run slidenarrator sync-dictionary
```

## アニメーション

アニメーションは解析時に検出して報告します。v1は既存アニメーションを削除・変更せず、音声開始遅延やアニメーション単位の分割も行いません。アニメーションにより音声開始が遅れたり途中で切れたりする可能性があります。同期制御とポインタ操作の自動化はv2以降の対象です。

## 開発・テスト

```sh
uv run python -m unittest discover -s tests -v
```

入力資料、生成PPTX、WAV、Work中間生成物はGit管理対象外です。ソース、設定、辞書、テスト、ドキュメント、Copilotスキルは管理対象です。

## ライセンス

SlideNarratorJP本体は[MIT License](LICENSE)で提供します。依存ライブラリ、VOICEVOX、四国めたんの音声ライブラリ、およびmacOS標準の `say`・Samanthaには、本体のMITライセンスとは別の利用条件が適用されます。[VOICEVOXの利用規約](https://voicevox.hiroshiba.jp/term/)、[四国めたん等の音声ライブラリ利用規約](https://zunko.jp/con_ongen_kiyaku.html)、[Appleのソフトウェア使用許諾契約](https://www.apple.com/legal/sla/)を確認してください。依存ライブラリの一覧は[第三者ライセンス情報](THIRD_PARTY_NOTICES.md)を参照してください。
