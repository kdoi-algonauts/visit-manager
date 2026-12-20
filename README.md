# 面会管理 v0.23.1 — 開発プレビュー

## Windowsでのセットアップと更新

1. [setup.cmd](https://github.com/kdoi-algonauts/visit-manager/blob/main/setup.cmd) を「Download raw file」で保存し、面会管理を置きたい書き込み可能なフォルダーに移します。
2. 全員が面会管理を閉じた状態で、`setup.cmd` をダブルクリックします。GitやPythonのインストールは不要です。
3. 画面の質問に答えます。ふつうは Enter と番号だけで終わります。

```
  場所    : C:\面会管理\
  いまの版: なし（はじめてのセットアップ）

最新版 v0.24.0 にします。よろしいですか？ [Y/n]:          ← Enter で最新版

はじめてのセットアップです。どちらで始めますか？         ← 初回（db がないとき）だけ
  1) お試し（架空の入居者・予約が入ります。本番には使いません）
  2) 本番（入居者・予約は空です。あとで登録します）
番号を入力してください: 2

この内容で作成します。
  版      : v0.24.0
  データ  : 本番（空のデータ）
  場所    : C:\面会管理\
始めますか？ [Y/n]:                                       ← Enter で開始
```

- `[Y/n]` は Enter だけで「はい」、`[y/N]` は Enter だけで「いいえ」です。番号や y/n 以外を入れると、同じ質問をもう一度出します。
- 「最新版にしますか？」で n を選ぶと、版の一覧から選べます。いまより古い版を選ぶと確認が出ます（新しい版で追加した設定を古い版が読めないことがあるため）。
- お試しを選ぶと、架空の予約の日付を今週に合わせて入れます。本番では、`sample_data` の例を参考に入居者管理・日時管理・制約設定を確認し、各画面で「DB保存」を押してください。
- 最後の「始めますか？」で n を選ぶと、何も変更せずに終わります。

完了したら `面会管理.xlsm` を開きます。試用後に本番を始める場合は、別の空フォルダーに `setup.cmd` だけをコピーして、「本番」を選びます。

更新時も同じ場所の `setup.cmd` を使います。いまの版が表示されるので、最新版でよければ Enter を押します。既存の `db` には書き込まず、旧ブックは日時付きの名前で残します。CSVの不足・列順違い・必須設定の不足は更新を中止します。事前にDBをバックアップしてください。

- 作成した版は同じフォルダーの `.visit-manager-version` に記録します。
- 版の一覧を取得できないとき（ネットワーク制限など）は、版を直接入力できます。
- 管理者が版を決めて実行するときは、コマンドプロンプトで `setup.cmd v0.24.0` のように指定します（最後の確認は出ます）。開発中の `setup.cmd main` は確認前の変更を含むため、お試し用のフォルダーだけで使ってください。

管理者向けの注意点として、スクリプトは選んだ版のコードをGitHubから取得して実行します。取得した `VERSION` がタグと一致しない場合は中止します。配布元と [CHANGELOG](CHANGELOG.md) の更新内容を確認してから選んでください。Excelの「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」が作成時に必要です。設定を自動変更する処理はありません。組織の管理者が作成後に設定を元に戻してください。利用者のPCで作成を許可できない場合は、管理者が作成したブックを配布してください。

## 氏名検索

受付の氏名欄では、漢字、全角カタカナ、ローマ字を組み合わせて検索できます。例として「ヤマダ」は山田姓の候補、「ヤマダタロウ」「山田 タロウ」「ヤマダ taro」はサンプルの山田太郎に一致します。姓と名は空白で区切って逆順でも検索できます。入力をEnterで確定すると、1名の場合はその人の予約状況を表示します。複数の場合は氏名欄の下に先頭4名までボタンを表示します。所属・状態を確認して選んでください。全候補は氏名欄の▼から選べます。

入居者管理のC列「氏名カタカナ」に確認済みの読みを入力してDB保存します。姓と名の間の全角・半角スペースは任意です。空欄でも漢字・ローマ字の検索は利用できます。

## 続柄と人数の設定

「制約設定」で値を編集し、「DB保存」を押すと選択肢が更新されます。

| キー | 初期値 | 用途 |
|---|---|---|
| `relationship_options` | 配偶者&#124;子&#124;孫&#124;兄弟姉妹&#124;親族&#124;友人&#124;その他 | 半角の縦線で区切り、表示順に指定 |
| `max_visitors` | 3 | 看取りを含む1組あたりの人数上限 |
| `affiliations` | 従来&#124;ユニット | 所属の候補。入居者管理・日時管理の選択肢と検証に使う（任意。ない場合は従来・ユニット） |

例えば `家族|友人|その他` と指定すると、その順で3項目が並びます。空の項目、重複、項目の前後の空白は使えません。既存の履歴はそのまま残ります。予約を変更する際は現在の設定に合う続柄・人数を選び直してください。

## 手動で配置する場合の注意

アプリと同じフォルダの `db/` に4つのCSVを置きます。試用時は空の専用フォルダに `sample_data/` を `db/` としてコピーします。CSVの列名と列順は [現行の定義](schema/schema.json) に合わせてください。制約設定は [visit_policy.csv](sample_data/visit_policy.csv) の7キーが必要です（`affiliations` は任意）。旧形式の自動変換は行いません。

- 起動後は本日の予定で組数・予定人数・来訪済・未到着・要確認・来訪なしを確認できます。前日以前の未確定は別集計です。
- 「受付へ」から氏名を検索します。予約日時の候補には続柄と人数も表示します。「予約を変更」で元の内容を引き継ぎ、日時や人数を修正できます。「変更を確定」を押すまでは元予約が残ります。「変更をやめる」で検索結果に戻ります。
- 変更中は「変更を確定」と「変更をやめる」が並びます。確定ボタンが灰色のときは日時・続柄・人数と予約判定を確認してください。
- 予約自体を取り消すには、受付で予約日時を選び「予約をキャンセル」を押します。氏名と日時を確認して「はい」を選ぶと取消が保存されます。来訪実績は「本日の予定」で記録します。
- 予約可能期間の左側は最短日、右側は受付期限です。期限当日の空きは希望日の一覧で確認してください。最短日は最大30日分を探索します。
- 希望日の時間枠一覧は受付の27行目からです。残り組数があっても受付制約により予約できない場合があるため、判定列を確認してください。
- 月間カレンダーは未を優先し、済を日別件数にまとめます。済の詳細は全件一覧に残ります。Excelでは予約セルを選ぶと5行目にも続柄・人数が表示されます。
- 月間カレンダーの「今月」は当月1日から末日、「今日に戻る」は今日から1か月間を表示します。
- 受付組数は従来どおり `visit_schedule.csv` の各 `slot` の `capacity` で管理します。サンプルは全枠1組です。
- `schema/workflow.json` は状態コード・表示名、主要な受付セル、各DBの行数上限（`limits`）の共通定義です。変更したら `python3 src/schema_sync.py` を実行し、画面数式と入力制約も確認してください。行数上限はVBAとCalcアダプターに反映され、`src/build.mjs` と `src/formulas.json` の範囲が一致しない場合は `--check` が失敗します。`src/build-windows.ps1` と `src/build_libreoffice.py` の範囲は手で合わせてください。

## 基本方針
- 利用者はExcelまたはLibreOffice Calcの入口画面を開く。Pythonを別途インストールする必要はない設計。
- DBは共通のCSV。業務上の判定は共通の表計算式（src/build.mjs と src/formulas.json）。
- UIとCSV入出力は製品ごとに生成する。同一のXLSM内で両方のマクロを自動切替する設計ではない。Windows ExcelはVBA/COM、CalcはネイティブUNO APIを使用する（CalcのPythonスクリプトプロバイダーが必要）。
- マクロの役割は入出力、DB編集・保存、予約の登録・変更・キャンセル、来訪実績の記録・訂正、画面遷移に限定。

## 現時点の成果物・制限
- dist/面会管理_template.xlsx：架空データによる閲覧・判定デモ。マクロは未埋込、入力に応じて判定するがCSVへの書き戻し不可。デモの参照行数は入居者100行、予約85行、その他DBは30行。
- src/build-windows.ps1：Windows Excel用XLSM生成ソース。開発PCにExcelが必要。Excelの「VBAプロジェクト オブジェクトモデルへのアクセスを信頼する」をビルド時にのみ有効化する。日本語Windowsでの検証を推奨。
- src/build_libreoffice.py：Calc用ODS生成ソース。開発PCのLibreOfficeとUNO Pythonが必要（例：Debian/Ubuntuのpython3-uno）。Calc実行にはLibreOfficeのPythonスクリプトプロバイダーが必要。環境により追加のLibreOfficeコンポーネントが必要。
- 実行環境のマクロセキュリティを尊重し、正規の信頼済みフォルダー／署名管理等で扱う。
- 各生成版の想定上限：入居者500名、日時200行、予約3000行。氏名検索・予約の先頭20件と、最大200件の時間枠を入口に表示。過去記録も行数に算入。

## DB
UTF-8 BOM CSV。db/は運用データ、sample_data/は開発テスト用。
- resident_master.csv: id, name, name_katakana（全角カタカナ、空欄可）, name_romaji（空欄可、検索用ローマ字）, affiliation, status。statusは alive / end_of_life / hospitalized / discharged / deceased。idは不変、同姓同名はIDで区別。
- visit_schedule.csv: id,date,day_of_week,start_time,end_time,affiliation,rule_type,capacity,description。日付と曜日は排他、どちらも空欄なら毎日。open=営業時間、slot=基本予約枠、closed=除外。open/closedの所属はALL可、slotは所属ごと。枠ごとの開始・終了により15/30/60分等を設定。定員はslotのみ、予約組数。
- visit_policy.csv: key,value,description。min_gap_days=3、gap_mode=clear_days、max_future_bookings=1、booking_horizon_days=90、booking_end_dateは空欄。日数と固定最終日を併用すると早い方が予約期限です。clear_daysは丸3日空ける（15日実施なら19日以降）、date_differenceは日付差3日（18日以降）。
- visit_reservations.csv: 予約ID、入居者ID、氏名（予約時の参考情報）、面会日、開始・終了、予約時所属、続柄、人数、status（booked/completed/cancelled/no_show）、changed_from_id、confirmed_at。取消も履歴に残す。
- 所属は制約設定の `affiliations`（半角 | 区切り、`ALL` は使用不可）で設定する。キーがない場合は「従来」「ユニット」。予約CSVの予約時所属は履歴として保持し、所属名を変えた後も読み込める。

## 判定
1. 対象者を氏名部分一致で検索、候補から氏名行選択。入院・退所・死亡は不可。
2. 看取りは予約可能期間内で有効な日時を指定し、通常の間隔・定員制限を免除します。
3. 通常：基本枠に厳密一致・営業時間内・除外なし・本日以降の予約数が上限未満・最終実施後の間隔を満たす・枠が満員でない。
4. 予約済と実施済を枠の占有とする（重複時間帯）。取消、来訪なしは除外。面会間隔は実施済みの日を使用。期限が過ぎた未確定予約は本日の予定に表示し、実績または来訪なしへ更新する。
5. 前日以前の未確定予約がある入居者は、「本日の予定」で済または来訪なしを記録するまで新規予約・予約変更ができない（看取りは除く）。未確定のままだと面会間隔と未来予約数の判定から漏れるため。

## 開発と配布
Gitには src/、schema/、tests/、sample_data/、README.md を管理。生成された実行用ODS/XLSMと実データはGit管理しない。ただし、clone直後にビルドできるよう架空データのみの生成用テンプレート dist/面会管理_template.xlsx は同梱する。
1. 開発者：判定式（`src/formulas.json`）は `src/build.mjs` が正本。式を変えたら Node だけで `node src/build.mjs --formulas-only` を実行して再生成し、`node src/build.mjs --check` で一致を確認する（artifact-tool は不要）。デモ用の `dist/面会管理_template.xlsx`（レイアウト・書式・入力規則・デモデータ）まで作り直すときだけ、`@oai/artifact-tool` が使える Node 環境で `node src/build.mjs` を実行する。Excel/Calc の生成時は formulas.json の式がテンプレートの式より優先されるので、式だけの変更ならテンプレートの再生成は不要。
2. Windows Excel版：PowerShellで ./src/build-windows.ps1（既存出力を置換する場合のみ -Force）。
3. Calc版：UNOが使用できるPythonで /usr/bin/python3 src/build_libreoffice.py。工程別の所要時間（ファイル読込、数式設定、範囲展開、UI、再計算、保存、マクロ埋込、合計）を表示する。
4. 生成された面会管理.xlsmまたは面会管理.odsとdb/を同階層に置く。一つの運用環境では一種類のUIを共有して使う。実データをデモCSVで上書きしない。
5. 使用者は生成済みUIだけを開く。DB読込状態がREADYであることを確認。
6. リリース：`VERSION`・`CHANGELOG.md`・README冒頭の版を更新したPRをmainにマージし、そのコミットにタグ `v` + VERSION（例 `v0.24.0`）を付ける（GitHubの「Releases」→「Draft a new release」でタグを作成、または `git tag v0.24.0 && git push origin v0.24.0`）。setup.cmd はこのタグだけを一覧に出し、タグと `VERSION` が違う版は取得を中止する。

## テストと運用

UNOが使える環境で次のコマンドを実行します。

```bash
python3 src/schema_sync.py --check
/usr/bin/python3 -m unittest discover -s tests
```

予約判定（面会間隔・過去未確定・未来予約数・満枠・看取り）をCalcで実際に計算して確かめるテストは、時間がかかるため既定では実行されません。判定式を変えたときに次で実行します。

```bash
VISIT_CALC_TESTS=1 /usr/bin/python3 -m unittest tests.test_judgment_calc
```

Excel版を改修したら、Windows版デスクトップExcelのある開発PCで次の結合テストも実行します。VBAの作成とマクロの実行が許可された環境が必要です。

```powershell
powershell -NoProfile -File tests/excel-reception.ps1
```

一時フォルダーに架空のCSVと新しいXLSMを作り、Excelで4つの候補ボタンの表示と登録マクロ、既存予約、希望日による時間枠の増減、看取りの開始・終了、続柄・人数、確定ボタンを検査します。運用中のブックやDBには触れません。利用者のセットアップではこのテストを実行しません。

排他制御・バックアップ・年別退避・実機確認は [運用手順](OPERATIONS.md)、変更履歴は [CHANGELOG](CHANGELOG.md) を参照してください。

### 固定パスへの配布
例: `~/visit-manager/面会管理.ods` と `~/visit-manager/db/`。
すでに信頼済みの既存フォルダーを使う場合は、その絶対パスを維持する。
更新時はUIを閉じ、実データをバックアップしてから src/、dist/、VERSION を更新。db/ は既存のものをそのまま使用する。
Calcは同じ場所で `/usr/bin/python3 src/build_libreoffice.py`、Excelは `powershell -File src/build-windows.ps1 -Force` で再生成する。
利用者にPythonをインストールする必要はない（Calc標準のPythonスクリプト機能が使える構成が必要）。
信頼済みフォルダーには本アプリと管理者が検証したファイルのみ配置する。
Gitには本番CSV、バックアップ、生成済みODS/XLSMを入れない。生成用XLSXテンプレートのみGitとリリースZIPに同梱する（実データを含めない）。

### Git clone直後の試用

初回のみ、db/ が存在しないことを確認して架空データを作る。`src/sample_db.py` は予約の日付を今週に合わせて週単位で移す。既存の運用DBには実行しない。

```bash
git clone https://github.com/kdoi-algonauts/visit-manager.git
cd visit-manager
if [ ! -e db ]; then python3 src/sample_db.py db; fi
/usr/bin/python3 src/build_libreoffice.py
```
