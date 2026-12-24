# CLAUDE.md

**case-export**：電子カルテの「手術予定表発行」から患者ごとの Excel を
`デスクトップ\症例ファイル\001.xls` から連番で保存する作業を自動化するツールの開発リポジトリ。
保存した Excel は麻酔記録システム AIMS-ν の術前患者リストの「一括登録」（または患者情報タブ「Excel ファイルから読み込む」）で使う。

もとの手作業（自動化の対象）：
1. 電子カルテの「手術依頼箋出力」ボタンを押す
2. 手術予定表発行ダイアログの患者一覧で、目的の患者を右クリック →「発行プレビュー」
3. その患者の Excel ファイルが Excel で開く
4. ファイル → 名前を付けて保存 → デスクトップ\症例ファイル に保存
5. これをその週の全患者分繰り返す

自動化の方式：手術予定表発行ダイアログを開くまで（1）は手で行う。その先の電子カルテは画面操作
（患者一覧は中の行を部品として取れないので座標で右クリックし、メニューは UI Automation で選ぶ）、
Excel は COM で電子カルテが開いたブックを SaveCopyAs する。院内端末で全患者分を自動で処理できる
ことを確かめた（第 3 段階）。

---

## Mandatory Rules for Claude Code
- Do NOT modify any files unless explicitly instructed.
- Do NOT refactor existing code unless clearly requested.
- Prefer minimal, localized changes over large improvements.
- Stability and existing behavior are more important than code cleanliness.

---

## File Modification Policy
- Only modify files explicitly listed by the user.
- If a file is not mentioned, do not touch it.
- Ask for confirmation before expanding the scope.

---

## Change Proposal Requirement

### 3-Step Approval Flow (MUST follow strictly)

**Step 1: Ask first — Do NOT jump to a detailed plan**
- When the user describes a task, first ask clarifying questions if needed.
- Do NOT immediately produce a detailed implementation plan or code changes.
- Your first response should be a brief summary of your understanding, NOT a full proposal.

**Step 2: Propose — Text only, NO tool calls**
- After the user confirms what they want, present your change proposal:
  - What will be changed
  - Why it is necessary
  - Potential risks or side effects
- This response MUST contain ONLY text. Do NOT call any tools (including AskUserQuestion) in the same response as the proposal.

**Step 3: Wait for explicit approval — Then implement**
- After presenting the proposal, wait for the user's next message.
- Only proceed with implementation after receiving a clear, non-empty approval (e.g., "OK", "進めて", "お願いします").
- If the user's response is empty, ambiguous, or unclear, ask again. Do NOT assume approval.

### Absolute Prohibitions
- NEVER combine a proposal and tool calls in the same response.
- NEVER begin implementation without explicit user approval in a separate message.
- NEVER treat an empty or auto-generated response as approval.
- NEVER produce a detailed implementation plan before understanding the user's request.

---

## 構成

| 場所 | 中身 |
|---|---|
| `main.py` | 本体（第 3 段階・自動、v0.3.0 からウィンドウのアプリ）。起動するとウィンドウ（tkinter）が開き、保存先（初めはデスクトップ\症例ファイル。「参照…」で選べる）を確かめて「開始」を押すと、保存先の前回の `NNN.xls` を件数を出して確かめてから（既定は「いいえ」）削除し、手術予定表発行ダイアログが手で開かれるのを待つ（開いていればそのまま使う）。患者一覧を 1 行目から座標で右クリック →「発行プレビュー」し、開いた Excel の書き込み完了を待って保存先の `NNN.xls` に SaveCopyAs し、ブックと Excel を閉じる。麻酔の欄（データシートの B14・C14）がちょうど「局所麻酔」の患者は保存せずに閉じ、番号を詰める。処理の始めに 1 行目を左クリックで選び、一覧の画面の色（横一列ごとに一番多い色）をメモリ上で読んで、区切り線から行の高さを、下の空き（ダークグレー）までの行数から人数を求め、その人数分だけ処理する（読み取れなければ半自動へ。直前に開いた患者と同じ内容が開いたら念のため止まる）。右クリックは「カーソルを一瞬借りる方法」で行う：本物のカーソルをその行へ移して ClipCursor で 1 点に固定し（長くても 1 秒）、患者一覧へ右クリックの知らせを送り（PostMessage）、メニューが出たら固定を外して元の位置に戻す。電子カルテは送った位置ではなく本物のカーソルの位置で行を決める（院内端末で確認。知らせを送るだけ・左クリックも送るのでは行が変わらない）ので、カーソルは借りる必要がある。ダイアログを前面に出さないので、処理中もマウスやほかの画面を使える。カーソルが手で動かされたら、マウスが止まるのを待ってやり直す（20 回で止める）。処理の始めに 2 行目で試し（青い行が移るかを色で確かめる）、使えないときや途中でメニューが出なくなったときはマウスで右クリックする方式に切り替え、その方式ではマウスが大きく動くと止まる。1 行目の位置は、ふだんは毎回マウスを置いて測り、`settings.json` は読みも作りもしない（週ごとにダイアログの大きさが変わり、記録した位置がかえって邪魔になるため）。`--settings` を付けて起動したとき（`main_settings.bat`）だけ、exe と同じフォルダの `settings.json` があれば使い、なければ測って記録する（拡大率が変わったら測り直す）。ダイアログに患者一覧が見つからないときも第 2 段階の半自動（Excel を見張って保存するだけ）に切り替える。選んだ保存先は exe と同じフォルダの `save_folder.txt` に記録し、`--settings` の有無にかかわらず次回も使う（「ふだんは exe の隣の設定を読まない」の例外。記録したフォルダがなくなっていたら既定に戻す。自動で作るのは既定の症例ファイルだけ）。v0.5.0 から、保存先の下の「保存し終えたら AIMS-ν で一括登録する」のチェック（`takefocus=0`。「開始」の前だけ変えられる。`_on_start` で `gui.bulk` に写す）を exe と同じフォルダの `aims_bulk_import.txt`（`on`／`off`。`off` のときだけ外す。ない・壊れていればあり）に記録して次回も使う（もう 1 つの例外。v0.4.x の `bulk_import.txt`・`anamnesis_url.txt` は読まない）。チェックがあり、自動処理を最後まで終えて（`auto_run` の for が break せずに終わった。戻り値の 3 つめ）1 件以上保存できたら、`start_aims_bulk` が AIMS-ν の入口のフォルダ（`%USERPROFILE%\.aims_nu\updater_config.json` の `local_folder`、読めなければ `C:\AIMS\AIMS-nu`）の `pre_op_list.exe --bulk-import` を `subprocess.Popen` で起動して待たない。AIMS-ν（`/workspace/python_dev_uv`、`pre_op_list.py` の `BULK_IMPORT_OPTION`）はログインのあと一括登録を確認なしで始める。`AIMS_NU_SKIP_UPDATE_CHECK` は付けない（付けると共有フォルダにつながらないときの確認も飛び、黙ってローカルに登録して Excel を消すため。更新を選んだ回は引数が落ちて一覧が開くだけ）。チェック → 最後まで終えたか → 1 件以上 → exe があるか、の順に見て、起動しないときは「術前患者リストを開いて『一括登録』を押してください」と出す。ウィンドウは別スレッドで動かし、処理（COM）はメインのまま：Tk はウィンドウのスレッドだけで作って閉じ、メインとは待ち行列と Event でやりとりする（ウィンドウのスレッドで pywin32・pywinauto・comtypes を読み込まない。起動の順は sys.frozen → 出力の差し替え → SIGINT → 拡大率 → COM → ウィンドウ）。1 行目を測るのはウィンドウにキーボードの操作がある状態で Enter、自動処理は「自動処理を開始」ボタンで始め、どちらもウィンドウが患者一覧に重なっていたら進まない。「中止」（半自動では「終了」）と × は `_thread.interrupt_main` で Ctrl+C と同じ知らせをメインに 1 回だけ送る（待ちは 0.1 秒ごとに確かめる形にして知らせが届くようにする）。黒い画面がないので print はウィンドウに出し、思わぬエラーは exe と同じフォルダの `error_log.txt` に種類と場所だけ書く（メッセージとソースの行は書かない）。tkinter は関数の中で読み込む（コンテナには tkinter がなく、テストが読み込めなくなるため）。 |
| `inspect_ui.py` | 実機用の画面調査ツール（第 1 段階）。前面の画面の部品構成と Excel の状態を、患者情報を伏せたレポートに書き出す。読み取りのみ。 |
| `build.bat` | Windows 用のビルドスクリプト（`build.bat <スクリプト名>`。省略するとダブルクリックでも `main` をビルドする）。nuitka の standalone で `dist\<名前>.dist` を作る（`main` だけは `dist\case_export.dist\case_export.exe`。アイコンは `case_export.ico`）。`main` は黒い画面を出さず（`--windows-console-mode=disable`）tkinter を含める（`--enable-plugin=tk-inter`）。ほかは黒い画面のまま。`main` のときは `main_settings.bat` を `dist\case_export.dist` に、`case_export.ico` をその下の `icon` フォルダに入れる。 |
| `case_export.ico` | exe とウィンドウのアイコン。ウィンドウは exe のフォルダの `icon\case_export.ico` を読み（exe と並ぶと見分けにくいので下のフォルダに置く）、読めなければ tkinter の既定のアイコンのまま動く。 |
| `main_settings.bat` | `case_export.exe --settings` で起動する（`settings.json` を使う）ためのファイル。院内端末で `case_export.exe` と同じフォルダに置いてダブルクリックする（`start` で起動して、bat の黒い画面はすぐ閉じる）。文字化けを避けるため名前と中身は英数字だけにする。 |
| `tests/` | Windows なしで確かめられる部分のテスト（`python -m unittest discover -s tests`）。 |
| `pyproject.toml` | uv プロジェクト定義。依存は pywin32・pywinauto（Windows のみ）。 |

構成が固まったらこの表を更新する。

---

## 実行環境

本番は電子カルテと Excel が入った院内の Windows 端末。

開発コンテナ（Linux）では電子カルテも Excel も操作できない。
電子カルテ・Excel の画面操作にかかわる部分は実機でしか確かめられないので、
コンテナで確認できた範囲と実機確認が必要な範囲を分けて報告する。

院内端末には exe（standalone のフォルダ）しか持ち込めない。onefile はウイルス対策ソフトに
引っかかるので使わない。ビルドはユーザーのデスクトップ PC（Windows、ネット接続あり、
uv あり。Python 3.10 は uv が用意する）で pull して `build.bat <スクリプト名>` を実行する。
コンテナでは Windows 用の exe を作れない。

nuitka の exe で pywinauto を使うスクリプトは、pywinauto を読み込む前に
`if "__compiled__" in globals(): sys.frozen = True` とする。しないと comtypes が補助ファイル
（ビルド PC で作った `comtypes.gen`）の型ライブラリの更新日時を実行 PC と比べ、
`ImportError: Typelib different than module` で止まる。

pywin32・pywinauto（comtypes）で COM を使うときは、メインの処理で最初に読み込んで初期化し、
別スレッドで COM を使わない。pythoncom は最初に読み込んだスレッドでだけ COM を初期化するので、
別スレッドが先に読み込むとメインの処理は初期化されないまま Excel への接続に失敗する
（スレッドが片付けた COM のつながりをメインで使うと exe ごと落ちることもある）。
`main.py` は `sys.coinit_flags = 2`（STA）にしてから pythoncom と pywinauto を読み込む。

---

## Python 環境

リポジトリルートが uv プロジェクト（Python 3.10 以上、`.python-version` は 3.10）。
`.venv` はまだ作っていない。

**`uv run` を使わない。** `uv run` は実行前に venv を `uv.lock` へ強制同期してしまう
（worktree 間で venv を共有すると、ほかの worktree の venv まで書き換わる）。
インタプリタを直接呼ぶこと。

```
.venv/bin/python <script>
```

---

## Git

- コミット前に `git branch --show-current` を確認する。コミット先は `master`。
  ただし Orca の worktree（`git rev-parse --git-dir` と `--git-common-dir` の結果が違う）では
  その作業ブランチにコミットしてよい。それ以外で `master` 以外にいたらコミットせず、
  ユーザーに報告して指示を待つ。
- worktree での作業が終わったら、次の順で master へ取り込んでプッシュする。
  1. 作業ブランチにコミットする
  2. `git -C /workspace/case_export pull --ff-only` でメインのチェックアウトの master を最新にする
  3. `git rebase master` で master の上に付け直す（他の作業が入っていたら検証をやり直す）
  4. `git -C /workspace/case_export merge --ff-only <作業ブランチ>` で取り込み、`git -C /workspace/case_export push` する
  5. 早送りできなければ（先に別の作業が入った）2 からやり直す

  付け直しで衝突したら、単純なものだけ直し、判断が要るものは止めて報告する。force push はしない。
  作業ブランチはリモートにプッシュしない。ローカルの作業ブランチは Orca でワークスペースを
  閉じたあとに削除する。メインのチェックアウトに同じファイルの未コミット変更があって
  取り込みに失敗したら、止めて報告する。
- 並列にする作業は、触るファイルが重ならないように分ける（同じファイルは取り込み時に衝突する）。
- worktree では、ユーザーから新しい依頼を受けたら、作業を始める前に `git rebase master` で
  最新の master の上に付け直す（ほかの並列作業が先に取り込まれていても古いコードで作業しないため）。
  未コミットの変更があるときは付け直さず、「master より○件遅れています」とだけ伝える。
  付け直しで衝突したら、止めて報告する。
- worktree での venv の扱い（メインの `.venv` へのシンボリックリンクで共有するか）は未定。
  共有する場合は、worktree で `uv add` などの venv 変更をしない。
- マージ済みで不要になったフィーチャーブランチは、削除（ローカルとリモート）を提案する。
  古いブランチに誤ってコミットするのを防ぐため。

---

## Security Rules
- Never request or output secrets, API keys, or credentials.
- Do not log or print personal data.
- Assume production-like constraints even in development.
- 実際の患者の Excel ファイルや電子カルテの画面キャプチャをリポジトリに入れない。
- テストにはダミーの患者データを使う。
- 患者名をログ・コメント・ファイル名の例に出さない。

---

## Cost Awareness
- Keep responses concise.
- Avoid repeating large code blocks unless necessary.
- Prefer explanation over full implementation when possible.
