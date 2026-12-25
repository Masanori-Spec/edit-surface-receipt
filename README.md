# EditSurfaceReceipt / Excel入力テンプレートの保護面監査

[配布ZIPをダウンロード](./EditSurfaceReceipt-v1.0.zip)。GitHubの「Code → Download ZIP」ではなく、この配布ZIPを使ってください。


A free, local, read-only XLSX preflight for workbook templates. State which cells should accept input, remain fixed, contain a protected formula, or contain a protected formula hidden from the formula bar; compare that intention with a bounded model of actual OOXML worksheet protection, cell styles and selected navigation conditions.

A locked flag by itself is insufficient if sheet protection is off. Formulas can be accidentally unlocked, inputs can be locked or unselectable, and default styles, merges, formula-group members and editable-range exceptions may require application review. This tool separates modeled contract failures from uncertainties. It never removes protection, modifies styles, tests passwords, extracts password hashes, or claims to determine any user's rights.

## Quick start

Python 3.10+ only, standard library. No extra package, account, API or network needed.

~~~text
python edit_surface_receipt.py inspect examples/form-before.xlsx examples/contract.json
python edit_surface_receipt.py compare examples/form-before.xlsx examples/form-after.xlsx examples/contract.json --summary
python edit_surface_receipt.py compare examples/form-before.xlsx examples/form-after.xlsx examples/contract.json -o report.json
~~~

JSON on stdout or a new exclusive output file. Never overwrites input or an existing output. Exit 0 means report produced, not conformance or security. Exit 2 means invalid/unsupported input or file/output error.

### Describe the intended fields

~~~json
{
  "schema": "edit-surface-receipt.contract.v1",
  "entries": [
    {"key": "quantity", "sheet": "Form", "range": "B2:B12", "expect": "input"},
    {"key": "amount", "sheet": "Form", "range": "C2:C12", "expect": "formula"},
    {"key": "rates", "sheet": "Form", "range": "D2:D12", "expect": "fixed"},
    {"key": "internal_calc", "sheet": "Form", "range": "E2:E12", "expect": "hidden-formula"}
  ]
}
~~~

Exact worksheet names, unique keys and non-overlapping rectangles; uppercase A1 coordinates, optional dollar signs, valid Excel grid. Keys are 1–80 ASCII letters/digits/dot/underscore/colon/hyphen. The same contract applies to both files. Comparison is at fixed worksheet coordinates, not logical record identity after a move.

- input: normally selectable/editable regarding the modeled protection flags, not a formula, not hidden by sheet/row/column state.
- fixed: active unambiguous cell lock; no formula required, regardless of cell allocation.
- formula: fixed plus a stored formula element.
- hidden-formula: formula plus active hidden-from-formula-bar model. This is a UI formatting property, not confidentiality, encryption or authorization.

### Interpret the receipt

Each target has allocation flag, formula presence (no formula text), value-element presence (not value), sheet-protection and selection restriction flags, sheet/row/column hidden state, direct style and base protection evidence, row/column candidate indices, known lock/hidden flags, formula-bar hiding model, merge/range/formula-group references and pass/fail/review verdict.

- locked and unlocked refer to the bounded model with active sheet protection; unprotected-sheet means the ordinary lock flag is inactive. unlocked-selection-blocked means selecting unlocked cells is blocked. latent_unlocked_formula records a formula style with locked=false even when protection is off.
- style-review: with explicit cell style, compare the cellXF's direct and named-style base protection values. If they disagree, accept direct only with an actual protection element and applyProtection=true; otherwise review. Without an explicit cell style, compare default, row and column candidate protection flags. Disagreement or unknown base/style holds the cell. This is intentionally conservative for sparse/unallocated cells, not a complete Excel style engine.
- merged-review holds both merge anchors and covered targets. formula-range-review holds nonanchor members of referenced array, data-table or shared-formula groups. No inference about actual spill behavior or merge editing.
- range-exception-review means an actively locked cell is in a declared protectedRange or the sheet contains a detected extension protectedRanges container. Only coordinates (or the extension-presence flag) are retained. No password, hash, range name, security descriptor, user or credential is output or tested.
- A review is not silently deemed pass or automatically fixed. Comparison reports pass→fail, pass→review and fail/review→pass plus underlying evidence changes. A style index change alone need not change a verdict.
- The included fictional form starts with 14/14 passes. Its edited counterpart creates 8 modeled failures, 5 reviews and one remaining passing verdict, including mistakenly unlocked formulas, a hidden row, merged cells, inherited-style ambiguity and a declared range exception.

### Boundaries

Only normal, unencrypted Transitional XLSX packages with supported workbook, styles and worksheet relationships; not XLS, XLSB, macro-enabled, strict namespace, encrypted, repaired or arbitrary Office formats. Standard-library ZIP/XML without extraction, formula calculation, network calls or spreadsheet UI. DTD/entity declarations, unsupported relationships, paths, duplicate entries, coordinates and style indices are guarded. No cell value or formula text in report; source untouched.

Limits: 16 MB workbook ZIP, total uncompressed 40 MB, 2,000 members, 10 MB per part, 150,000 allocated cells per selected worksheet, 20,000 styles, 3,000 range/column declarations per sheet, 1 MB/2,000-entry JSON contract, 20,000 target cells, 120,000 target-evidence entries. Excesses refused, not truncated.

Data validation, actual table calculated columns/spill results, conditional-format protection overlays, custom add-ins, Excel/LibreOffice-specific inheritance, OS/storage/file permissions, workbook-level protection, read-only modes, rights management, encryption, user-specific edit-range authorization, hidden-sheet unhideability and non-cell editing operations are outside scope. No ability to edit arbitrary values or bypass restrictions is promised. Real Excel GUI checks are needed for the final template and authorized workflow. This is not a security audit. Review reports containing sheet names, coordinates and contract metadata before sharing.

## Tests

~~~text
python tests/fixtures.py
python tests/oracle.py
python tests/guards.py
~~~

Optional developer verification uses real openpyxl and XlsxWriter (already installed in the tested environment):

~~~text
python tests/native_consumers.py
~~~

See verification/README.md and SOURCES.md. MIT license.

---

## 日本語

Excel入力用業務テンプレートの改訂時に、入力セル・固定セル・保護数式・数式バー非表示の意図とXLSXの保護メタデータを照合する無料のローカルCLIです。

セルのLockedフラグだけでは、シート保護が無効ならロックは機能しません。数式のロック解除、入力セルのロック、選択禁止、非表示を区別します。結合セル・名前付きベースstyleとの不一致・行列既定style・編集例外範囲などは要確認とします。保護解除やパスワード推測・検証・ハッシュ抽出は機能に含まれません。

### 使い方

Python 3.10以上の標準ライブラリのみ。外部パッケージ、API、アカウント、ネットワーク不要。

~~~text
python edit_surface_receipt.py inspect examples/form-before.xlsx examples/contract.json
python edit_surface_receipt.py compare examples/form-before.xlsx examples/form-after.xlsx examples/contract.json --summary
python edit_surface_receipt.py compare examples/form-before.xlsx examples/form-after.xlsx examples/contract.json -o report.json
~~~

出力先省略時は標準出力、ファイル指定時は新規ファイルのみ。元のXLSXは変更しません。終了コード0は解析成功で、安全性や適合の保証ではありません。2は入力範囲外やファイルエラーです。

### 意図を記述

契約JSONの schema は edit-surface-receipt.contract.v1、entries に一意の key、シート sheet、A1形式の range、expect を指定。英語部の例と examples/contract.json を参照。

- input：通常選択・入力可能と保護モデルが判断し、数式ではなく表示ナビゲーション可能。
- fixed：有効なロックで固定。
- formula：有効なロックと保存数式要素。
- hidden-formula：両方に加えて有効な数式バー非表示。機密保持・暗号化ではありません。

範囲は重複不可。同じ契約を改訂前後の同一座標に適用。行移動後は意図範囲を見直してください。レコード同一性は推測しません。

### 結果

pass / fail / review を区別。シート保護ON/OFF、選択禁止、行・列・シート非表示、数式有無、セル存在、直接style、行列候補、ベースstyle、Locked/Hiddenフラグ、結合・数式グループ・編集例外範囲の証跡を表示。セル値・数式文字、パスワード・ハッシュ・利用者情報は出力しません。

- style-review：直接/ベースstyleの保護が異なるが明示適用されていない、またはstyle未指定セルの既定・行・列候補が不一致。
- merged-review：結合セルのアンカー・被覆セルとも判断保留。
- formula-range-review：配列式・データテーブル・共有式グループの非アンカーを保留。
- range-exception-review：保護有効かつロックされたセルが編集例外範囲に重なる、または拡張範囲定義を検出。許可・資格情報は判定しません。
- latent_unlocked_formula は数式ロック設定が解除された潜在的な設定注意箇所。保護OFF時も検出。

合成例は14セル全passから8fail・5review・1passへの変化。改訂前後XLSX、契約、CLI生成の詳細・要約JSONを同梱。

### 対応範囲

通常のTransitional XLSX、各16MB、展開40MB、2,000ファイル、1部品10MB、選択シート15万セル、style2万、範囲/列宣言3,000、契約1MB/2,000項目/20,000対象セル、証跡120,000件まで。暗号化・マクロ・不正なZIP/XML・範囲外は拒否。展開フォルダに書かず読み取り、通信や数式評価を行いません。

Excelの完全なstyle継承、実結合・スピル操作、データ検証、条件書式、テーブル、アドイン、読み取り専用、利用者別許可、ファイル/OS/ストレージ権限、ブック保護、暗号化は対象外。Excel/LibreOfficeの実GUI操作は未確認です。実際のテンプレートの安全性保証ではなく保護メタデータの局所監査。共有前にシート名・セル座標・契約情報を確認してください。

日英README、一次資料、合成XLSX、独立検証、MITライセンスを収録。
