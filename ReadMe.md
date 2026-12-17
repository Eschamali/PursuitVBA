# Excel VBA 新入りメンバー観測記録

Excelの型ライブラリを**VBAだけで**書き出し、新しく増えたプロパティやメソッドを見つけるための調査記録です。

公式の告知より先に型ライブラリへ現れるメンバーがあります。きっかけになった`Range.ValuesAsJson`もその1つでした。

> **調査環境**：Excel 16.0.20808（Insiders Beta、64bit）／ 2026年12月17日
> 特に断りがない限り、この環境で確認した結果です。推測には「推測」と書いています。

## わかったこと

1. `Range.ValuesAsJson`は**既定では無効**で、読み書きともにエラー1004になる。内部フラグをレジストリで有効にすると**動く**（[レポート](Report/Excel/Range/ValuesAsJson/ReadMe.md)）。
2. 型ライブラリは、外部DLLも管理者権限も使わず、**VBAだけで全件読める**。
3. 新しいメンバーは、おおむね一覧の**末尾**に、**大きい内部番号（DISPID）**で追加されている。
4. 古いメソッドが改修されると、旧版は`_`付きの非表示メンバーとして残り、**新しい番号で作り直される**。

## きっかけ：`Range.ValuesAsJson`

オブジェクトブラウザーで見つけた`String`型のプロパティです。名前はOffice.jsの[`valuesAsJson`](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-data-types-concepts)と同じですが、VBA版の公式資料は見つかりませんでした。

最初は何をしてもエラー1004でしたが、その後、内部フラグで無効にされているだけだと分かりました。有効にすると、Office.jsとほぼ同じ形のJSONを読み書きできます（16.0.20813で確認）。

**有効にする手順、JSONの形、注意点は[ValuesAsJsonのレポート](Report/Excel/Range/ValuesAsJson/ReadMe.md)にまとめています。** ここには、既定の状態で調べたことを残します。

### 既定の状態で試した結果

| 試したこと | 結果 |
|---|---|
| 読み取り：数値、文字列、真偽値、エラー値、空セル、複数セル | すべてエラー1004 |
| 読み取り：`ENTITY`や`ENTITIESFROMTABLE`で作ったエンティティ | すべてエラー1004 |
| 書き込み：Office.jsと同じ形や素のJSONなど22通り | すべてエラー1004 |
| 遅延バインディング、保存後、画面表示中、全再計算後の読み取り | すべてエラー1004 |

### 未実装か無効化中と考えた理由

当時の推測です。正解は「無効化中」でした。

- ただの数値が入ったセルでも失敗する。
- 1セルでも917セルでも、2000回の呼び出しが約0.01〜0.02秒で終わる。中身を見る前に断られているように見える。
- 存在しない名前ならエラー438になる。1004なので、メンバー自体は存在する。

### 有効にしなくても使える代わりの方法

```vba
' 読む（入れ子もできる）
Debug.Print ActiveSheet.Evaluate("FIELDVALUE(A4,""売上"")")

' 作る
Range("Z3").Formula2 = "=ENTITY(""T"",""a"",1,""b"",ENTITY(""child"",""x"",""y""))"

' 数式を外し、エンティティのまま値にする
Range("Z3").Copy
Range("Z4").PasteSpecial xlPasteValues
```

`Range("Z5").Value = Range("Z3").Value`では`#VALUE!`になり、エンティティが壊れます。

### 正式に使えるようになったかの確認

Excelの更新後に、**レジストリの設定を外した状態**で次を実行します。エラーにならなければ、既定で使えるようになった合図です。

```vba
Range("A1").Value = 123
Debug.Print Range("A1").ValuesAsJson
```

## 型ライブラリをVBAで書き出す

[TypeDump.bas](src/modules/TypeDump.bas)を使います。**64bit版Excel専用**です。

### 仕組み

```
Application
  └ IDispatch::GetTypeInfo            … Application自身の型情報をもらう
      └ ITypeInfo::GetContainingTypeLib … Excel全体の型ライブラリへ
          └ ITypeLib::GetTypeInfo       … 型を1つずつ取り出す
              ├ GetFuncDesc             … メンバー（名前、番号、非表示の印、引数、戻り値の型）
              └ GetVarDesc              … 定数（名前、値）
```

VBA本体（`VBE7.DLL`）も同じ方法で読めます。入口を`Application`から`New Collection`に替えるだけです。

Windows標準の`DispCallFunc`で、COMインターフェイスを直接呼び出しています。

### 使い方

1. 保存済みの`.xlsm`に`TypeDump.bas`をインポートする。
2. `TypeDump.Run`を実行する。
3. ブックがあるフォルダの**1つ上**に、次の2つができる。
   - `typedump.tsv`：Excelの型ライブラリ
   - `typedump.vba.tsv`：VBA本体の型ライブラリ（`MsgBox`、`Collection`、`RegExp`など）

> 同じ名前のファイルは**上書き**されます。比較用に残すものは、`typedump.20808.tsv`のようにビルド番号を付けてコピーしてください。

### 出力の形式

タブ区切りのUTF-8です。1行目にExcelのビルド番号、2行目にライブラリの名前とバージョンが入ります。

| 行の種類 | 列の並び |
|---|---|
| `T`（型） | 型名、種類、メンバー数、定数の数、**型のフラグ、GUID** |
| `F`（メンバー） | 型名、並び位置、メンバー名、呼び出しの種類、DISPID、フラグ、**`oVft`（Vtable上の位置）、引数、戻り値の型** |
| `E`（定数） | 型名、並び位置、定数名、**値、フラグ** |

太字は後から右側に足した列です。`16.0.20808`の記録（コミット`d45c5ee`）は、太字の列がない旧形式です。

- **型の種類**：`0`＝列挙型、`2`＝モジュール、`3`＝インターフェイス、`4`＝ディスパッチ、`5`＝コクラス、`6`＝別名
- **`F`行を省く型**：`IRange`のように、`Range`と同じ中身を持つインターフェイスは`T`行だけです。
- **引数の書き方**：`名前?`＝省略可能、`=値`＝既定値、`型*`＝ポインター（参照渡しなど）、`型()`＝配列
- **呼び出しの種類**：`1`＝メソッド、`2`＝読み取り、`4`と`8`＝書き込み
- **フラグ**：`64`を含むものは非表示メンバー

### 差分を取る

```powershell
git diff --no-index .\typedump.20808.tsv .\typedump.tsv
```

旧形式（`16.0.20808`）と比べるときは、共通する列だけを取り出します。そのまま比べると、ほぼ全行が違って見えます。

### これまでの差分

| 期間 | 情報源 | 増えたもの |
|---|---|---|
| 2611（20606）→ 2701（20808） | xlflow版 | Excel：`Range.ValuesAsJson`<br>Word：`wdFormatMarkdown`（28）、`wdOpenFormatMarkdown`（26） |
| 20808 → 20813 | VBA版（Excelのみ） | なし（名前、DISPID、フラグの範囲） |

## 新しさの読み方

| 見つけ方 | 意味 |
|---|---|
| 新しい名前＋大きいDISPID | 新入り |
| 昔からある名前＋大きいDISPID | 改修された古参 |
| 差分で増えた行 | そのビルドまでに追加されたもの（**最も確実**） |

### 改修された古参の例

| 旧版（非表示） | 現役 |
|---|---|
| `Range.__PrintOut`（905）→ `_PrintOut`（1772） | `PrintOut`（2361） |
| `Range._ClearContents`（113） | `ClearContents`（3413） |
| `Range._Sort`（880） | `Sort`（3288） |
| `Range._AutoFilter`（793） | `AutoFilter`（3289） |
| `Range._Replace`（226） | `Replace`（3305） |

### 注意点

- DISPIDから分かるのは順番の見当までで、**追加された日付は分からない**。
- 例外がある。`Range.Formula2`は`1580`だが、並び位置は3299番と3300番の間。
- `WorksheetFunction`は16000〜17000番台で、別の番号帯になっている。
- `_Dummy`で始まるメンバーには65536番以降のものがある。新入りではない。
- 型ライブラリに載っていても、**動くとは限らない**。`ValuesAsJson`のように、内部フラグで無効にされていることもある。

### DISPIDとVtableの違い

| | Vtable | DISPID |
|---|---|---|
| 例えると | 下駄箱の位置 | 会員番号 |
| 空き | 作れない（後ろがずれる） | 飛ばせる |

最新付近では`3403`、`3404`、`3408`、`3420`、`3422`が欠番でした。理由は不明です。非表示の`Dummy`は、Vtable側の場所取りかもしれません（推測）。

## 見つけた新しめのメンバー

DISPIDが3270〜3424の範囲から抜粋しました。最後尾は`ValuesAsJson`です。

| DISPID | メンバー | 確認したこと |
|---|---|---|
| 3401 | `Application.FormatStaleValues` | 読み取れる（`True`） |
| 3402 | `Range.InsertPictureInCell` | 未確認 |
| 3405 | `Range.PastePictureInCell` | 未確認 |
| 3406 | `Workbook.ExternalCodeServiceTimeout` | 読み取れる（`30`） |
| 3407 | `Range.PlacePictureOverCells` | 未確認 |
| 3409 | `Shape.PlacePictureInCell` | 未確認 |
| 3411 | `Range.CellControl` | `SetCheckbox`（3412）でセル内チェックボックスを作れる |
| 3413 | `Range.ClearContents` | チェックボックスは残り、値は空になる |
| 3414 | `Range.RemoveControls` | チェックボックスだけ外れ、値は残る |
| 3415 | `Range.ResetContents` | チェックボックスを残したまま`False`に戻る |
| 3416 | `Workbook.CompatibilityVersion` | 新規ブックで`2` |
| 3417 | `Application.MaxSupportedCompatibilityVersion` | `3` |
| 3419 | `Range.TogglePythonMarshalMode` | 未確認 |
| 3421 | `PivotTable.AutoRefresh` | 未確認 |
| 3423 | `Workbook.PythonRuntime` | 新規ブックではエラー445 |
| 3424 | `Range.ValuesAsJson` | 既定ではエラー1004。有効にすると読み書きできる（[レポート](Report/Excel/Range/ValuesAsJson/ReadMe.md)） |

ほかに、共同編集用らしい`Workbook_BeforeRemoteChange`（3342）と`Workbook_AfterRemoteChange`（3343）もあります（動作は未確認）。

## xlflowの型DBとの比較

[xlflow](https://github.com/harumiWeb/xlflow)が作る`excel.generated.json`（2026年12月10日分）と比べました。

| | VBA版（12/17） | xlflow版（12/10） |
|---|---|---|
| 型の数 | 1030 | 1030 |
| 通常のメンバー | 7415 | 7415（完全一致） |
| 非表示メンバー | 788 | 0 |
| 列挙型の定数 | 2333 | 2333（完全一致） |
| 引数、戻り値の型、定数の値 | **あり**（拡張後） | **あり** |
| Excel以外 | VBA本体のみ | **Word、PowerPoint、Officeなど** |
| DISPID、非表示の印、読み書きの区別 | **あり** | なし |

`_Application`と`Application`のような名前は同じ型として数え、`QueryInterface`などCOM共通のメンバーは除いています。

**ExcelとVBA本体はVBA版で詳しく調べ、WordやPowerPointなどはxlflow版で見る**、という使い分けができます。

## ほかの情報源

| 情報源 | 状況 |
|---|---|
| [Officeの「新機能」ページ](https://learn.microsoft.com/en-us/office/vba/library-reference/concepts/what-s-new-for-vba-in-office-2019) | 見つかった中では2019年版が最後 |
| [`Range`の一覧ページ](https://learn.microsoft.com/en-us/office/vba/api/excel.range(object)) | 2024年3月更新。`Formula2`や`CellControl`が載っていない |
| 公式の個別ページ（例：[`CellControl`](https://learn.microsoft.com/en-us/office/vba/api/excel.range.cellcontrol)） | 一覧になくても存在することがある |
| [VBA-Docs](https://github.com/MicrosoftDocs/VBA-Docs/commits/main/api) | 2026年11月にも更新あり。見えた範囲では既存の説明の補足や修正が中心 |
| [Office.jsのプレビューAPI一覧](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/excel/excel-preview-apis) | 2026年10月更新。VBAに来る機能の先行指標になるかもしれない（推測） |
| [xlide_vscode](https://github.com/WilliamSmithEdward/xlide_vscode/issues/114) | 自前のExcelモデルを型ライブラリと比較している |

Excelのメンバーの増減をバージョンごとに公開している資料は、今回の検索では見つかりませんでした。

## まだやっていないこと

- [ ] Excelの更新を検知して自動で比べる仕組み
- [ ] 気になるメンバーを実際に呼ぶ「産声チェック」の自動化
- [ ] 32bit版Excelへの対応
- [ ] Word、PowerPointなどへの対応

## ファイル

| ファイル | 内容 |
|---|---|
| [TypeDump.bas](src/modules/TypeDump.bas) | 型ライブラリの書き出し |
| [typedump.tsv](Result/FromRaw/Insider/typedump.tsv)、[typedump.vba.tsv](Result/FromRaw/Insider/typedump.vba.tsv) | 最新の書き出し結果（ExcelとVBA本体）。過去の版はgitの履歴にある |
| [ValuesAsJson/ReadMe.md](Report/Excel/Range/ValuesAsJson/ReadMe.md) | `ValuesAsJson`のレポート |
| [Main.bas](src/modules/Main.bas)、[Probe2.bas](src/modules/Probe2.bas) | `ValuesAsJson`の読み書きテスト（有効にする前） |
| [Probe3.bas](src/modules/Probe3.bas) | 処理時間の計測と代替手段のテスト |
| [Probe4.bas](src/modules/Probe4.bas) | 新しめのメンバーの動作確認 |
| [Probe5.bas](src/modules/Probe5.bas) | `ValuesAsJson`の読み書き、往復、速度のテスト（有効にした後） |
| [Probe6.bas](src/modules/Probe6.bas) | JSONパーサーで`ValuesAsJson`を読むテスト |
| [BiDiCDPJConv.cls](src/classes/BiDiCDPJConv.cls)、[WebJsonConverter.bas](src/modules/WebJsonConverter.bas) | JSONパーサー（有志のライブラリ） |
| [read_result.txt](Report/Excel/Range/ValuesAsJson/xlflow-result/read_result.txt)、[write_result.txt](Report/Excel/Range/ValuesAsJson/xlflow-result/write_result.txt)、[cond_result.txt](Report/Excel/Range/ValuesAsJson/xlflow-result/cond_result.txt)、[alt_result.txt](Report/Excel/Range/ValuesAsJson/xlflow-result/alt_result.txt)、[newcomer_result.txt](newcomer_result.txt)、[unlocked_result.txt](Report/Excel/Range/ValuesAsJson/xlflow-result/unlocked_result.txt)、[parser_result.txt](Report/Excel/Range/ValuesAsJson/xlflow-result/parser_result.txt) | 各テストの結果 |
