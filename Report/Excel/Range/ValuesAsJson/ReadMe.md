# Range.ValuesAsJson

セルの値を、Office.jsの[`valuesAsJson`](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-data-types-concepts)と同じ形のJSON文字列で読み書きするプロパティです。`Value`では扱えないエンティティの中身まで、そのまま出し入れできます。

| 項目 | 内容 |
|---|---|
| 構文 | `Range.ValuesAsJson`（`String`、読み書き両用） |
| DISPID | 3424（2026年12月17日時点で`Range`の最後尾） |
| 初めて確認した版 | Version 2701（Build 20808.20006）。2611（Build 20606.20000）にはない |
| 検証した環境 | Version 2701（Build 20813.20006）、Insiders Beta、64bit |
| 公式のVBA資料 | 見つからず |
| 状態 | **既定では無効**。読み書きともにエラー1004になる |

> ここに書いた動作は、すべて2026年12月17日に実機で確認したものです。未公開の機能なので、今後変わる可能性があります。

## 有効にする

Excelの内部フラグをレジストリで上書きすると動きます。**非公式の方法**なので、大事なブックでは試さないでください。

1. Excelをすべて閉じる。
2. PowerShellで次を実行する。

   ```powershell
   reg add "HKCU\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\ExternalFeatureOverrides\excel" /v "Microsoft.Office.Excel.VbaRangeValuesAsJson" /t REG_SZ /d "true" /f
   ```

3. Excelを開き直す。

元に戻すときは、Excelを閉じて次を実行します。

```powershell
reg delete "HKCU\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\ExternalFeatureOverrides\excel" /v "Microsoft.Office.Excel.VbaRangeValuesAsJson" /f
```

設定していない人の環境では1004のままなので、配布するマクロで使うのはまだ早いです。

## すぐ試せる例

```vba
' 読む
Range("A1").Value = 123
Debug.Print Range("A1").ValuesAsJson
' → [[{"type":"Double","basicType":"Double","basicValue":123}]]

' 数式なしでエンティティを作る
Range("A2").ValuesAsJson = "{""type"":""Entity"",""text"":""商品"",""properties"":{""価格"":100,""色"":""赤""}}"

' 作ったエンティティを数式から使う
Range("B2").Formula2 = "=A2.価格*2"   ' → 200
```

作ったエンティティは、`.xlsx`で保存して開き直しても残ります。

## JSONの形

「行の配列の中に、セルの配列」という二次元配列です。1セルを読んだときも`[[ ]]`で囲まれます。

```json
[
  [ {"type":"Double","basicType":"Double","basicValue":1}, {"type":"Double","basicType":"Double","basicValue":2} ],
  [ {"type":"Double","basicType":"Double","basicValue":3}, {"type":"Double","basicType":"Double","basicValue":4} ]
]
```

実際の戻り値には、改行や余分な空白は入りません。

### 値の種類

| セルの中身 | `type` | `basicType` | `basicValue` | そのほかの項目 |
|---|---|---|---|---|
| 数値 | `Double` | `Double` | `123` | 書き込み時に指定した場合だけ`numberFormat` |
| 日付 | `Double` | `Double` | `46373`（シリアル値） | 同上 |
| 文字列 | `String` | `String` | `"00123"` | `properties`を付けることもできる |
| 真偽値、チェックボックス | `Boolean` | `Boolean` | `true` | |
| 空セル | `Empty` | `Empty` | `""` | |
| `#DIV/0!` | `Error` | `Error` | `"#DIV/0!"` | `errorType`：`Div0` |
| `#N/A` | `Error` | `Error` | `"#N/A"` | `errorType`：`NotAvailable` |
| `=LAMBDA(x,x+1)`だけのセル | `Error` | `Error` | `"#CALC!"` | `errorType`：`Calc`、`errorSubType`：`FunctionInCell` |
| エンティティ | `Entity` | `Error` | `"#VALUE!"` | `text`、`properties`、`layouts` |
| エンティティ内の配列 | `Array` | `Error` | `"#VALUE!"` | `elements`（二次元配列） |
| 地理などのリンクされたデータ型 | `LinkedEntity` | `Error` | `"#VALUE!"` | `text`、`id`、`properties`、`layouts`、`provider` |
| `IMAGE`関数、Web由来のセル内画像 | `WebImage` | `Error` | `"#VALUE!"` | `address`（画像のURL）、`altText` |
| PC内の画像を埋め込んだセル | `LocalImage` | `Error` | `"#VALUE!"` | `image`の中の`cachedUid`（画像の参照番号）。画像データそのものは入らない |
| 同じ値の使い回し（エンティティ内） | `Reference` | `Error` | `"#VALUE!"` | `reference`（`referencedValues`の何番目か） |
| 値を取得できない項目（リンクされたデータ型内） | `NotAvailable` | `Error` | `"#VALUE!"` | |

- `/`は`\/`として出力されます（例：`"#DIV\/0!"`）。JSONとしては正しい書き方なので、パーサーを通せば`/`に戻ります。
- 日本語はそのまま出力されます。
- エンティティの中のエンティティも、最後まで展開されます。
- 同じ値を何度も使うエンティティでは、本体が`referencedValues`にまとめられ、使う場所には`Reference`が入ることがあります。中身をたどるときは、`reference`の番号で引き直す必要があります。
- 出典（`attribution`）や単位（`sublabel`）などの補足は、`propertyMetadata`に入ります。

## 読み取りで注意すること

| 場面 | 動作 |
|---|---|
| 数式のセル | 計算結果だけが返る。数式は含まれない。`IMAGE`関数も`WebImage`になる |
| 読み込み中のWeb画像 | `Error`（`errorType`：`Placeholder`）になり、本来の値は`target`に入る |
| 表示形式を付けたセル | 表示形式は含まれない。日付もただの数値になる |
| チェックボックスのセル | `Boolean`になる。チェックボックスかどうかは分からない |
| 離れた複数範囲（`Range("A1,C1")`） | 最初の範囲だけが返る |

## 書き込める形

| 渡すJSON | 結果 |
|---|---|
| `[[{"type":"Double","basicValue":5}]]` | ○ `basicType`は省略できる |
| `{"type":"Double","basicValue":5}` | ○ 1セルなら`[[ ]]`を省略できる |
| `5`、`[[5]]`、`[["abc"]]` | ○ 素の値でもよい |
| `[[1,"a"],[true,null]]`（2行2列の範囲） | ○ 種類が混ざってもよい |
| `null`、`[[{"type":"Empty"}]]` | ○ 空セルになる |
| `[[{"type":"Error","errorType":"NotAvailable"}]]` | ○ `#N/A`になる |
| `[[{"type":"String","basicValue":"=1+1"}]]` | ○ 数式にはならず、文字列の`=1+1`が入る |
| `"properties":{"a":1,"b":"x"}`（エンティティ内） | ○ プロパティの値も素の値でよい |
| `[{"type":"Double","basicValue":5}]` | × 配列が一重 |
| `[[{"basicValue":5}]]` | × `type`がない |
| `[[{"type":"double","basicValue":5}]]` | × 大文字小文字を区別する |
| `[]`、空文字列、JSONではない文字列 | × |
| 範囲とJSONの行数、列数が違う | × |

### 書き込み先の状態

| 書き込み先 | 動作 |
|---|---|
| 数式のセル | 数式は消え、値に置き換わる |
| 表示形式を付けたセル | 表示形式は残る（`0.000`のセルに5を書くと`5.000`） |
| チェックボックスのセル | チェックボックスは残り、値だけ変わる |
| 保護されたセル | エラーになる |

### `numberFormat`は値の側に付く

`"numberFormat":"0.00"`を付けて5を書くと、表示は`5.00`になります。ただし`Range.NumberFormat`は`G/標準`のままです。表示形式をセルではなく、値そのものが持っています。付けた`numberFormat`は、読み取るときにも返ってきます。

## エラー番号

| 番号 | 起きた場面 |
|---|---|
| 1004 | 機能が無効 |
| 5 | JSONとして読めない、空文字列、配列が一重 |
| -1491992567（`&HA7120009`） | 範囲とJSONの大きさが違う、`[]` |
| -1491992557（`&HA7120013`） | `type`がない（`basicValue`だけある） |
| -1491992556（`&HA7120014`） | `type`も`basicValue`もないオブジェクト |
| -1491992553（`&HA7120017`） | 知らない`type`、または大文字小文字の違い |

番号の意味は、試した結果からの推測です。

## 往復テスト

読み取ったJSONを別のセルに書き、もう一度読んで比べました。数値、日付、文字列（改行や引用符を含む）、真偽値、空セル、エラー3種、入れ子のエンティティ、配列入りのエンティティなど、**14種類すべてでJSONが一致**しました。

[Test.xlsx](Test.xlsx)の次のセルも、コピーしたブックで試して**すべて一致**しました。

| セル | 内容 |
|---|---|
| A3 | `IMAGE`関数の画像 |
| A8 | 地理データ型（Tokyo）。書き戻しても、リンクされたデータ型のまま |
| E2 | PC内の画像を埋め込んだセル。**同じブックの中だけ**で、別のブックに書くとエラー1004になる |
| E9 | Web由来のセル内画像 |
| A11 | Officeアドインで入れたエンティティ（`referencedValues`付き） |
| J7:J15847 | Power Queryのデータ型（見出しを含む15,841行） |

JSONに含まれない数式、セルの表示形式、チェックボックスは引き継がれません。

## 速度

1回ずつ測りました。

| 対象 | 文字数 | 読み取り | 書き込み |
|---|---|---|---|
| 10,000行×10列の数値（10万セル） | 約579万 | 0.063秒 | 0.367秒 |
| Power Queryのデータ型15,841行 | 約1,300万 | 0.318秒 | 0.414秒 |

## Office.jsとの比較

同じブック（[Test.xlsx](Test.xlsx)）を両方で読み、JSONを比べました。**違いは`/`の書き方だけ**で、それ以外は項目の並び順も含めて1文字単位で一致しました。

| セル | 内容 | VBA版の文字数 | 結果 |
|---|---|---|---|
| A2 | 文字列 | 65 | 完全一致 |
| A3 | `IMAGE`関数 | 158 | `\/`を`/`に直すと完全一致 |
| A8 | 地理データ型 | 5,570 | 同上 |
| E2 | PC内の画像を埋め込んだセル | 131 | 完全一致 |
| E9 | Web由来のセル内画像 | 156 | `\/`を`/`に直すと完全一致 |
| A11 | アドイン製のエンティティ | 2,719 | 同上 |
| J7:J15847 | Power Queryのデータ型 | 13,004,642 | 完全一致 |

Office.js側は、同じバージョンのExcelで`Test.xlsx`を開き、次の値を使いました。

```js
JSON.stringify(range.valuesAsJson)
```

VBA側は、`Test.xlsx`のコピーを別に開いて読みました。数値、真偽値、エラー値、空セルだけのセルは、Office.jsと直接は比べていません。

### 使い方の違い

- VBA版が返すのは`String`です。中身を取り出すには、別にJSONパーサーが必要です（次の章）。
- Office.js版はオブジェクトを返すので、そのまま`.properties`などをたどれます。
- `LAMBDA`だけのセルで出る`FunctionInCell`は、公開されている[型定義ファイル](https://github.com/DefinitelyTyped/DefinitelyTyped/blob/master/types/office-js/index.d.ts)には見当たりません。ただし、Office.jsの実行環境の列挙型には入っていました。

## JSONパーサーで中身を取り出す

このプロジェクトにある2つのパーサーで試しました。どちらも、画像、地理データ型、アドイン製のエンティティ、Power Queryのデータ型を正しく読めました。

| | [BiDiCDPJConv](../../../../src/classes/BiDiCDPJConv.cls) | [WebJsonConverter](../../../../src/modules/WebJsonConverter.bas) |
|---|---|---|
| 元のライブラリ | [vbacollective/json](https://github.com/vbacollective/json) | [VBA-FastJSON](https://github.com/cristianbuse/VBA-FastJSON) |
| 配列の番号 | 0から | 1から（`Collection`） |
| 参照設定 | 不要 | Microsoft Scripting Runtimeが必要だった |
| `/`を含むキー | そのままでは引けない（後述） | そのまま引ける |
| 15,840行の解析 | **0.45秒** | 54秒 |
| 15,840行から3項目を取り出す | **0.51秒** | 30秒 |

**件数が多いなら`BiDiCDPJConv`がおすすめです。** `WebJsonConverter`の解析時間は件数にほぼ比例し、100行で0.34秒、1,000行で3.4秒でした。遅い原因は調べていません。どちらもこの端末で測った値です。

`WebJsonConverter`は、今のソースのままだとxlflowで取り込めません。テストでは次の2つをして動かしました。

- 1179行目からの`If … Then … _`と`Else:`の2行を、1行の`If … Then … Else …`にまとめる（xlflowのlintが`VB014`で止めるため。動作は同じ）。テスト後、ソースは元に戻した
- ブックの参照設定に、Microsoft Scripting Runtimeを足す（ブックは保存していない）

### 使い方

```vba
Dim cell As BiDiCDPJConv
Set cell = BiDiCDPJConv.Parse(Replace(Range("A8").ValuesAsJson, "\/", "/")).NodeAt(0).NodeAt(0)

Debug.Print cell.StringKey("type")                                        ' LinkedEntity
Debug.Print cell.NodeKey("properties").NodeKey("Population").NumberKey("basicValue")
Debug.Print cell.NodeKey("properties").NodeKey("Country/region").StringKey("text")   ' Japan
```

最初の`NodeAt(0)`が行、次の`NodeAt(0)`が列です。

### 注意：`/`を含むキー

`ValuesAsJson`は`/`を`\/`と書きます。`BiDiCDPJConv`はキーをJSONに書かれたままの文字で探すので、`"Country/region"`では見つかりません。上の例のように、**解析の前に`\/`を`/`へ置き換えて**ください。値のほうは、置き換えなくても正しく読めます。

### 注意：`Reference`

`"type":"Reference"`が出てきたら、セルの一番外側にある`referencedValues`から、`reference`の番号（0から）で引き直します。

```vba
If n.StringKey("type") = "Reference" Then
  Set n = cell.NodeKey("referencedValues").NodeAt(CLng(n.NumberKey("reference")))
End If
```

## 見つけるまでの流れ

1. 型ライブラリの差分で、新しいメンバーとして見つけた。
2. どんな値でも1004になり、処理もすぐ終わるので、未実装か無効化中と推測した。
3. `EXCEL.EXE`の中に`VbaRangeValuesAsJson`という文字列があった。周りには`ChangeGate.…`など、ほかのフラグ名が並んでいた。
4. 同じ場所の短い名前をレジストリのフラグ名と照合すると、多くが`Microsoft.Office.Excel.`＋短い名前だった。そこから正式名を推定した。
5. 設定してExcelを開き直すと動いた。**無効化中が正解だった。**

「型ライブラリに載っているのに動かない」メンバーがほかに出たときも、同じ手順で調べられるかもしれません。

## まだ試していないこと

- [ ] 株価など、地理以外のリンクされたデータ型
- [ ] Python in Excelのオブジェクト（ライセンスがないため試せない）
- [ ] 32bit版Excel、Insider以外のチャネル

## 検証に使ったもの

| ファイル | 内容 |
|---|---|
| [Probe5.bas](../../../../src/modules/Probe5.bas) | 有効にした後の読み書き、往復、速度のテスト |
| [unlocked_result.txt](xlflow-result/unlocked_result.txt) | その結果 |
| [Probe6.bas](../../../../src/modules/Probe6.bas) | JSONパーサー2つでの読み取りと速度のテスト |
| [parser_result.txt](xlflow-result/parser_result.txt) | その結果 |
| [Test.xlsx](Test.xlsx) | 画像、リンクされたデータ型、アドイン製のエンティティ、Power Queryのデータ型 |
| [read_result.txt](xlflow-result/read_result.txt)、[write_result.txt](xlflow-result/write_result.txt)、[cond_result.txt](xlflow-result/cond_result.txt) | 有効にする前の結果（`ValuesAsJson`の呼び出しはすべて1004） |

「すぐ試せる例」のエンティティ、保存後の確認、「書き込み先の状態」、`Test.xlsx`を使った確認は、上のテストとは別に、PowerShellからExcelを操作して確認しました。
