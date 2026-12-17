# Range.ValuesAsJson

セルの値を、Office.jsの[`valuesAsJson`](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-data-types-concepts)とほぼ同じ形のJSON文字列で読み書きするプロパティです。`Value`では扱えないエンティティの中身まで、そのまま出し入れできます。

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

- `/`は`\/`として出力されます（例：`"#DIV\/0!"`）。JSONとしては正しい書き方なので、パーサーを通せば`/`に戻ります。
- 日本語はそのまま出力されます。
- エンティティの中のエンティティも、最後まで展開されます。

## 読み取りで注意すること

| 場面 | 動作 |
|---|---|
| 数式のセル | 計算結果だけが返る。数式は含まれない |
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

JSONに含まれない数式、セルの表示形式、チェックボックスは引き継がれません。

## 速度

10,000行×10列（10万セル、すべて数値）を1回ずつ測りました。

| 操作 | 時間 |
|---|---|
| 読み取り（約579万文字） | 0.063秒 |
| 書き込み | 0.367秒 |

## Office.jsとの違い

[Office.jsの型定義](https://github.com/DefinitelyTyped/DefinitelyTyped/blob/master/types/office-js/index.d.ts)（2026年12月17日時点）と、名前を見比べました。

- 試した範囲の`type`、`basicType`、`errorType`の名前は、すべて型定義にありました。
- `LAMBDA`だけのセルの`errorSubType`は、VBA版では`FunctionInCell`でした。型定義にあるのは`LambdaInCell`です。
- VBA版は`String`を返すので、中身を取り出すには別にJSONパーサーが必要です。

Office.jsを実際に動かして比べたわけではありません。

## 見つけるまでの流れ

1. 型ライブラリの差分で、新しいメンバーとして見つけた。
2. どんな値でも1004になり、処理もすぐ終わるので、未実装か無効化中と推測した。
3. `EXCEL.EXE`の中に`VbaRangeValuesAsJson`という文字列があった。周りには`ChangeGate.…`など、ほかのフラグ名が並んでいた。
4. 同じ場所の短い名前をレジストリのフラグ名と照合すると、多くが`Microsoft.Office.Excel.`＋短い名前だった。そこから正式名を推定した。
5. 設定してExcelを開き直すと動いた。**無効化中が正解だった。**

「型ライブラリに載っているのに動かない」メンバーがほかに出たときも、同じ手順で調べられるかもしれません。

## まだ試していないこと

- [ ] 画像（`WebImage`、セル内画像）
- [ ] 株価や地理などのリンクされたデータ型（`LinkedEntity`）
- [ ] Python in Excelのオブジェクト
- [ ] 32bit版Excel、Insider以外のチャネル

## 検証に使ったもの

| ファイル | 内容 |
|---|---|
| [Probe5.bas](../../../../src/modules/Probe5.bas) | 有効にした後の読み書き、往復、速度のテスト |
| [unlocked_result.txt](xlflow-result/unlocked_result.txt) | その結果 |
| [read_result.txt](xlflow-result/read_result.txt)、[write_result.txt](xlflow-result/write_result.txt)、[cond_result.txt](xlflow-result/cond_result.txt) | 有効にする前の結果（`ValuesAsJson`の呼び出しはすべて1004） |

「すぐ試せる例」のエンティティ、保存後の確認、「書き込み先の状態」は、上のテストとは別に、PowerShellからExcelを操作して確認しました。
