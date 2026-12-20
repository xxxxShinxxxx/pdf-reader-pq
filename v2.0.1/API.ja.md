# PDF Reader 2.0.1　VBAからの使い方

PQ版とJS版で同じ呼び方を使えます。1ブックには使う製品・言語のBASを1本だけ取り込みます。コード例は別の標準モジュールに置いてください。

## PDFを選んで出力する

```vb
Public Sub ImportReport()
    Call PDF_Import()
End Sub
```

引数をすべて省略すると、ファイル選択を開く直前にアクティブだったブックに、既定の「PDFレイアウト」を出力します。Alt+F8やボタンから実行する場合は上記のSubを指定します。キャンセルするとシートを変更しません。

## 結果を使う

```vb
Public Sub ImportDetails()
    Dim r As Object
    Set r = PDF_Import(outputMode:=PDF_OUTPUT_CELLS, _
                       outputWorkbook:=ThisWorkbook, _
                       sheetName:="明細", numberIfExists:=True)
    If r Is Nothing Then Exit Sub
    If r("ReadSucceeded") Then Debug.Print r("PageCount"), r("Text")
    If r("WriteSucceeded") Then Debug.Print r("WorkbookName"), r("SheetName")
    If Not r("Success") Then Debug.Print r("ErrorCode"), r("ErrorMessage")
End Sub
```

### 公開関数

| 関数 | 用途と戻り値 |
|---|---|
| `PDF_Read(pdfPath)` | パス必須。選択画面を開かず、シートを作らずにデータをDictionaryで返します。 |
| `PDF_Import([pdfPath], [outputMode], [outputWorkbook], [sheetName], [numberIfExists], [showSheet])` | データを取得し、1種類の帳票を出力します。戻り値を使わない呼び方もできます。 |
| `PDF_PickFile()` | 選択したパスを文字列で返します。キャンセル・失敗は空文字です。理由は診断で確認できます。 |
| `PDF_GetLastError()` | 直近の診断を独立したDictionaryで返します。 |
| `PDF_Version()` | 製品の版番号を文字列で返します。 |
| `PDF_ResetRecovery([force])` | アクティブなブックの出力制限を確認します。解除条件は下記を参照してください。 |

### 引数

- **pdfPath** はPDFの絶対パス、標準UNCパスまたは文字列が入った単一セルです。`PDF_Import` で引数を省略した場合だけ選択画面を開きます。空文字を明示すると `EMPTY_PATH` です。`PDF_PickFile()` を先に呼んだ場合はキャンセルを確認してからパスを渡してください。
- **outputMode** は `DEFAULT_OUTPUT_MODE` を使います。初期値は `PDF_OUTPUT_LAYOUT`（1、PDFレイアウト）です。`PDF_OUTPUT_ROWS`（2、PDF行）は行別、`PDF_OUTPUT_CELLS`（3、PDFセル）は空白セルを除き1セル1行で出力します。
- **outputWorkbook** は同じExcelで開いているWorkbookまたはブック名です。省略時は関数の入口でActiveWorkbookを確定します。対象がない場合や閉じられた場合、別のブックには振り替えません。従来の出力先に固定する場合は `outputWorkbook:=ThisWorkbook` と指定します。
- **sheetName** は名前または出力先ブックのWorksheetです。省略時は帳票別の定数を使います。
- **numberIfExists** の既定は `DEFAULT_NUMBER_IF_EXISTS = False` です。同名の既存シートは同じ帳票の管理情報を確認できる場合だけ更新します。Trueでは `明細(1)`、`明細(2)` の順で空いた名前を使用します。
- **showSheet** の既定は `DEFAULT_SHOW_SHEET = True` です。非表示にはほかの表示シートが必要です。表示設定に関する警告は `Warnings` で確認します。

進捗はステータスバーに文字で表示します。通常の独自メッセージと表示設定を復元します。大文字で完全一致する `FALSE` は残留表示と区別できないため消去します。

## 戻り値の読み方

`PDF_Read` と `PDF_Import` は、通常の成功、取消、エラー、再入拒否で同じキーを返します。Dictionary自体の作成ができない例外は対象外です。

| 状態 | Success | ReadSucceeded | WriteSucceeded |
|---|---|---|---|
| Read成功 | True | True | False |
| Import成功 | True | True | True |
| 出力先の事前検査や読取りで失敗 | False | False | False |
| 取得後に出力失敗 | False | True | False |
| 書込み検証後に重大な後処理エラー | False | True | True |

- 取得済みなら `PdfPath`、`Text`、`PageCount`、`RawRows`、`Tables`、`TableInfo` を参照できます。`RawRows` は先頭列がページ番号の2次元配列です。データがない場合はEmptyです。`Regions` と `LicenseText` はJSの追加情報です。PQでは空のCollectionと空文字です。
- `WorkbookName`、`SheetName`、`OutputMode` は出力先情報です。未設定なら空文字・空文字・0です。出力済みの判断には `WriteSucceeded` と `OutputState` を使います。`PUBLISHED` は書込み検証済み、`UNTOUCHED` は未変更、`ROLLED_BACK` は復元済み、`ROLLBACK_FAILED` は復元失敗です。出力済みなら安易に再実行しないでください。
- 診断項目は `ErrorCode`、`ErrorMessage`、`ErrorStage`、`Severity`、`NativeErrorNumber`、`NativeErrorSource`、`NativeErrorDescription`、`Warnings`、`RecoveryRequired`、`RecoveryScope`、`OutputState`、`LastCallBusy` です。警告だけなら成功になることがあります。
- 再入拒否時は `BUSY` と `LastCallBusy=True` を返します。実行中の診断は保持し、元の処理が戻った後はその処理の診断を取得できます。

### 復旧時の注意

出力を復元できなかった場合は上書き保存を避け、退避値とブックの内容を確認してください。`PDF_ResetRecovery()` は対象に未解決の制限があればFalseを返します。対象ブックの手動復旧を確認し、そのブックをアクティブにしてから `PDF_ResetRecovery(True)` を使うと、そのブックの制限だけを解除します。データを修復する機能はありません。`MODULE_SESSION` は強制解除できません。Excelの設定と残った一時ブックを確認し、復旧後にマクロを含むブックを開き直します。

### 1.xからの移行

`PDF_ReadTextFromPath(path)` は `PDF_Read(path)` に、`PDF_ReadAndWrite(...)` は `PDF_Import(...)` に変更します。旧 `PDF_ReadText` のBoolean判定は `Set r = PDF_Import(...)` と `r("Success")` に変更します。結果を使わない場合は `Call PDF_Import()` で実行できます。旧関数の別名はありません。
