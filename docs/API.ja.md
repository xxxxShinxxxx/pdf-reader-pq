# PDF Reader PQ 1.0.3 API

[English](API.md) · [エラーと復旧](ERRORS.ja.md) · [旧版からの移行](MIGRATION.ja.md)

PDF Reader PQは、Windows版ExcelのPower Query `Pdf.Tables`を使用するVBAライブラリです。配布物は単一の標準BASで、追加の参照設定は不要です。日本語版または英語版のどちらか一方を、利用するVBAプロジェクトへ取り込んでください。

対応環境や制約については[互換性・制限](COMPATIBILITY.md)を参照してください。

## 差し替え可能な呼出し

同じ言語の対応エンジンへ交換する業務マクロでは、`PDF_ReadText`、`PDF_ReadTextFromPath`、`PDF_GetLastError` をモジュール名なしで呼び出します。PQ 版のモジュール名は `modPdfReaderPQ`、JS 版は `modPdfReaderJS` です。モジュール名を明記した呼出しや `Application.Run` の文字列に旧名を含む場合は、交換時に呼出し先を更新します。同一ブックに取り込む読取り BAS は1本です。JS 1.0.4との同言語BASの往復交換を確認しています。抽出結果自体の一致は保証しません。

```vb
ok = PDF_ReadText(pdfPath)
Set result = PDF_ReadTextFromPath(pdfPath)
Set diagnostic = PDF_GetLastError()
```

[共通契約と交換試験](COMMON_CONTRACT.ja.md)

## 1. シートへ出力する

```vb
Public Function PDF_ReadText( _
    Optional ByVal pdfPath As Variant, _
    Optional ByVal showText As Variant, _
    Optional ByVal showLayout As Variant) As Boolean
```

| 引数 | 内容 |
|---|---|
| `pdfPath` | PDFの絶対パス。省略時はファイル選択ダイアログを開く。文字列、または文字列を含む単一セルのRangeを指定できる。明示した空文字は選択ダイアログを開かず失敗する。 |
| `showText` | 文字シートの表示。省略時は`True`。Boolean、またはBooleanを含む単一セルを指定する。文字列`"True"`や数値`1`は使用しない。 |
| `showLayout` | レイアウトシートの表示。型と既定値は`showText`と同じ。 |

読み取り、必要な出力、重要な終了処理が完了すると`True`を返します。任意の表示・外観の警告だけなら`True`です。取消や失敗では`False`を返し、詳細は`PDF_GetLastError`で取得します。

出力先は、BASを取り込んだ**`ThisWorkbook`**です。アクティブブックを出力先として選びません。ブックを自動保存しません。

| 版 | 文字シート | レイアウトシート |
|---|---|---|
| 日本語 | `PDF文字` | `PDFレイアウト` |
| 英語 | `PDF Text` | `PDF Layout` |

両シートは、非表示指定でも更新します。両方を非表示にするには、同じブックに別の表示シートが必要です。管理外の同名シートや保護された出力先は変更せず失敗します。

```vb
Public Sub ReadPdfToSheets()
    Dim ok As Boolean
    Dim diagnostic As Object

    ok = PDF_ReadText("C:\PDF\sample.pdf", True, True)
    Set diagnostic = PDF_GetLastError()
    If diagnostic Is Nothing Then
        Debug.Print "診断情報を取得できませんでした。"
        Exit Sub
    End If

    Debug.Print ok, diagnostic("Severity"), diagnostic("OutputState")
    If Not ok Then
        Debug.Print diagnostic("ErrorCode"), diagnostic("ErrorMessage")
        Exit Sub
    End If
    If Len(CStr(diagnostic("Warnings"))) > 0 Then Debug.Print diagnostic("Warnings")
End Sub
```

ファイルを選択する場合は`ok = PDF_ReadText()`とします。これらはVBAのマクロから呼び出します。ワークシートのセル数式としては実行できません。

## 2. データだけを取得する

```vb
Public Function PDF_ReadTextFromPath( _
    ByVal pdfPath As String, _
    Optional ByVal showProgress As Boolean = True) As Object
```

出力シートを作成・更新せず、遅延バインディングのDictionaryを返します。`pdfPath`は必須です。`showProgress=False`では、`StatusBar`と`DisplayStatusBar`を取得も変更もしません。取消処理はこの表示指定と独立しています。

### 既存の9キー

| キー | 型 | 内容 |
|---|---|---|
| `Success` | Boolean | 必要な処理が完了したとき`True`。 |
| `ErrorCode` | String | 失敗のコード。成功時は空文字。 |
| `ErrorMessage` | String | 人が読むための説明。成功時は空文字。日本語版と英語版で言語が異なる。 |
| `PdfPath` | String | 成功時は検証・正規化後の絶対パス。失敗時は検証が進んだ範囲のパスで、入口で拒否された場合などは空文字になる。入力時の表記の完全一致は保証しない。 |
| `Text` | String | PQのPage項目から組み立てた本文。行内の文字列を空白で連結し、行を改行で区切る。1セルの文字数を超える場合がある。 |
| `PageCount` | Long | PQが返した異なるPage項目の数。PDFの物理的な全ページ数を保証する値ではない。 |
| `RawRows` | Emptyまたは2次元Variant配列 | ページ行。両次元とも1始まり。第1列はLongのページ番号、第2列以降はString。Page項目がなければEmpty。 |
| `Tables` | Collection | 各要素は1始まりの2次元Variant配列。セル値はString。表の元の列数と末尾の空列を保持する。文字を含まない表は含めない。 |
| `TableInfo` | Collection | `Tables`と同じ件数・順序のDictionary。構造は次表のとおり。 |

`TableInfo(i)`は`Tables(i)`に対応します。Collectionの添字も1始まりです。

| TableInfoのキー | 型 | 内容 |
|---|---|---|
| `Id` | String | 表の識別子。 |
| `Name` | String | PQから得た表の名前。 |
| `RowCount` | Long | 対応する表配列の行数。 |
| `ColumnCount` | Long | 対応する表配列の列数。 |

本文がなく、利用可能な表だけがあるPDFでも、データAPIは成功する場合があります。その場合、`Text`は空文字、`PageCount`は0、`RawRows`はEmptyになり得ます。シートAPIにはページ単位の文字データが必要です。

失敗時は、`Text=""`、`PageCount=0`、`RawRows=Empty`、`Tables`と`TableInfo`は空のCollectionです。不完全な抽出結果を成功データとして返しません。Dictionary自体を生成できない場合は`Nothing`を返すことがあります。

### 追加の診断9キー

| キー | 型 | 内容 |
|---|---|---|
| `Severity` | Long | 0:正常、1:警告付き成功、2:今回の失敗、3:復旧が必要。 |
| `ErrorStage` | String | 主エラーの工程。診断用で、表示文言とは別。 |
| `NativeErrorNumber` | Long | 保存できた主エラーの元のErr.Number。該当しない場合は0。 |
| `NativeErrorSource` | String | 元のErr.Source。 |
| `NativeErrorDescription` | String | 元のErr.Description。 |
| `Warnings` | String | 警告の説明。複数の場合は改行で連結。Collectionではない。 |
| `RecoveryRequired` | Boolean | この呼出しの結果がSeverity 3なら`True`。 |
| `RecoveryScope` | String | 空文字、`WORKBOOK`、`MODULE_SESSION`。詳細は[エラーと復旧](ERRORS.ja.md)。 |
| `OutputState` | String | 出力の状態。データAPIでは通常`UNTOUCHED`。 |

キー名で参照してください。Dictionaryのキー数や列挙順に依存しないでください。

```vb
Public Sub ReadPdfAsData()
    Dim result As Object
    Dim tables As Collection, metadata As Collection
    Dim rows As Variant, table As Variant
    Dim info As Object

    Set result = PDF_ReadTextFromPath("C:\PDF\sample.pdf", False)
    If result Is Nothing Then
        Debug.Print "結果オブジェクトを取得できませんでした。"
        Exit Sub
    End If
    If Not CBool(result("Success")) Then
        Debug.Print result("Severity"), result("ErrorCode"), result("ErrorMessage")
        Exit Sub
    End If

    Debug.Print result("PageCount"), Len(CStr(result("Text")))
    If Not IsEmpty(result("RawRows")) Then
        rows = result("RawRows")
        Debug.Print UBound(rows, 1), UBound(rows, 2), rows(1, 1)
    End If
    Set tables = result("Tables")
    Set metadata = result("TableInfo")
    If tables.Count > 0 Then
        table = tables(1)
        Set info = metadata(1)
        Debug.Print info("Id"), info("RowCount"), info("ColumnCount")
        Debug.Print table(1, 1)
    End If
End Sub
```

データAPIは、数式に見える文字列もデータのまま返します。独自にセルへ転記する場合は、文字列書式とアポストロフィによる保護など、数式化させない書込みを呼出し側で行ってください。`Text`全体を1セルへ収めることも保証していません。

## 3. 直近の診断を取得する

```vb
Public Function PDF_GetLastError() As Object
```

`ErrorCode`、`ErrorMessage`と上記の診断9キーを持つDictionaryを返します。`Success`や抽出データは含みません。割当て不能時は`Nothing`です。

通常は直近に受け付けたAPI呼出しの結果を示します。再入を`BUSY`で拒否した呼出しは、進行中の主呼出しの診断を上書きしません。出力だけに復旧制限が残っていても、その後の正常なデータ取得の診断は成功を示します。出力の制限は独立して保持され、次のシートAPI呼出しで通知されます。

## 表示と生成範囲

ステータスバーには現在の処理工程を表示します。

- PDF Reader PQ：PDFを読み取っています
- PDF Reader PQ：データを解析しています
- PDF Reader PQ：シートを更新しています
- PDF Reader PQ：終了処理を行っています

生成シートの管理範囲は、A1から管理情報に記録された最終行・最終列までです。見出しも含みます。管理範囲内の独自書式、コメント、数式、入力規則などの保持は保証しません。復旧時の独自数式は、退避時の計算結果を値として戻す範囲です。

独自帳票はデータAPIで作成するか、結果を別シートへ転記してください。既存出力シートは通常の更新で同じシートを使い続けます。実行ボタンは生成しません。

## 対応範囲と上限

- Windows版Excelの32bit／64bit向けです。動作には、そのExcelで利用できるPower Queryの`Pdf.Tables`が必要です。追加参照、OCR、独自PDF解析、パスワード解除、代替読取りエンジンは提供しません。
- 日本語PDF・日本語パス、ローカルの絶対パス、ExcelとPQからアクセスできる標準UNCパスを対象とします。相対パス、URL、デバイス形式のパスは受け付けません。ネットワーク側の権限・資格情報・プライバシー設定は利用環境で必要です。
- PQの抽出結果に依存するため、元PDFの見た目、結合、罫線、読み順、全ページ数を完全に再現するものではありません。
- PQの同期実行中は即時のEsc中断を保証しません。安全な境界で取消を受け付け、書込み・復旧・重要な終了処理を途中放棄しません。

| 制限 | 現在の上限 |
|---|---|
| 1つの転送文字列／出力セルの文字列 | 32,765 UTF-16コード単位。長い文字列は切り捨てず失敗する。 |
| データAPIの内部転送 | 100,000行、データ列256列、2,000,000セル。セル数には内部の管理4列も含む。 |
| 内部転送の文字量 | 16,000,000 UTF-16コード単位。識別子・名前なども含む。 |
| 各出力シートの管理範囲 | 見出しを含め100,000行、120列、2,000,000セルまで。文字シートは4列。 |

シートAPIは読取り段階にも出力用の上限を適用します。ページ見出しや間隔の分だけ、書ける本文行数は小さくなります。ブック形式の実際の行列上限がより小さい場合は、その上限を適用します。これらは成功を保証する容量ではなく、32bit環境や他のブックの使用状況によっては、上限未満でもメモリ等の制約で失敗します。

ライブラリは必要なExcel設定を取得して終了時に復元し、自分が作成した一時ブックだけを処理します。計算モードは変更しません。選択セル・スクロール位置・ウィンドウ状態の完全一致は保証しません。API内部でMsgBoxを表示したり、`End`、`Stop`、`Application.Quit`で呼出し元を終了させたりしません。

MIT License · Copyright (c) 2026 Shin
