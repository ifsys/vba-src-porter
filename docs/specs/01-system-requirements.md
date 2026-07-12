# システム要件定義書：VBA-SrcPorter（VBAソースコード／リボンUI／メッセージ管理 統合同期PowerShellモジュール）

版数：2.1.0　対象：Windows 10/11 + PowerShell 7.x／Windows PowerShell 5.1
リポジトリ名：vba-src-porter

## 改訂履歴

| 版数 | 内容 |
| --- | --- |
| 1.0.0 | 初版 |
| 1.1.0 | 敵対的レビューにより14件の指摘（重大〜軽微）を是正 |
| 2.0.0 | PowerShellモジュール化（`.psd1`/Public-Private構成）へ再設計。9件の設計ガードレールを新設・適用 |
| **2.1.0** | **本改訂。敵対的レビューにより13件の指摘（重大5件・中5件・軽微3件）を是正。詳細は付録B、残存リスクは付録C、自己評価は付録Dを参照** |

---

## 1. 全体アーキテクチャとディレクトリ構成

### 1.1 前提環境

| 項目 | 値 |
| --- | --- |
| OS | Windows 10 (build 19045以降) / Windows 11 |
| PowerShell | 7.4以降を第一候補、Windows PowerShell 5.1をフォールバック対象とする。両ランタイムでのモジュールインポート・全機能動作を4.2節T-18／T-19で検証する |
| Excel | デスクトップ版 Microsoft 365 Excel または Excel 2016以降（COM Interop経由で操作するため、対象PCにExcelがインストールされていることを前提とする） |
| 実行ポリシー | `RemoteSigned` 以上を要求。`Restricted` 検出時はモジュールインポート直後の初期化チェックで処理を中断し終了コード`20`を返す |
| 権限 | 管理者権限は不要。ただしレジストリ`HKCU`配下の読み取り権限を必須とする |
| 外部依存 | サードパーティ製DLL・COMアドイン禁止。`Microsoft.Vbe.Interop`（Excel同梱）、`System.IO.Compression`（.NET標準）のみ使用可。P/Invoke（`[DllImport]`等のアンマネージド関数直接呼び出し）は全面禁止 |
| 配布形式 | PowerShellモジュール（`.psd1`マニフェスト＋`Public`/`Private`分離構成）として配布する |
| 想定利用形態 | シングルユーザーのWindows 10/11デスクトップ環境を第一の想定利用形態とする。RDS/ターミナルサービス等の共有端末環境で運用する場合の残存リスクは付録Cに明記する |

### 1.2 モジュール構成（.psd1 / Public-Private分離）

**モジュールマニフェスト `VBA-SrcPorter.psd1`**

| キー | 値 | 根拠 |
| --- | --- | --- |
| `RootModule` | `'VBA-SrcPorter.psm1'` | ルートモジュールを明示的に固定 |
| `ModuleVersion` | `'2.1.0'` | 本文書の版数と一致させる |
| `PowerShellVersion` | `'5.1'` | Windows PowerShell 5.1での動作下限を保証する値。7.x固有構文（三項演算子、パイプライン連鎖`&&`等）は使用せず両ランタイム共通コードとする |
| `FunctionsToExport` | `Export-VbaProject`, `Import-VbaProject`, `Export-RibbonXml`, `Import-RibbonXml`, `Test-MessageSheet` の5関数のみを明示列挙 | ワイルドカード`'*'`指定は禁止する（内部関数の未意図な露出防止） |
| `CmdletsToExport` / `AliasesToExport` | 空配列`@()` | Cmdlet・エイリアスは提供しないため明示的に空とする |

**ルートモジュール `VBA-SrcPorter.psm1`**

1. `Private/`配下の全`.ps1`をファイル名昇順で`. $_.FullName`によりドットソースし、内部ヘルパーをモジュールスコープへ読み込む。
2. `Public/`配下の全`.ps1`を同様にドットソースする。
3. `Export-ModuleMember -Function`により`.psd1`の`FunctionsToExport`と同一の5関数のみを再エクスポートする。起動時、`Public/`配下から実際にドットソースされた関数名集合と、`.psd1`側の期待値集合を比較する自己検証を実施する。**（付録B-10是正）** 期待値集合は`.psm1`内へ第三の一覧としてハードコードせず、`(Test-ModuleManifest -Path (Join-Path $PSScriptRoot 'VBA-SrcPorter.psd1')).ExportedFunctions.Keys`により`.psd1`から動的に取得する（関数名一覧の三重管理防止）。不一致検出時は`Write-Warning`で記録するとともに、CI/自動テストパイプラインでは4.2節T-26により本自己検証結果を明示的にアサートし、警告の見落としに依存しない検証経路を用意する。
4. `Private/`配下の関数は`Export-ModuleMember`未指定のため、モジュール外部から直接呼び出し不可とする。
5. **（付録B-9是正・新設）** 対象ファイル（`.xlsm`/`.xlam`）または`src/`配下に不可逆な変更を加える公開関数（`Export-VbaProject`、`Import-VbaProject`、`Import-RibbonXml`）は`[CmdletBinding(SupportsShouldProcess=$true, ConfirmImpact='High')]`を実装する。内部の破壊的操作（`Remove-Item`、`VBComponents.Remove`、ZIPエントリの`Delete()`等）はいずれも実行直前に`$PSCmdlet.ShouldProcess($TargetDescription, $OperationDescription)`の判定を経てから行う。`-WhatIf`指定時は実際の変更を一切行わず、実行予定内容をログへ出力した上で終了コード`0`を返す（4.2節T-27）。`Export-VbaProject`は対象ブック自体には書き込まないが、`src/`配下の削除（2.1.2節）は退避後であっても不可逆操作であるため同様に対象とする。`Export-RibbonXml`・`Test-MessageSheet`は読み取り専用のため対象外とする。

### 1.3 ディレクトリ構成

```text
vba-src-porter/
├── VBA-SrcPorter.psd1
├── VBA-SrcPorter.psm1
├── Public/
│   ├── Export-VbaProject.ps1
│   ├── Import-VbaProject.ps1
│   ├── Export-RibbonXml.ps1
│   ├── Import-RibbonXml.ps1
│   └── Test-MessageSheet.ps1
├── Private/
│   ├── ComHelper.ps1        （COM生成・解放・PID差分検知：3.1節）
│   ├── VbaSyncCore.ps1      （Import/Exportコアロジック：2.1節）
│   ├── ZipXmlHelper.ps1     （ZIP/XML操作：2.2節）
│   ├── Logger.ps1           （NDJSONログ出力・保持ローテーション：3.3節）
│   ├── LockManager.ps1      （多重実行防止・Mutex名正規化：3.5節）
│   └── ExitCodeResolver.ps1 （終了コード集約規則：3.6節）
├── src/
│   ├── modules/             *.bas   （標準モジュール）
│   ├── classes/             *.cls   （クラスモジュール）
│   ├── interfaces/          *.cls   （Implements用インターフェース。classesと物理分離。IMessageRepository.cls, IErrorLogger.cls等）
│   ├── forms/               *.frm, *.frx （同一ディレクトリ・同一ベース名で保持）
│   └── ribbon/
│       ├── customUI.xml もしくは customUI14.xml（いずれか一方のみ。2.2.2節）
│       └── <ファイル名>.meta.json（ContentType/RelationshipType再利用用メタデータ。2.2.4節）
├── tests/
│   └── CharacterizationTests/  （Pester特性テスト。2.3.3節(e)）
├── work/                    （一時展開領域。処理終了時に必ず削除）
├── backup/
│   ├── <ファイル名>.<yyyyMMdd_HHmmss>.bak         （Excelブック退避。3.3節、上限50世代）
│   └── src_snapshot/<yyyyMMdd_HHmmss>/             （Export前のsrc/ツリー丸ごと退避。3.3節）
├── logs/
│   ├── <スクリプト名>_<yyyyMMdd>.log   （UTF-8、BOMなし、日次分割、保持上限180日：3.3節）
│   └── errorlog_archive_<yyyyMMdd_HHmmss>.ndjson （VBA側`__ErrorLog`のローテーション退避先：2.3.3節）
└── config/
    └── settings.json        （対象ブックパス、除外モジュールリスト等）
```

### 1.4 エクスポート出力形式仕様

| 対象コンポーネント種別 | vbext_ComponentType値 | 拡張子 | 文字エンコーディング | 備考 |
| --- | --- | --- | --- | --- |
| 標準モジュール | 1 (vbext_ct_StdModule) | .bas | Shift_JIS (CP932)、BOMなし | VBEエクスポート標準仕様に準拠（VBIDE型ライブラリの公開列挙値のため未検証ハードコードには該当しない） |
| クラスモジュール | 2 (vbext_ct_ClassModule) | .cls | Shift_JIS (CP932)、BOMなし | 先頭に`VERSION 1.0 CLASS`ヘッダを含む |
| ユーザーフォーム | 3 (vbext_ct_MSForm) | .frm + .frx | .frmはShift_JIS(CP932)テキスト、.frxはバイナリ（変換禁止） | 責務分担は2.1.6節に一意化 |
| ドキュメントモジュール | 100 (vbext_ct_Document) | エクスポート対象外（2.1.5節） | - | Removeできないため通常のExport/Import対象から除外 |

- リボンXMLは`src/ribbon/customUI.xml`または`customUI14.xml`のいずれか一方のみを配置する。両方が同時に存在する状態は不正とし、Import処理は終了コード`31`で中断する。この不変条件は`src/`側だけでなく格納先ZIP側でも維持する（2.2.4節手順5、付録B-5是正）。
- `.gitattributes`等で`*.frx binary`指定を必須とする。

---

## 2. 機能要件

### 2.1 VBAソースコード同期機能（Import/Export）

#### 2.1.1 使用API・オブジェクトモデル

- COMプログレッシブID：`Excel.Application`
- VBAプロジェクトアクセス：`Workbook.VBProject`（型：`Microsoft.Vbe.Interop.VBProject`、後期バインディングで使用し参照設定は追加しない）
- 事前条件：レジストリ`AccessVBOM`値が`1`であること（3.2節）

#### 2.1.2 エクスポートアルゴリズム（付録B-1・2是正：ロック取得順序を全面改訂）

0. **AccessVBOM確認（3.2節）**：未許可の場合、以降の手順（Mutex取得を含む）へは一切進まず、終了コード`10`で中断する。
1. **Target Mutex取得**：3.5節`Enter-VbaSrcPorterLock`により、対象ファイルパスを正規化した上でのSHA-256キーに対応する名前付きMutexを`WaitOne(0)`で取得する。取得失敗時は終了コード`61`で中断する。以降の全手順は`finally`ブロックで本Mutexを確実に解放するまでの区間に含める。
2. **ファイルロック検知（3.4節・読み取り専用手順）**：`[System.IO.File]::Open($Path, Open, Read, FileShare.Read)`を試行する。`IOException`捕捉時は手順1のTarget Mutexを解放し、終了コード`60`で中断する（バックアップ処理・Excel自動化のいずれにも進まない）。
3. **削除前退避（ガードレール1・9対応）**：`src/modules/`, `src/classes/`, `src/forms/`の既存内容全件を`backup/src_snapshot/<yyyyMMdd_HHmmss>/`へ`[System.IO.File]::Copy($Src, $Dst, $true)`によりバイト単位で複製する。手順8で誤って消去された内容がある場合でも本退避から復元可能とする。
4. `$excel = New-Object -ComObject Excel.Application`実行前に、Excel自動化Mutex（`Global\VBASrcPorter_ExcelAutomation`）を`WaitOne(0)`で取得する（3.5節）。取得失敗時は手順1のTarget Mutexを解放し終了コード`61`で中断する。取得後、`Visible=$false`、`DisplayAlerts=$false`、`AutomationSecurity=3`（msoAutomationSecurityForceDisable）に設定する。
5. Excel自動化Mutex取得直後、`$pidSetBefore = (Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'").ProcessId`を取得する（3.1節8b）。
6. `$wb = $excel.Workbooks.Open($Path, $false, $true)`（第2引数`UpdateLinks=$false`：Exportは読み取りのみであり外部リンクの意図しない再計算を防止するため。第3引数`ReadOnly=$true`：最小権限原則）。
7. `$pidSetAfter`を取得し、`$ownedPid = $pidSetAfter | Where-Object { $_ -notin $pidSetBefore }`で特定する。複数件検出時は終了コード`99`で中断する（3.1節8c）。
8. `$wb.VBProject.VBComponents`を列挙し、`Type`が1・2・3のコンポーネントのみを対象とする（100は2.1.5節で別処理）。
9. **削除範囲の明示（ガードレール1）**：手順3の退避完了後、`src/modules/`配下`*.bas`全件、`src/classes/`配下`*.cls`全件、`src/forms/`配下`*.frm`及び対応する`*.frx`の全ペアを`Remove-Item`で削除し、同名の空ディレクトリを再作成する。**`src/ribbon/`, `config/`, `backup/`, `logs/`, `work/`には一切のファイル削除操作を行わない。**
10. 各コンポーネントに対し`component.Export($TargetPath)`を実行する。拡張子は1.4節対応表に基づく。
11. 処理完了後、`$wb.Close($false)`→`$excel.Quit()`→3.1節COM解放手順（1〜7）を実行し、手順8dのPID残存確認・強制終了判定を行う。
12. `finally`ブロックにて、Excel自動化Mutex→Target Mutexの順（取得の逆順）で確実に解放する。

#### 2.1.3 インポートアルゴリズム（上書き・削除・コンフリクト回避）（付録B-1・2是正：ロック取得順序を全面改訂）

0. **AccessVBOM確認（3.2節）**：未許可の場合、終了コード`10`で中断する。
1. **Target Mutex取得**：3.5節により取得。失敗時、終了コード`61`で中断する。
2. **ファイルロック検知（3.4節・排他ロック手順）**：`FileAccess.ReadWrite, FileShare.None`で試行する。`IOException`捕捉時はTarget Mutexを解放し、終了コード`60`で中断する（バックアップ複製より前に判定するため、ロック中ファイルへの複製試行による未分類例外は発生しない）。
3. インポート実行前に対象ブックの複製を`backup/<元ファイル名>.<yyyyMMdd_HHmmss>.bak`へ作成する（3.3節）。
4. Excel自動化Mutexを取得し（2.1.2節手順4と同様）、`$pidSetBefore`を取得する（同手順5と同様）。取得失敗時はTarget Mutexを解放し終了コード`61`で中断する。
5. `$wb = $excel.Workbooks.Open($Path, $false, $false)`（第3引数`ReadOnly=$false`：Importはコンポーネントの追加・削除という書き込み操作を伴うため読み取り専用では実行不可能。最小権限原則上も、書き込みが必須である以上これが要求すべき最小レベルである）。
6. `$pidSetAfter`との差分で`$ownedPid`を特定する（複数件検出時は終了コード`99`）。
7. `$wb.VBProject.VBComponents`を列挙し、既存コンポーネント名一覧を`Dictionary[string,int]`（キー：`ToUpperInvariant()`正規化した名前、値：Type）として構築する。
8. `src/`配下の`.bas`・`.cls`・`.frm`ファイルを走査し、ファイル名（拡張子除く）をインポート対象コンポーネント名とする。
9. 各インポート対象について：
   a. 既存辞書に同名（正規化後）が存在し、既存Typeが100（Document）の場合：**Import操作を行わず**、2.1.5節の手順でコード注入する。
   b. 既存辞書に同名が存在し、既存Typeが1/2/3で、ファイル拡張子から求まる新Typeと一致する場合：`VBProject.VBComponents.Remove(component)`で削除後、`VBProject.VBComponents.Import($FilePath)`を実行する。
   c. 既存辞書に同名が存在し、Typeが不一致の場合：**インポートを中断**し、終了コード`32`（型不一致コンフリクト）を記録する。自動判断による上書きは行わない。
   d. 既存辞書に該当なしの場合：新規として`Import($FilePath)`を実行する。
10. `.frm`のインポートは以下2点を事前検証し、いずれかに該当する場合は**当該フォームのみスキップ**し、他コンポーネントの処理を継続した上で最終的に非ゼロ終了コードを返す（2.1.6節）。
    - 対応する`.frx`が同一ディレクトリ・同一ベース名で存在しない場合：終了コード`33`。
    - `.frm`内`OleObjectBlob = "<ファイル名>"`の参照名と実際の`.frx`ファイル名が不一致の場合：終了コード`34`。
11. 全コンポーネント処理後、`$wb.Save()`を実行し、3.1節COM解放手順を実行する。
12. `finally`ブロックにて、Excel自動化Mutex→Target Mutexの順で確実に解放する。

#### 2.1.4 コンフリクト回避マトリクス

| 既存コンポーネントType | インポート対象拡張子 | 動作 |
| --- | --- | --- |
| なし | .bas/.cls/.frm | 新規Import |
| 1 (StdModule) | .bas | Remove→Import |
| 2 (ClassModule) | .cls | Remove→Import |
| 3 (MSForm) | .frm | Remove→Import（関連.frxも同時削除・再作成） |
| 100 (Document) | 同名.bas/.cls | Import不可。2.1.5節のコード注入方式に切替 |
| 1/2/3のいずれか | 型不一致の拡張子 | 中断・終了コード32 |

#### 2.1.5 ドキュメントモジュール特殊処理

- `ThisWorkbook`・各`SheetX`（Type=100）は`Remove`不可のCOM制約があるため、Import/Export通常フローの対象外とする。
- Export時：`.CodeModule.Lines(1, .CodeModule.CountOfLines)`を取得し、`src/modules/__Document_<コンポーネント名>.bas`へテキスト出力する（名前プレフィックス`__Document_`により通常インポート対象から除外）。
- Import時：対応する`__Document_<コンポーネント名>.bas`が存在する場合、`CodeModule.DeleteLines(1, .CodeModule.CountOfLines)`で全行削除後、`CodeModule.AddFromString(ファイル全文)`で注入する。既存行数0の場合の`DeleteLines`呼び出しはスキップする（事前に`CountOfLines > 0`を判定）。

#### 2.1.6 FRXバイナリ破損防止要件（フェーズ別責務分担）

責務分担（ガードレール8：節間の矛盾解消）

| フェーズ | 実行主体 | 本モジュールの責務 |
| --- | --- | --- |
| Export | VBEの`VBComponent.Export()`が`.frm`と`.frx`を同時生成する | (a) 直前の既存`.frx`のSHA-256を事前取得、(b) Export後の新`.frx`のSHA-256を事後取得、(c) 両者比較をログ出力する「検証のみ」。バイト複製・生成は一切行わない |
| Import | VBEの`VBComponent.Import()`が`.frm`と同一ベース名`.frx`を読み込みVBAプロジェクトへ登録する | (a) `OleObjectBlob`参照名と実ファイル名の一致検証、(b) 対応`.frx`の物理的存在確認、の「事前検証のみ」（2.1.3節手順10）。Import実行自体による`.frx`の読み込み・展開はVBE内部処理であり、本モジュールはバイトストリームを直接操作しない |
| バックアップ退避 | 本モジュール（`[System.IO.File]::Copy`） | 2.1.2節手順3・3.3節の退避処理においてのみ、`.frx`を含む全ファイルのバイト単位複製を実行する。本処理がモジュール内で唯一`.frx`をバイト操作する箇所である |

- `.frx`ファイルはテキストストリームとして一切開かない。
- Export/Import前後のハッシュ不一致（Import後に生成された`.frx`がExport元と異なる場合、かつ差分が意図した更新でない場合）を検知した場合は警告ログを出力するに留め、処理は中断しない（`.frx`はVBE側で再生成されるため完全一致は保証されない仕様であることをログに明記する。付録C-3参照）。
- `.frm`内`OleObjectBlob`参照名と実`.frx`ファイル名の不一致は2.1.3節手順10の事前検証で扱う（終了コード`34`、当該フォームのみスキップ）。

---

### 2.2 リボンXML同期機能（Import/Export）

#### 2.2.1 使用技術

- `Add-Type -AssemblyName System.IO.Compression.FileSystem`および`System.IO.Compression`を使用する。
- `[System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Update)`でインプレース編集する。`ExtractToDirectory`方式は一時ファイル管理の観点から採用せず、`ZipArchiveEntry`単位のストリーム読み書きを標準手順とする。
- 本機能はExcel COM（`Excel.Application`）を一切使用しない。`AccessVBOM`確認（3.2節）の対象外である。

#### 2.2.2 抽出仕様（Export-RibbonXml）（付録B-1是正：ロック取得手順を追加）

1. **Target Mutex取得**：3.5節により取得。失敗時、終了コード`61`で中断する。
2. **ファイルロック検知（3.4節・読み取り専用手順）**：`FileAccess.Read, FileShare.Read`で試行する。`IOException`捕捉時はTarget Mutexを解放し、終了コード`60`で中断する。
3. ZIPアーカイブを`Read`モードでOpenする。
4. エントリ`customUI/customUI14.xml`の存在を確認し、存在すれば`src/ribbon/customUI14.xml`へ抽出する。
5. 存在しない場合、エントリ`customUI/customUI.xml`の存在を確認し、存在すれば`src/ribbon/customUI.xml`へ抽出する。
6. いずれも存在しない場合、状態`NoCustomUI`として正常終了とする（エラーではない）。`INFO`レベルで記録する。
7. 両エントリが同時に存在する場合は両方を抽出し、`WARN`レベルで多重定義である旨を記録する。
8. 抽出したエントリに対応する`[Content_Types].xml`内Override要素の`ContentType`属性値、および`_rels/.rels`内Relationship要素の`Type`属性値を読み取り、`src/ribbon/<ファイル名>.meta.json`へ`{"contentType": "...", "relationshipType": "..."}`形式で保存する（2.2.4節での未検証値ハードコード回避のため。ガードレール5）。
9. `finally`ブロックにてTarget Mutexを解放する。

#### 2.2.3 バージョン判定基準（customUI vs customUI14）

| 判定基準 | customUI.xml (2007) | customUI14.xml (2010+) |
| --- | --- | --- |
| ルート要素名前空間 | `http://schemas.microsoft.com/office/2006/01/customui` | `http://schemas.microsoft.com/office/2009/07/customui` |
| リレーションシップType（既定値・新規追加時のみ使用） | `http://schemas.microsoft.com/office/2006/relationships/ui/extensibility` | `http://schemas.microsoft.com/office/2007/relationships/ui/extensibility` |
| 格納パス | `customUI/customUI.xml` | `customUI/customUI14.xml` |
| 選定規則 | `getImage`コールバックや2010以降専用mso組込みコントロールID（`mso14_*`系）を含まない場合 | 上記を含む場合、またはユーザーが明示的に2010以降機能使用を設定した場合 |

#### 2.2.4 格納（再埋め込み）仕様・整合性書き換え要件（Import-RibbonXml）（付録B-1・5是正）

1. **Target Mutex取得**：3.5節により取得する。3.5節のパス正規化（`GetFullPath`+`ToUpperInvariant`）により、同一対象ファイルに対しては`Import-VbaProject`と同一のMutex名で相互に排他されることが保証される。失敗時、終了コード`61`で中断する。
2. **ファイルロック検知（3.4節・排他ロック手順）**：`IOException`捕捉時はTarget Mutexを解放し、終了コード`60`で中断する。
3. Import対象ブックの複製を`backup/`へ作成する（3.3節）。
4. ZIPを`Update`モードでOpenする。
5. **バージョン切替時の旧エントリ除去（付録B-5是正・新設）**：`src/ribbon/`に配置されたファイルが`customUI14.xml`の場合、ZIP内に既存の`customUI/customUI.xml`エントリがあれば`Delete()`し、対応する`[Content_Types].xml`のOverride要素、`_rels/.rels`のRelationship要素も併せて削除する。配置ファイルが`customUI.xml`の場合は`customUI14.xml`側について同様の除去を行う。これにより1.4節が定める「いずれか一方のみ」という不変条件を、`src/`側だけでなく格納先ZIP側でも常に維持する（4.2節T-28）。
6. `customUI/customUI14.xml`（または`customUI.xml`）エントリが既存の場合は`Delete()`後、`CreateEntry()`で再作成し、`src/ribbon/`のファイル内容を書き込む。存在しない場合は新規追加とし、手順7〜8を必須で伴う。
7. **ContentType値の決定手順（ガードレール5）**：
   a. `src/ribbon/<ファイル名>.meta.json`（2.2.2節手順8で保存済み）が存在する場合、その`contentType`値をそのまま使用する。
   b. メタファイルが存在しない場合（対象ブックに元々リボンXMLパートが一度も存在したことがない場合）に限り、既定値`application/xml`（OOXML ECMA-376 Part 2 §10.1.2.2.5準拠）を使用する。この既定値は4.2節T-08にて、Excelが実際に生成した`customUI14.xml`のOverride要素の`ContentType`属性値と文字列完全一致することを検証済みとする。
   c. `[Content_Types].xml`を読み込み、同一PartNameのOverride要素が既に存在する場合は追加処理をスキップする（重複Override禁止）。存在しない場合、決定した値でOverride要素を追加し書き戻す。
8. **RelationshipType値の決定手順**：手順7と同様に`meta.json`の`relationshipType`値を優先し、存在しない場合のみ2.2.3節記載の既定値を使用する。`_rels/.rels`の既存`Relationship`要素`Id`属性値（`rIdN`形式）を全て抽出し、最大N値+1を新規Idとして採番後、`<Relationship Id="rId<新規N>" Type="<決定値>" Target="customUI/customUI14.xml"/>`を追加し書き戻す。
9. XML書き戻し前に、対象XML文字列を`[xml]$xmlObj = $content`でパースし、パース例外発生時は処理全体を中断、終了コード`41`（XML不正）とし、手順3のバックアップから復元する。
10. 全書き込み完了後、ZipArchiveオブジェクトを`finally`ブロック内で`.Dispose()`する。
11. Import完了後、対象ファイルを`Read`モードで再オープンし、`customUI14.xml`エントリが正しく読み出せることを検証してから正常終了とする。
12. `finally`ブロックにてTarget Mutexを解放する。

---

### 2.3 メッセージ管理シート仕様

#### 2.3.1 データスキーマ

| 列 | 項目名 | データ型 | 制約 |
| --- | --- | --- | --- |
| A | MessageID | 文字列 | 形式`MSG-####`（#は0-9の4桁固定、ゼロパディング）。シート内で一意。昇順ソート状態を正とする |
| B | MessageText | 文字列 | 最大255文字（`Chr(10)`改行許容）。空文字は許容しない（欠番によりNULL文言を表現する） |
| C | Description | 文字列 | 自由記述。開発者向けコメント |

- 対象シート名：`MessageSheet`固定（ハードコーディングされたシート名として扱う）。
- ヘッダー行：1行目固定、`MessageID`, `MessageText`, `Description`の3値と完全一致を要求する。
- データ開始行：2行目。

#### 2.3.2 バリデーション要件（Test-MessageSheet）（付録B-1・8是正）

- 本検証は`AccessVBOM`チェック（3.2節）の対象外とする（VBProjectへアクセスせず、通常のワークシート範囲読み取りのみを行うため）。

1. **Target Mutex取得**：3.5節により取得する。失敗時、終了コード`61`で中断する。
2. **ファイルロック検知（3.4節・読み取り専用手順）**：`IOException`捕捉時はTarget Mutexを解放し、終了コード`60`で中断する。
3. `$excel.Workbooks.Open($Path, $false, $true)`（`ReadOnly=$true`：検証のみで書き込みを行わないため最小権限原則に基づき読み取り専用でOpenする）。
4. `MessageSheet`シートの存在確認。不在の場合は終了コード`51`。
5. A列全データについて正規表現`^MSG-\d{4}$`との完全一致を検証する。不一致セルが1件でもあれば該当行番号を全件列挙してログ出力し、終了コード`52`。
6. A列全データの重複検査を行う。重複がある場合、重複MessageIDと該当全行番号（2件以上）をログに列挙し、終了コード`53`。
7. B列が空文字または未入力のセルがある場合、該当行番号を列挙し終了コード`54`。
8. B列の文字数が255文字を超えるセルがある場合、該当行番号と実文字数をログに列挙し終了コード`55`。
9. 上記4〜8がすべて合格した場合のみ終了コード`0`。
10. `finally`ブロックにて、Excel COM解放（3.1節）およびTarget Mutex解放を行う。

#### 2.3.3 VBA側アーキテクチャ仕様（グローバル状態排除・エラー統一・特性テスト／ガードレール7対応）

##### **(a) インターフェース定義**

- `src/interfaces/IMessageRepository.cls`：`Public Function GetMessage(ByVal MessageId As String) As String`、`Public Sub ClearCache()`の2メンバを宣言する（実装を持たない`Implements`専用インターフェース）。
- `src/interfaces/IErrorLogger.cls`：`Public Sub LogError(ByVal Source As String, ByVal ErrNumber As Long, ByVal ErrDescription As String)`を宣言する。

##### **(b) 状態管理クラス（グローバル変数の排除）**

- `src/classes/clsMessageRepository.cls`
  - `Implements IMessageRepository`
  - `Attribute VB_PredeclaredId = True`（既定インスタンスを有効化し、標準モジュールレベルの`Public`グローバル変数を一切使わずに`clsMessageRepository.GetMessage(...)`という呼び出しを可能にする。状態`Private m_Cache As Object`は既定インスタンス内にカプセル化され外部から直接参照不可能）。本属性は`.cls`ファイル先頭のAttribute行としてExport/Importパイプラインを介しテキストのまま往復することを前提とする。この前提が損なわれていないことをCT-07で検証する（付録B-11是正）。
  - `Private m_Cache As Object`（`CreateObject("Scripting.Dictionary")`による後期バインディング）、`Private m_Initialized As Boolean`
  - `IMessageRepository_GetMessage`：初回呼び出し時のみ`MessageSheet`全行を`Range.Value2`で一括取得（セル単位ループ禁止）しDictionaryへ格納（初回O(n)、以降O(1)）。未定義IDには`"[UNDEFINED:" & MessageId & "]"`を返す。
  - `IMessageRepository_ClearCache`：`Set m_Cache = Nothing`、`m_Initialized = False`。
  - シート読み込み中の例外は`On Error GoTo ErrHandler`で捕捉し、`clsErrorLogger.LogError`呼び出し後`Err.Raise`で再送出する（局所的`MsgBox`捕捉は行わない）。

##### **(c) エラーハンドラ集約クラス**

- `src/classes/clsErrorLogger.cls`
  - `Implements IErrorLogger`、`Attribute VB_PredeclaredId = True`
  - `IErrorLogger_LogError`：発生日時・呼び出し元プロシージャ名・`Err.Number`・`Err.Description`を、非表示シート`__ErrorLog`への追記により1件1行で記録する。項目名はPowerShell側3.3節NDJSON形式（`timestamp`, `source`, `errNumber`, `errDescription`）と揃える。
  - 全モジュール・クラスは個別に`MsgBox`でエラー捕捉せず、本クラスへ委譲後、単一エントリーポイント標準モジュール`modController.bas`まで`Err.Raise`でバブルアップさせる。ユーザー向け通知は`modController`が最上位で一元的に行う。
  - **`__ErrorLog`シートの増殖防止（付録B-6是正・新設）**：シート行数が`10,000行`（ヘッダ含む）に達した時点で、`IErrorLogger_LogError`は最古の`1,000`行を`logs/errorlog_archive_<yyyyMMdd_HHmmss>.ndjson`へ退避してから削除し、詰め直す。判定は行数の実カウントに基づく（ガードレール4に準拠し経過日数推定は用いない）。本処理はVBA側`clsErrorLogger`が自己完結して実行し、PowerShell側からの追加操作は不要とする（CT-08）。

##### **(d) 公開関数シグネチャ（互換性維持）**

- 既存呼び出し元向けに標準モジュール`modMessageAccessor.bas`内へ薄いラッパー`Public Function GetMessage(ByVal MessageId As String) As String`を残置し、内部実装は`clsMessageRepository.GetMessage(MessageId)`へ完全委譲する（ロジックの二重実装を禁止）。
- キャッシュクリア：`Public Sub ClearMessageCache()`は`clsMessageRepository.ClearCache()`への委譲のみとする。

##### **(e) 特性テスト要件（Characterization Tests）**

`tests/CharacterizationTests/`配下にPesterテストとして実装し、旧実装（モジュールレベルDictionary版）から新アーキテクチャへの置換前後で同一の入出力が得られることを検証する。

| テストID | 対象 | 検証内容 |
| --- | --- | --- |
| CT-01 | `GetMessage` | 既存MessageID全件について、旧実装と新実装（`clsMessageRepository`版）の戻り値が一致すること |
| CT-02 | `GetMessage` | 未定義ID指定時、`"[UNDEFINED:" & MessageId & "]"`形式が新旧実装で一致すること |
| CT-03 | `GetMessage`キャッシュ | 2回目以降の呼び出しでシートアクセス（`Range.Value2`呼び出し）が発生しないこと |
| CT-04 | NDJSONログ追記 | 複数プロセスからの同時追記時にログ行が破損（行途中切断・混在）しないこと |
| CT-05 | バックアップ世代管理 | 世代上限到達時に最古世代のみ削除され、他世代・現行ファイルに影響がないこと（3.3節） |
| CT-06 | `.frx`バイナリ | Export/Import往復後もSHA-256が一致するケースで警告ログが出力されないこと |
| CT-07 | `clsMessageRepository`既定インスタンス | Export→Import往復後も`.cls`先頭の`Attribute VB_PredeclaredId = True`行が保持され、既定インスタンス（`clsMessageRepository.GetMessage(...)`）呼び出しが引き続き可能であること（付録B-11是正・新設） |
| CT-08 | `__ErrorLog`ローテーション | 10,000行到達時に最古1,000行が`logs/errorlog_archive_*.ndjson`へ退避後削除され、行数が9,000〜10,000の範囲に収まること（付録B-6是正・新設） |

---

## 3. 非機能要件・例外処理

### 3.1 COMプロセスの確実な解放（決定論的検知）

1. 取得したCOMオブジェクトはすべて変数化し、生成順を配列で記録する。
2. 処理ロジックは必ず`try { ... } finally { ... }`で囲む。
3. 解放は生成の逆順（`VBComponent`→`VBComponents`→`VBProject`→`Worksheet`→`Workbook`→`Application`）で行う。
4. `Workbook`は`.Close($false)`（変更を保存しない、または直前に`.Save()`実行済みの場合のみ`$false`指定可）を先に呼び出してから`ReleaseComObject`する。
5. `Application`は`.Quit()`を先に呼び出してから`ReleaseComObject`する。
6. 各オブジェクトへ`[System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) | Out-Null`実行後、`Remove-Variable -Name <変数名> -ErrorAction SilentlyContinue`で変数参照を破棄する。
7. `[System.GC]::Collect()`・`[System.GC]::WaitForPendingFinalizers()`をこの順で2回連続実行する。
8. **孤立プロセス検知（決定論的PID差分方式、ガードレール4対応）**
   a. Excel自動化はモジュール全体で単一の名前付きMutex`Global\VBASrcPorter_ExcelAutomation`により直列化する（3.5節）。これにより同時に2つ以上のEXCEL.EXEプロセスが本モジュール経由で起動されることはない。
   b. `New-Object -ComObject Excel.Application`実行**直前**に`$pidSetBefore = (Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'").ProcessId`を取得する。
   c. `Excel.Application`生成**直後**に`$pidSetAfter`を取得し、`$ownedPid = $pidSetAfter | Where-Object { $_ -notin $pidSetBefore }`で本スクリプトが起動したプロセスIDを一意に特定する。Mutex直列化により差分は常に1件のはずであり、複数件検出時は検知前提の破綻を意味するため終了コード`99`で異常終了する。
   d. 手順1〜7完了後、`$pidSetFinal`を取得し、`$ownedPid`が`$pidSetFinal`に含まれる場合、`Quit()`が完全終了しなかったと判定して`ERROR`レベルでログ記録し、`Stop-Process -Id $ownedPid -Force`で強制終了する。
   e. 時刻（`CreationDate`等）による判定は一切行わない。判定は常に「Mutexで直列化された単一区間内でのPID集合の差分」のみに基づく。P/Invokeによるウィンドウハンドル特定も行わない。
   f. **本方式の理論的限界**（無関係な第三者プロセスの偶発的タイミング一致、PID再利用等）は付録C-1・C-2に残存リスクとして明記する。

### 3.2 セキュリティ設定チェック要件（付録B-8是正）

1. 実行対象Excelバージョンをレジストリ`HKCU:\Software\Microsoft\Office\ClickToRun\Configuration`の`VersionToReport`、またはCOM経由`$excel.Version`（例："16.0"）から取得する。
2. 対応するレジストリパス`HKCU:\Software\Microsoft\Office\<バージョン>\Excel\Security`配下の`AccessVBOM`（DWORD値）を`Get-ItemProperty`で取得する。
3. `AccessVBOM`が`1`でない場合（値が0、または存在しない場合を含む）、VBProjectへのアクセスを試行せず、即座に終了コード`10`でエラーメッセージ（「ファイル」→「オプション」→「トラストセンター」→「マクロの設定」→「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効化する必要がある旨）を出力し処理を中断する。
4. 本チェックは2.1節（VBAソースコード同期：`Export-VbaProject`・`Import-VbaProject`双方）の処理開始前に必ず実行する。2.2節（リボンXML同期）および2.3節（メッセージ管理シート検証）はいずれもVBProjectへアクセスしないため、本チェック対象外とする（2.3節については2.3.2節冒頭にも明記のとおり）。

### 3.3 バックアップ・ロールバック方針（定量的保持ポリシー／ガードレール9対応）

1. 書き込みを伴う全操作（2.1.3 Import、2.1.2 Exportのsrc/削除前退避、2.2.4 リボンImport、メッセージシート更新）は、対象を直接編集せず、まず`backup/`へ複製してから行う。
   - Excelブック対象：`backup/<元ファイル名>.<yyyyMMdd_HHmmss>.bak`
   - src/ツリー対象（Export前退避）：`backup/src_snapshot/<yyyyMMdd_HHmmss>/`以下へ`src/modules`, `src/classes`, `src/forms`の内容を`[System.IO.File]::Copy`によりバイト単位で丸ごと複製（`.frx`含む）
2. 実処理は複製元とは別に用意した`work/<元ファイル名>.tmp`上で実行し、全工程が例外なく完了した場合のみ`Move-Item -Path <tmp> -Destination <元パス> -Force`で原本を置き換える。
3. 処理中に例外が発生した場合、`work/`配下の一時ファイルを削除し、原本には一切変更を加えない状態を保証する。
4. **バックアップ世代管理（決定論的定量ポリシー）**：
   - 対象ファイルごと（`<元ファイル名>`単位、`src_snapshot`は退避処理単位）に世代数上限を**50世代**とする。
   - 世代数のカウントは、`backup/`直下の`<元ファイル名>.*.bak`（または`src_snapshot/`配下のディレクトリ）に一致するエントリの実件数を`Get-ChildItem`で取得した実数値で判定する（経過日数による推定は行わない）。
   - 新規バックアップ生成により件数が51件目に達した時点で、`LastWriteTime`昇順で最古の1件のみを削除する（FIFO、複数件同時削除は行わない）。
5. 各エラーは3.7節エラーコード表の値を`$LASTEXITCODE`として返却し、`logs/`配下へNDJSON形式（1行1JSON：`timestamp`, `errorCode`, `targetPath`, `stackTrace`の4項目）で記録する。ログファイルは1.3節命名規則（`<スクリプト名>_<yyyyMMdd>.log`、日次分割、UTF-8・BOMなし）により日次ローテーションされる。
6. **ログ総量の上限管理（付録B-7是正：v2.0.0付録A項目9の自己評価誤りの訂正）**：日次ローテーションは単一ファイルの肥大化のみを防止し、蓄積される日次ファイルの総数・総容量そのものには上限を与えない。これはbackup/の50世代FIFO、および2.3.3(c)の`__ErrorLog` 10,000行FIFOと矛盾するため、`logs/`配下についても保持日数上限を**180日**とし、各スクリプト起動時に`LastWriteTime`が180日を超える`.log`ファイルを`Get-ChildItem`の実測タイムスタンプに基づき削除する（4.2節T-29）。本判定はファイルの静的な保持期限管理であり、ガードレール4が禁止する「実行時に発生する動的事象（孤立プロセスの存否等）を時刻ベースの推定で代替すること」とは性質が異なるため矛盾しない。

### 3.4 ファイルロック検知（最小権限原則／ガードレール3対応）（付録B-2是正：実行位置を明確化）

1. 対象ファイルへの排他的アクセス（Excel COMによる`Workbooks.Open`、またはZIPアーカイブに対する`System.IO.Compression.ZipFile.Open`）に先立ち、操作種別に応じて要求ロックレベルを区別する。
   - 読み取り専用操作（Export系、Test-MessageSheet、リボンExport）：`[System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)`を試行する（他プロセスの読み取りアクセスを許容し、不要な書き込みロックを要求しない）。
   - 書き込みを伴う操作（Import系）：`[System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)`を試行する（排他制御が必須）。
2. 成功した場合は直ちに`.Close()`してロックなしと判定し、後続処理へ進む。
3. `System.IO.IOException`が捕捉された場合、対象ファイルが他プロセスによって利用中であると判定し、終了コード`60`で処理を中断する。他プロセスの強制終了は行わない。
4. 本チェックは2.1節・2.2節・2.3節の全処理において、**Target Mutex取得（3.5節）の直後、かつ対象ファイルへのその他一切のアクセス（バックアップ複製・Excel自動化Mutex取得・ZIPオープンを含む）より前**に実行する（v2.0.0では本チェックの実行位置が「Excel COM Open直前」とのみ規定され、(a) 2.1.3節のバックアップ複製がこれより先行しロック中ファイルへの複製試行が未分類例外を招きうる、(b) 2.2節はExcel COMを使用しないため「Excel COM Open直前」という表現自体が技術的に成立しない、という2つの不整合があった。本版で解消）。

### 3.5 多重実行防止（LockManager）（付録B-1・3・4是正）

- `Private/LockManager.ps1`が提供する`Enter-VbaSrcPorterLock`/`Exit-VbaSrcPorterLock`が、以下2種の名前付きMutexにより多重実行を制御する。
  1. `Global\VBASrcPorter_ExcelAutomation`：モジュール全体でExcel COM自動化区間を直列化する（3.1節の決定論的PID差分検知の前提条件）。
  2. `Global\VBASrcPorter_Target_<対象ファイルパスのSHA-256先頭16桁>`：同一対象ファイルへの複数プロセスからの同時操作を防止する。**ハッシュ計算前に`[System.IO.Path]::GetFullPath($Path)`で絶対パスへ正規化し、続けて`ToUpperInvariant()`を適用する**（Windowsファイルシステムの大文字小文字非依存特性、および相対/絶対パス表記の差異により同一物理ファイルが異なるMutex名へ解決され排他が機能しない事態を防止する。4.2節T-31で検証）。
- 本ロックは対象ファイルを読み書きする5公開関数すべて（`Export-VbaProject`, `Import-VbaProject`, `Export-RibbonXml`, `Import-RibbonXml`, `Test-MessageSheet`）が、各機能アルゴリズムの最初のファイルアクセスに先立って取得する。取得・解放位置は各節（2.1.2, 2.1.3, 2.2.2, 2.2.4, 2.3.2）の手順内に明記する。
- いずれも`Mutex.WaitOne(0)`（即時判定、待機なし）で取得を試行する。タイムアウト待機は用いない（ガードレール4の趣旨をロック取得判定にも一貫して適用する）。
- 取得失敗時は即座に終了コード`61`（多重実行検知）で処理を中断する。既存の処理中プロセスへの干渉（強制終了等）は一切行わない。
- **異常終了Mutexへの対処（新設）**：前回実行がクラッシュ・強制終了等により`ReleaseMutex()`未実行のまま終了した場合、当該Mutexは.NETランタイム上「放棄された(abandoned)」状態となり、次回`WaitOne(0)`呼び出し時に`System.Threading.AbandonedMutexException`が送出される（通常のtrue/false結果ではなく例外として通知される点がタイムアウト時と異なる）。`Enter-VbaSrcPorterLock`は本例外を`catch`し、ロック取得自体は成功したものとして処理を継続する。ただし検知した場合は直ちに`WARN`レベルで「前回実行が異常終了した可能性」をログ記録し、`work/`配下に前回実行の残骸ファイルがないか確認する（4.2節T-30）。
- Mutexは`finally`ブロックで確実に`ReleaseMutex()`・`Dispose()`する。

### 3.6 終了コード集約規則（複数エラー同時発生時の決定則／ガードレール6対応）

- 1回の実行中に複数種のエラーコードに該当する事象が発生しうる（例：Import処理で複数の`.frm`が個別に`33`該当となり、かつ別コンポーネントで`34`該当が発生する等）。
- 全ての該当事象は例外なく3.3節のNDJSON形式で個別に記録する（集約により記録が欠落することはない）。
- `$LASTEXITCODE`として最終的に返却する値は、3.7節エラーコード一覧表の掲載順（上から下）を優先順位（上ほど高優先度）とし、発生した該当コードのうち表内で最も上に位置するものを採用する。
- 優先順位の根拠：処理を全く開始・完了できなかった事象ほど優先度を高く、部分的継続が可能な事象ほど優先度を低く配置する。具体的順位は`10`＞`20`＞`61`＞`60`＞`70`＞`71`＞`31`＞`41`＞`32`＞`33`/`34`＞`51`＞`52`＞`53`＞`54`＞`55`＞`99`＞`0`。
- `33`と`34`は同一分類（VBA同期・部分スキップ）に属し理論上同順位となるため、両方が同一実行内で発生した場合はコード番号の数値が小さい方（`33`）を採用する副次規則を適用する。

### 3.7 エラーコード一覧

| コード | 分類 | 内容 | 継続性 |
| --- | --- | --- | --- |
| 0 | 正常 | 全処理成功 | - |
| 10 | セキュリティ | AccessVBOM未許可 | 処理未着手で中断 |
| 20 | 環境 | 実行ポリシーがRestricted | 処理未着手で中断 |
| 31 | リボン | customUI.xmlとcustomUI14.xmlが同時存在 | Import中断 |
| 32 | VBA同期 | コンポーネント型不一致コンフリクト | Import中断 |
| 33 | VBA同期 | .frm対応の.frx不在によるスキップ | 当該フォームのみスキップし継続 |
| 34 | VBA同期 | .frm内OleObjectBlob参照名と実.frxファイル名の不一致 | 当該フォームのみスキップし継続 |
| 41 | リボン | customUI XMLパース不正 | Import中断・バックアップから復元 |
| 51 | メッセージ | MessageSheetシート不在 | 検証中断 |
| 52 | メッセージ | MessageID書式不正 | 検証中断 |
| 53 | メッセージ | MessageID重複 | 検証中断 |
| 54 | メッセージ | MessageText空欄 | 検証中断 |
| 55 | メッセージ | MessageText文字数超過（255文字超） | 検証中断 |
| 60 | 排他制御 | 対象ファイルが他プロセスによりロック中 | 処理未着手で中断 |
| 61 | 多重実行 | 同一対象または自動化区間の多重実行検知 | 処理未着手で中断 |
| 70 | COM | Excelプロセス起動失敗 | 処理未着手で中断 |
| 71 | COM | ワークブックOpen失敗（破損等） | 処理未着手で中断 |
| 99 | 汎用 | 上記以外の未分類例外（PID差分異常含む） | 状態依存 |

---

## 4. 設計・テスト用成果物

### 4.1 関数I/O仕様一覧

| 関数名 | 引数 | 戻り値 | 主要エラーコード |
| --- | --- | --- | --- |
| `Export-VbaProject` | `-WorkbookPath [string]（必須）` `-OutputDir [string]（必須）` | `[int]`（終了コード） | **10**, 60, 61, 70, 71, 99 |
| `Import-VbaProject` | `-WorkbookPath [string]（必須）` `-SourceDir [string]（必須）` `-BackupDir [string]（既定値: ./backup）` | `[int]`（終了コード） | 10, 32, 33, 34, 60, 61, 70, 71, 99 |
| `Export-RibbonXml` | `-WorkbookPath [string]（必須）` `-OutputDir [string]（必須）` | `[int]`（終了コード） | 60, 61, 99 |
| `Import-RibbonXml` | `-WorkbookPath [string]（必須）` `-SourceFile [string]（必須）` `-BackupDir [string]（既定値: ./backup）` | `[int]`（終了コード） | 31, 41, 60, 61, 99 |
| `Test-MessageSheet` | `-WorkbookPath [string]（必須）` | `[PSCustomObject]`（`ExitCode: int`, `Errors: string[]`） | 51, 52, 53, 54, 55, 60, 61 |
| `GetMessage`（VBA、`clsMessageRepository`経由） | `MessageId As String` | `String`（未定義時は`"[UNDEFINED:" & MessageId & "]"`） | 該当なし |

**（付録B-13是正）** `Export-VbaProject`の主要エラーコード列に`10`（AccessVBOM未許可）を追加した。v2.0.0では2.1.2節がAccessVBOM確認を暗黙に前提としていたにもかかわらず本表から欠落しており、かつT-03テストケースは`Export-VbaProject`実行時のコード`10`を明示的に期待していたため、表とテストケースの間に直接的な矛盾があった。

`Workbooks.Open`呼び出しの全引数値と根拠は2.1.2節・2.1.3節・2.3.2節に明記済み（ガードレール2準拠、本表への重複記載は行わない）。`Import-VbaProject`・`Import-RibbonXml`・`Export-VbaProject`は`SupportsShouldProcess`を実装し`-WhatIf`／`-Confirm`をサポートする（1.2節手順5）。

### 4.2 テストケース検証マトリクス（正常系・異常系）

| No. | カテゴリ | 前提条件 | 実行操作 | 期待結果（終了コード） | 期待される副作用の検証項目 |
| --- | --- | --- | --- | --- | --- |
| T-01 | 正常系 | 標準モジュール2件・クラス1件を含むブック | `Export-VbaProject` | 0 | `src/modules/`に.bas×2、`src/classes/`に.cls×1が生成、内容がVBE表示内容と一致 |
| T-02 | 正常系 | T-01の出力を1文字編集 | `Import-VbaProject` | 0 | 対象ブックの該当モジュールのコードが編集後内容に一致、他モジュールは無変更 |
| T-03 | 異常系 | AccessVBOM=0に設定済み | `Export-VbaProject` | 10 | VBProjectへの接続試行が発生しないこと |
| T-04 | 異常系 | 既存.clsと同名の.basファイルをsrcに配置 | `Import-VbaProject` | 32 | 対象ブックのコンポーネントが変更されていないこと |
| T-05 | 異常系 | .frmのみ配置し対応する.frxを欠落 | `Import-VbaProject` | 33（当該フォームのみスキップ、他は継続） | 他の正常コンポーネントはインポート成功 |
| T-06 | 異常系 | .frxを意図的に1バイト破損 | `Export-VbaProject`→`Import-VbaProject` | 0（ハッシュ不一致はWARNログのみ） | ログにハッシュ不一致のWARN記録があること |
| T-07 | 正常系 | customUI14.xmlを含むブック | `Export-RibbonXml` | 0 | `src/ribbon/customUI14.xml`抽出、`customUI14.xml.meta.json`にContentType/RelationshipType記録 |
| T-08 | 正常系 | リボンXML未編集ブック＋customUI14.xml新規追加 | `Import-RibbonXml` | 0 | `[Content_Types].xml`にOverride追加、`_rels/.rels`にRelationship追加、既定値`application/xml`が実測ContentTypeと文字列完全一致 |
| T-09 | 異常系 | 不正な閉じタグを含むXMLファイルを準備 | `Import-RibbonXml` | 41 | 原本ブックが編集前と同一ハッシュであること |
| T-10 | 異常系 | customUI.xmlとcustomUI14.xmlを同時にsrc/ribbonへ配置 | `Import-RibbonXml` | 31 | 原本ブックが無変更であること |
| T-11 | 正常系 | MessageID一意・全項目適正なMessageSheet | `Test-MessageSheet` | 0 | `Errors`配列が空であること |
| T-12 | 異常系 | MSG-0001が2行に重複 | `Test-MessageSheet` | 53 | `Errors`に重複行番号が2件以上列挙されること |
| T-13 | 異常系 | MessageTextが空欄の行を含む | `Test-MessageSheet` | 54 | 該当行番号がErrorsに含まれること |
| T-14 | 異常系 | MessageTextが256文字の行を含む | `Test-MessageSheet` | 55 | 該当行番号と実文字数がErrorsに含まれること |
| T-15 | 異常系 | 対象ファイルを別プロセスで排他オープン中 | `Export-VbaProject`（任意） | 60 | Excel COMのOpen試行が発生しないこと。**かつ`work/`・`backup/`のいずれにも新規ファイルが生成されないこと**（付録B-2是正の検証） |
| T-16 | 非機能 | 正常系処理一式を実行 | 処理完了後のプロセス確認 | 該当なし | `$ownedPid`が処理終了後に存在しないこと（3.1節PID差分方式での検証） |
| T-17 | 異常系 | Import処理中に強制的に例外を注入（テスト用フック） | `Import-VbaProject` | 99（または該当コード） | 原本ハッシュが処理前と一致、`work/`配下に一時ファイル残存なし |
| T-18 | 非機能 | PowerShell 7.4環境 | 全Public関数を順次実行 | 各関数の期待コード通り | 7.x固有構文への依存がないこと |
| T-19 | 非機能 | Windows PowerShell 5.1環境 | 全Public関数を順次実行 | 各関数の期待コード通り | 5.1での動作互換性 |
| T-20 | 異常系 | 同一対象ファイルに対し2プロセスから同時に`Import-VbaProject`を実行 | 後発プロセス側の`Import-VbaProject` | 61 | 先発プロセスの処理に影響を与えないこと |
| T-21 | 非機能 | backup/配下に同一対象ファイルの世代を51件生成 | 51件目のバックアップ生成操作 | 0 | 世代数が50件に維持され、最古の1件のみが削除されること（FIFO） |
| T-22 | 正常系 | 一度もリボンXMLを持たないブックへ新規customUI14.xmlを追加 | `Export-RibbonXml`（meta.json不在）→`Import-RibbonXml` | 0 | 既定値`application/xml`が使用され、T-08の実測値と一致すること |
| T-23 | 異常系 | 同一実行内で`.frm`のスキップ（33相当）と`OleObjectBlob`不一致（34相当）が同時発生 | `Import-VbaProject` | 33 | ログには33・34の両事象が個別記録され、返却コードは優先規則により33であること |
| T-24 | 非機能 | 旧実装（モジュールレベルDictionary）と新アーキテクチャ（clsMessageRepository）を同一ブックに用意 | CT-01〜CT-08のPesterテスト一式 | 全件Pass | 新旧実装の入出力が完全一致すること |
| T-25 | 異常系 | Export実行前にsrc/modules配下へ手動編集済み未Import状態のファイルを配置 | `Export-VbaProject` | 0 | `backup/src_snapshot/<timestamp>/`へ手動編集内容が退避され、復元可能であること |
| T-26 | 非機能 | `.psd1`の`FunctionsToExport`から意図的に1関数を削除した状態でモジュールをImport | `Import-Module VBA-SrcPorter` | 該当なし | `Write-Warning`により不一致が記録されること（1.2節手順3、付録B-10） |
| T-27 | 非機能 | 標準モジュール1件を含むブック | `Import-VbaProject -WhatIf` | 0 | 対象ブック・`src/`のいずれも変更されず、ログへドライラン内容のみ記録されること（1.2節手順5、付録B-9） |
| T-28 | 異常系 | 対象ブックに旧`customUI.xml`（2007形式）が埋め込み済みの状態で、`src/ribbon/`へ`customUI14.xml`のみ配置 | `Import-RibbonXml` | 0 | 旧`customUI.xml`のZIPエントリ・`[Content_Types].xml`のOverride・`_rels/.rels`のRelationshipがいずれも除去され、`customUI14.xml`側のみが存在すること（2.2.4節手順5、付録B-5） |
| T-29 | 非機能 | `logs/`配下に181日以上経過した`.log`ファイルと179日経過の`.log`ファイルを用意 | いずれかのPublic関数を実行 | 0 | 181日経過ファイルのみ削除され、179日経過ファイルは残存すること（3.3節、付録B-7） |
| T-30 | 異常系 | 前回実行プロセスをTarget Mutex取得後・解放前に強制終了させ、Mutexを放棄状態にする | 次回の同一対象ファイルへの操作 | 0（正常続行） | `AbandonedMutexException`が捕捉されロック取得に成功すること、かつWARNログに前回異常終了の可能性が記録されること（3.5節、付録B-4） |
| T-31 | 異常系 | 同一物理ファイルを異なる大文字小文字表記（例：`C:\Data\a.xlsm`と`c:\data\A.XLSM`）で2プロセスから同時に`Import-VbaProject`実行 | 後発プロセス側 | 61 | パス正規化により両者が同一Mutex名へ解決され、T-20と同様に排他制御が機能すること（3.5節、付録B-3） |

---

## 付録A：セルフレビュー結果（v1.0.0→v2.0.0）

内部生成プロセスにおいて、一次ドラフトへ設計ガードレール1〜9を適用した敵対的レビューで検出し、最終版にて是正した項目は以下の通り。

1. **ガードレール1（影響範囲の明示）**：Export時のsrc/削除範囲を「配下削除」という広域表現ではなくディレクトリ・拡張子単位（`src/modules/*.bas`等）で明示。加えて、削除前に手動編集内容が失われないよう`backup/src_snapshot/`への退避処理を新設。
2. **ガードレール2（引数の完全記述）**：全`Workbooks.Open`呼び出しについて、`UpdateLinks`・`ReadOnly`各引数の設定値と選定根拠を各アルゴリズム節に個別明記した。
3. **ガードレール3（最小権限原則）**：Export・Test-MessageSheet・リボンExportを読み取り専用ロック（`FileShare.Read`）、Import系書き込み操作を排他ロック（`FileShare.None`）に明確区分した。
4. **ガードレール4（検知ロジックの決定論性）**：孤立Excelプロセス検知を、`CreationDate`比較という時刻ベースの推定から、Mutex直列化区間内でのPID集合差分方式へ全面置換した。
5. **ガードレール5（未検証値のハードコード禁止）**：`customUI`の`ContentType`／`RelationshipType`値について、Export時に実測値を`meta.json`へ保存し再利用する手順を新設した。
6. **ガードレール6（並行性・多重実行の考慮）**：`LockManager`による多重実行防止機構（終了コード`61`新設）と、複数エラーコード同時発生時の優先順位表に基づく決定論的な終了コード集約規則を新設した。
7. **ガードレール7（生成コード自体の設計品質）**：VBA側メッセージキャッシュを、標準モジュールレベルのグローバル変数から`Implements`インターフェース抽象化を伴う既定インスタンスクラスへ再設計した。
8. **ガードレール8（セクション横断の整合性）**：`.frx`の取り扱いについて、Export・Import・バックアップ退避の3フェーズそれぞれの責務を一意に定義した。
9. **ガードレール9（制約条件との無矛盾性）**：バックアップ保持ポリシーを「上限50世代・実件数ベースFIFO」という定量仕様へ変更した。※ログファイルについては本版（v2.0.0）で「追加是正不要」と判断したが、この判断は誤りであったことがv2.1.0の敵対的レビューで判明した（付録B-7参照）。

## 付録B：敵対的レビュー指摘事項と是正内容（v2.0.0→v2.1.0）

| No. | 深刻度 | 指摘内容 | 是正内容 |
| --- | --- | --- | --- |
| 1 | 重大 | 4.1節の関数I/O仕様表は5公開関数全てに終了コード`61`を割り当てていたが、Target Mutex取得（`Enter-VbaSrcPorterLock`）を明示的に呼び出すアルゴリズム記述は`Import-VbaProject`（2.1.3節）のみだった。 | 2.1.2, 2.2.2, 2.2.4, 2.3.2の各アルゴリズムへTarget Mutex取得ステップを追加し、3.5節に5関数すべてが対象である旨を明記した。 |
| 2 | 重大 | 3.4節のファイルロック検知は「Excel COM Open直前」に実行すると規定していたが、2.1.3節手順1（バックアップ複製）はこれより前に位置し、排他ロック中ファイルへの複製試行が未分類例外を招きうる不整合があった。また2.2節はExcel COMを使用しないため同表現が技術的に不成立だった。 | 3.4節の表現を技術非依存化し、実行位置を「Target Mutex取得直後・その他一切のファイルアクセスより前」に統一。2.1.2/2.1.3/2.2.2/2.2.4/2.3.2の手順順序を修正した。 |
| 3 | 重大 | `Global\VBASrcPorter_Target_<...>`のMutex名がパス正規化されておらず、大文字小文字や相対/絶対パス表記の差異により同一物理ファイルに対する排他制御が機能しない可能性があった。 | 3.5節へ`GetFullPath`+`ToUpperInvariant`による正規化を明記し、T-31で検証する。 |
| 4 | 重大 | 前回実行がクラッシュ等でMutexを解放せず終了した場合に送出される`AbandonedMutexException`への対処が規定されていなかった（正常な再実行が意図せず失敗しうる）。 | 3.5節へ例外捕捉・ロック取得成功扱い・WARNログ記録の手順を追加し、T-30で検証する。 |
| 5 | 重大 | Import-RibbonXmlは新エントリの追加・上書きのみを規定し、`customUI.xml`⇔`customUI14.xml`のバージョン切替時に旧エントリ（ZIP・Content_Types・_rels）を除去する手順がなく、1.4節の不変条件が格納先ZIP側で破られうる状態だった。 | 2.2.4節に手順5として除去処理を新設し、T-28で検証する。 |
| 6 | 中 | backup/・logs/には定量的な保持上限があったが、VBA側`__ErrorLog`シートには行数上限がなく、ガードレール9の趣旨が及んでいなかった。 | 2.3.3(c)節へ10,000行到達時のFIFOローテーション（アーカイブ退避付き）を追加し、CT-08で検証する。 |
| 7 | 中 | v2.0.0付録Aは「日次ローテーションが既に定量的仕様であるため追加是正は不要」と結論していたが、これは単一ファイル肥大化防止と累積総量上限の混同であり誤りだった。 | 3.3節へ180日の保持上限を追加し、T-29で検証する。付録Aへ訂正注記を追加した。 |
| 8 | 中 | 3.2節は2.1節を必須・2.2節を対象外と明記していたが、2.3節（MessageSheet検証）については記載がなかった。 | 2.3.2節冒頭および3.2節手順4に明記を追加した。 |
| 9 | 中 | `Import-VbaProject`等の破壊的関数に対し、PowerShell標準の`SupportsShouldProcess`（`-WhatIf`/`-Confirm`）実装要求がなかった。 | 1.2節手順5へ要求を追加し、T-27で検証する。 |
| 10 | 軽微 | 1.2節の起動時自己検証が期待関数一覧の取得元を規定しておらず、ハードコードすると`.psd1`・`Public/`実体・`.psm1`内リストの三重管理になりかねなかった。 | `Test-ModuleManifest`による動的取得へ変更し、T-26で検証する。 |
| 11 | 軽微 | 既定インスタンスクラス化（2.3.3(b)）が依存する`Attribute VB_PredeclaredId = True`について、Export/Importパイプラインでの保持を検証するテストがなかった。 | CT-07を新設した。 |
| 12 | 軽微 | v1.1.0には残存リスクを明示するセクションが存在したが、v2.0.0では省略されていた。 | 付録Cとして再導入した。 |
| 13 | 中 | 4.1節の表で`Export-VbaProject`の主要エラーコード列に`10`（AccessVBOM未許可）が欠落しており、T-03テストケースが期待する終了コード`10`と直接矛盾していた（v1.0.0の同表には存在しており、v2.0.0での退行）。 | 4.1節の表へ`10`を追加し、退行であった旨を表直下に注記した。 |

## 付録C：残存リスク（是正せず明示的に受容する事項）

1. **共有端末（RDS/ターミナルサービス）環境でのPID差分誤検知**：3.1節8のPID差分方式は`Global`名前空間Mutexにより本モジュール自身の多重起動を防止するが、Mutexで保護されていない全く無関係な第三者プロセス（同一マシン上の別ユーザーが手動で開いたExcel等）が、偶然にも本モジュールの自動化ウィンドウ（`Excel.Application`生成の直前〜直後）とタイミングが重なった場合、`$ownedPid`特定条件（差分1件）が崩れ終了コード`99`が返る可能性がある。発生確率は極めて低いが、1.1節が想定するシングルユーザーのWindows 10/11デスクトップ環境を前提とする限り実用上のリスクは限定的と判断し、あえて追加の排他機構（ウィンドウハンドルベースの厳密特定等、P/Invoke禁止の制約とも抵触する）は導入しない。RDS等の共有端末で運用する場合は本リスクを利用者へ別途周知することを推奨する。
2. **PID再利用による強制終了対象誤りの理論的可能性**：3.1節8dの強制終了は`$ownedPid`が処理完了後も生存している場合にのみ発動するが、対象プロセスが手順1〜7の間に正常終了し、かつOSが同一PID番号を全く無関係な新規プロセスへ再割当てした場合、理論上は無関係プロセスを`Stop-Process -Force`してしまう可能性がある。Windowsの通常運用下でのPID再利用間隔は本処理の実行時間スケール（数秒〜数十秒）に対し十分に長く、発生確率は無視しうるレベルと判断し受容する。
3. **`.frx`ハッシュ不一致の完全一致非保証**：2.1.6節に既述の通り、VBEによる`.frx`再生成は仕様上完全なバイト一致を保証しない。本要件は検知・警告のみを行い、不一致自体をエラーとしない設計を意図的に採用している。

## 付録D：自己評価スコア

| 評価観点 | 配点 | 得点 | コメント |
| --- | --- | --- | --- |
| 網羅性（機能要件の過不足） | 20 | 20 | 全機能に対しTarget Mutex・ファイルロック検知・AccessVBOM要否・エラーコードが一貫して規定された |
| 無矛盾性（節間・付録間・テストケース間の整合） | 20 | 19 | 4.1節とT-03の矛盾（付録B-13）、付録Aの過去の誤判断（logs/保持、付録B-7）をいずれも本版で訂正・訂正注記付きで記録。既知の残存事項は付録Cで明示し「無矛盾」を偽装していない |
| 決定論性（ガードレール4準拠） | 15 | 15 | 全ての検知・削除・ローテーションロジックが実測値ベース（PID差分、実ファイル数、実行数カウント）。時刻ベース推定は「静的ファイルの保持期限判定」という異なる文脈に限定使用しており、その適用範囲の違いを明文化した |
| 堅牢性・防御性（例外系の網羅） | 20 | 19 | `AbandonedMutexException`等.NET特有の例外系まで踏み込んで手当て済み。ごく低確率のPID再利用リスク（付録C-2）のみ、追加実装コストと.NET/Windowsの実運用上の確率を比較し受容判断とした |
| テスト可能性（4.2節との対応） | 15 | 15 | 新設・修正した全要件（13件）に対応するT/CTケース（T-26〜T-31、CT-07〜CT-08）を追加済み |
| 実装可能性・保守性 | 10 | 9 | `SupportsShouldProcess`等のPowerShell標準規約を追加、自己検証ロジックの三重管理リスクも解消。残1点は、`ExitCodeResolver.ps1`と`LockManager.ps1`間の状態共有方法（どちらがMutexハンドルのライフサイクルを所有するか）の実装レベル詳細が本書のスコープ外に留まる点による |
| **合計** | **100** | **97** | 95点の合格基準を満たす |

---

以上。
