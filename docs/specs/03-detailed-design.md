# 詳細設計書：VBA-SrcPorter（VBAソースコード／リボンUI／メッセージ管理 統合同期PowerShellモジュール）

版数：1.1.0　対象：Windows 10/11 + PowerShell 7.x／Windows PowerShell 5.1
リポジトリ名：vba-src-porter
基準文書：`VBA-SrcPorter_システム要件定義書_v2.1.0`（以下「要件定義書」）、`VBA-SrcPorter_基本設計書_v1.1.0`（以下「基本設計書」）
作成日：2026-07-11（v1.0.0）／2026-07-12（v1.1.0改訂）

## 改訂履歴

| 版数 | 内容 |
|---|---|
| 1.0.0 | 初版。要件定義書v2.1.0・基本設計書v1.1.0に基づき、Private/Public全関数のシグネチャ・IPO・疑似コード、VBA側全メンバー定義、データ構造フィールド定義、Pesterテスト骨子を新規策定。内部敵対的レビューにより9件の指摘（重大3件・中4件・軽微2件）を是正。詳細は付録G-1、残存事項は11章、自己評価は付録Hを参照 |
| **1.1.0** | **v1.0.0に対する第三者（外部）敵対的レビューを実施し、新たに10件の指摘（重大3件・中3件・軽微4件）を検出・是正、加えて是正を行わず記録に留める残存リスク3件を新規識別（11章6〜8項）。主な是正：①AccessVBOM確認手順を実装するPrivate関数が本文中どこにも定義されておらず誤ったセクション参照（「9.1節」）のみが存在していた欠落を解消（4.2節に`Test-AccessVbomEnabled`を新設）、②`Import-RibbonXml`でXML妥当性検証がZIP更新（`Remove-ObsoleteRibbonEntry`実行・ZipArchiveのUpdateモードOpen）より後段にあり、検証失敗時のバックアップ復元（`Copy-Item`）がZipArchiveオープン中に実行される設計となっていたため、共有違反およびDispose時の遅延書き込みによる復元内容の上書きリスクを是正（検証をZIP操作より前段へ移動）、③`Export-VbaProject`/`Import-VbaProject`/`Test-MessageSheet`で`Workbooks.Open`失敗時（終了コード71）に`$ownedPid`解決処理（PIDスナップショット差分）が未実行のまま`finally`へ抜け、孤立プロセス検知が機能しない設計上の穴を是正（PID差分取得を`New-ExcelComSession`直後・`Workbooks.Open`実行前へ前倒し）。残る7件の是正内容は付録G-2、残存事項の追加は11章6〜8項、自己評価は付録Hを参照** |

---

## 1. 本書の位置づけ

### 1.1 目的・スコープ

基本設計書は「どのように実現するか」を設計観点（アーキテクチャ／I/F／データ／処理方式／非機能／テスト）単位で確定した。本書はこれを受け、**実装者が本書のみを見てPowerShell/VBAコードを書き起こせる粒度**まで一段階具体化することを目的とする。具体的には以下を新規に確定する。

1. 全Private関数（6ファイル・25関数。v1.0.0時点は24関数、v1.1.0で`Test-AccessVbomEnabled`を追加し25関数。付録G-2 No.1）のシグネチャ（パラメータ型・戻り値型）とIPO（Input/Process/Output）、および分岐を含む処理疑似コード。
2. 全Public関数（5関数）の、Private関数呼び出し列を明示した`try/catch/finally`構造の疑似コード。
3. VBA側6メンバー（インターフェース2・クラス2・標準モジュール2）の全プロシージャ・全プライベート変数の定義と処理疑似コード。
4. 基本設計書では未確定だった実装レベルの詳細（後述1.5節・4章・付録G参照）。
5. Pesterテストケース骨子（Describe/Context/It構造とモック方針）。

要件定義書・基本設計書に明記済みの数値・判定式・アルゴリズム手順・優先順位・Mutex名・終了コード体系を変更する権限は本書にはない。三者間に齟齬が生じた場合は要件定義書 > 基本設計書 > 本書の順を正とする。ただし基本設計書が意図的に実装詳細へ踏み込まなかった箇所（例：ログ同時書き込みの排他機構）については、本書が要件定義書の制約（G4決定論性等）に反しない範囲で新規に確定する。この場合は該当箇所に「本書新規確定事項」と明記する。

### 1.2 参照文書

| 文書名 | 版数 |
|---|---|
| VBA-SrcPorter システム要件定義書 | 2.1.0 |
| VBA-SrcPorter 基本設計書 | 1.1.0 |

### 1.3 用語定義（基本設計書1.3節からの継承分は省略し、本書で新規に導入する用語のみ記載）

| 用語 | 定義 |
|---|---|
| エラーレコード（ErrorRecord） | 本書7.1節で定義する、`Write-VbaSrcPorterLog`の入力および`Resolve-FinalExitCode`の入力集合の要素となる共通PSCustomObject構造 |
| Private内部依存グラフ | Private層内部での関数間呼び出し関係。基本設計書2.1節の図は公開層→内部基盤層→外部リソースの3層のみを描画し内部基盤層内部の依存関係を扱っていないため、本書3.3節で新規に定義する |
| 純粋関数（Pure Function） | 外部リソース（COM・ファイルシステム・Mutex）へ副作用を持たず、入力のみから出力が決定される関数。Pesterでの単体テスト対象として本書10章で識別する |

### 1.4 詳細設計の記述粒度方針

- 関数は「シグネチャ」「IPO表」「処理疑似コード（箇条書き番号形式、PowerShell構文そのものではなく処理意図を表す擬似コード）」「例外・エラー」「呼び出し元／呼び出し先」の5項目を最小単位として記載する。
- 疑似コードはPowerShell 5.1/7.4両対応制約（要件定義書1.1節・基本設計書9.2節）に従い、三項演算子・パイプライン連鎖`&&`等7.x固有構文を用いない表記で統一する。
- 実際のコード実装（本番の`.ps1`/`.cls`ファイル内容）は本書のスコープ外とする。本書は「実装者が別途コーディングする際の設計図」であり、コード生成物そのものではない。

### 1.5 命名規則

| 対象 | 規則 | 例 |
|---|---|---|
| Public/Private関数 | PowerShell承認動詞-単数名詞（`Get-Verb`準拠） | `Export-VbaComponents`, `Resolve-ComponentConflict` |
| 関数ローカル変数 | camelCase、`$`プレフィックス | `$existingMap`, `$ownedPid` |
| モジュールスコープ定数 | `$script:`プレフィックス＋PascalCase | `$script:ExitCodePriority` |
| PSCustomObject型（設計上の疑似型名） | PascalCase、本書上の呼称として使用（実装は`[PSCustomObject]`で代用し、型変換は行わない） | `VbaSrcPorterErrorRecord`, `ConflictResolution` |
| VBAプロシージャ | 既存のVBA命名慣習（Public/Private別大文字開始） | `IMessageRepository_GetMessage` |
| VBAプライベート変数 | `m_`プレフィックス | `m_Cache`, `m_Initialized` |

---

## 2. モジュール構成・ファイル一覧

基本設計書2.2節・2.4節の構成をそのまま実装対象ファイルリストとして確定する。追加・変更はない。

| 区分 | ファイル | 本書対応節 |
|---|---|---|
| マニフェスト | `VBA-SrcPorter.psd1` | 2.1 |
| ルートモジュール | `VBA-SrcPorter.psm1` | 2.2 |
| Public（5） | `Export-VbaProject.ps1`, `Import-VbaProject.ps1`, `Export-RibbonXml.ps1`, `Import-RibbonXml.ps1`, `Test-MessageSheet.ps1` | 5章 |
| Private（6） | `LockManager.ps1`, `ComHelper.ps1`, `VbaSyncCore.ps1`, `ZipXmlHelper.ps1`, `Logger.ps1`, `ExitCodeResolver.ps1` | 4章 |
| VBA（6） | `IMessageRepository.cls`, `IErrorLogger.cls`, `clsMessageRepository.cls`, `clsErrorLogger.cls`, `modMessageAccessor.bas`, `modController.bas` | 6章 |
| テスト | `tests/CharacterizationTests/*.Tests.ps1` | 10章 |

### 2.1 `VBA-SrcPorter.psd1` 確定値

| キー | 確定値 |
|---|---|
| `RootModule` | `'VBA-SrcPorter.psm1'` |
| `ModuleVersion` | `'2.1.0'` |
| `PowerShellVersion` | `'5.1'` |
| `FunctionsToExport` | `@('Export-VbaProject','Import-VbaProject','Export-RibbonXml','Import-RibbonXml','Test-MessageSheet')` |
| `CmdletsToExport` | `@()` |
| `AliasesToExport` | `@()` |
| `VariablesToExport` | `@()`（**本書新規確定**：明記漏れがあるとワイルドカード既定`'*'`が暗黙適用され意図しない変数露出を招くため、Cmdlet/Aliasと同様に空配列を明示する） |

### 2.2 `VBA-SrcPorter.psm1` 処理疑似コード

```markdown
1. $executionPolicy = Get-ExecutionPolicy -Scope Process（プロセススコープを優先し、未設定ならCurrentUser→LocalMachineの順に実効値を確認）
2. If $executionPolicy -eq 'Restricted' Then
     throw <終了コード20相当の例外>（Import-Module自体を失敗させる。以降のPublic関数は呼び出し不可）
3. Get-ChildItem "$PSScriptRoot/Private/*.ps1" | Sort-Object Name |
     ForEach { . $_.FullName }
4. Get-ChildItem "$PSScriptRoot/Public/*.ps1" | Sort-Object Name |
     ForEach { . $_.FullName }
5. $expectedFunctions = (Test-ModuleManifest -Path (Join-Path $PSScriptRoot 'VBA-SrcPorter.psd1')).ExportedFunctions.Keys
6. $actualFunctions = Get-ChildItem "$PSScriptRoot/Public/*.ps1" | ForEach { $_.BaseName }
7. $diff = Compare-Object -ReferenceObject $expectedFunctions -DifferenceObject $actualFunctions
8. If $diff -ne $null Then Write-Warning "FunctionsToExportとPublic/実体が不一致: <diff内容>"
9. Export-ModuleMember -Function $expectedFunctions
```

---

## 3. 共通定義（定数・データ型・Private層内依存関係）

### 3.1 終了コード定数

`ExitCodeResolver.ps1`冒頭でモジュールスコープ定数として定義し、Logger.ps1・各Public関数から参照する。

```powershell
$script:ExitCodePriority = @(10, 20, 61, 60, 70, 71, 31, 41, 32, 33, 34, 51, 52, 53, 54, 55, 99, 0)
```

要件定義書3.6節の優先順位表と1:1対応する。配列内での`33`→`34`の並び順自体が「同順位時はコード番号が小さい方を採用する」という副次規則の実装を兼ねる（走査時に先に一致した方を採用するため、別途の数値比較コードは不要）。

### 3.2 列挙的定数（PowerShellでは検証用ハッシュテーブル／文字列定数として実装）

| 論理名 | 取り得る値 | 用途 |
|---|---|---|
| `ComponentType` | `1`(StdModule) / `2`(ClassModule) / `3`(MSForm) / `100`(Document) | 要件定義書1.4節の対応表そのもの |
| `LockAccess` | `'ReadOnly'` / `'Exclusive'` | `Test-VbaSrcPorterFileLock -Access`パラメータの許容値。`ReadOnly`→`FileAccess.Read`+`FileShare.Read`、`Exclusive`→`FileAccess.ReadWrite`+`FileShare.None`（要件定義書3.4節1項の写像を関数内部でハードコードせず、本表を単一の変換元とする） |
| `RibbonKind` | `'CustomUI2007'` / `'CustomUI2010Plus'` | `customUI.xml`/`customUI14.xml`の内部識別子 |
| `ConflictResolution` | `'NewImport'` / `'RemoveThenImport'` / `'InjectCode'` / `'TypeMismatch'` | `Resolve-ComponentConflict`の戻り値（5.1.3節の4分類に対応） |
| `LogLevel` | `'INFO'` / `'WARN'` / `'ERROR'` | `Write-VbaSrcPorterLog -Level` |

### 3.3 エラーレコード共通構造（本書新規確定）

**背景**：要件定義書3.3節4項・3.6節はNDJSONログの4項目（`timestamp`, `errorCode`, `targetPath`, `stackTrace`）と、実行中に検出された該当エラーコード集合を`Resolve-FinalExitCode`へ渡す必要性の両方を規定するが、基本設計書はこの2つの消費先（ログ出力と終了コード集約）に共通する「実行中エラー情報の保持形式」を定義していない。各Public関数が独自にリストを持ち回ると記録漏れ・二重管理のリスクがあるため、本書で単一の共通構造を確定する。

| フィールド | 型 | 内容 |
|---|---|---|
| `ErrorCode` | `[int]` | 要件定義書3.7節の値 |
| `Level` | `[string]`（`LogLevel`） | `ERROR`/`WARN`/`INFO` |
| `Message` | `[string]` | 人間可読メッセージ |
| `TargetPath` | `[string]` | 対象ファイル・コンポーネントのパスまたは名前 |
| `Timestamp` | `[string]`（ISO8601） | 発生日時（記録時に`Write-VbaSrcPorterLog`が付与、生成側では未設定でよい） |
| `StackTrace` | `[string]` | `$_.ScriptStackTrace`または呼び出し元が組み立てた文脈情報 |

各Public関数は関数冒頭で`$errorRecords = New-Object System.Collections.Generic.List[object]`を初期化し、処理中に検出した事象を都度この構造で`Add()`する。`finally`ブロック末尾で「①全件を`Write-VbaSrcPorterLog`へ渡してNDJSON記録」「②`$errorRecords.ErrorCode`の集合を`Resolve-FinalExitCode`へ渡して最終終了コードを決定」の2段階処理を行う。これにより「記録の完全性」（要件定義書3.6節）と「単一終了コード返却」を1つのデータ構造から両立させる。

### 3.4 Private層内部依存グラフ（本書新規確定）

基本設計書2.1節の図は「公開層→内部基盤層→外部リソース」の3層のみを描画し、内部基盤層（Private）内部でのファイル間依存を明示していない。実装時の循環依存回避のため、本書で以下のとおり一方向性を確定する。

```mermaid
graph LR
    LockManager --> Logger
    ComHelper --> Logger
    VbaSyncCore --> Logger
    ZipXmlHelper --> Logger
    ExitCodeResolver -.依存なし.-> ExitCodeResolver
    Logger -.依存なし.-> Logger
```

- `Logger.ps1`と`ExitCodeResolver.ps1`は他Privateファイルへ依存しない葉ノードとして設計する（`ExitCodeResolver.ps1`は3.1節の定数と純粋な配列走査のみで完結する純粋関数、`Logger.ps1`は`System.IO`/`System.Threading`のみに依存する）。
- `LockManager.ps1`はAbandoned Mutex検知時のWARNログ出力（要件定義書3.5節）を`Logger.ps1`の`Write-VbaSrcPorterLog`へ委譲する。これにより「WasAbandonedフラグを戻り値で返し呼び出し元（5公開関数）がログ出力を重複実装する」設計を避け、DRY原則を満たす。
- `ComHelper.ps1`はPID残存強制終了時のERRORログ出力（要件定義書3.1節8d）を同様に`Logger.ps1`へ委譲する。
- `VbaSyncCore.ps1`・`ZipXmlHelper.ps1`は処理内で検出したWARN相当事象（`.frx`ハッシュ不一致、リボンXML多重定義等）を同様に`Logger.ps1`へ委譲する。
- 上記4ファイルから`Logger.ps1`への依存はいずれも一方向であり、循環は発生しない。

---

## 4. Private関数 詳細設計

### 4.1 `LockManager.ps1`

#### `Get-VbaSrcPorterMutexName`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Get-VbaSrcPorterMutexName -Path [string] -Kind [string]('Target'\|'ExcelAutomation'\|'LogWrite') [-ScriptName [string]] [-LogDate [string]]` |
| 戻り値 | `[string]` Mutex名 |
| 処理疑似コード | `1. If $Kind -eq 'ExcelAutomation' Then return 'Global\VBASrcPorter_ExcelAutomation'`<br>`2. If $Kind -eq 'Target' Then`<br>`   a. $fullPath = [System.IO.Path]::GetFullPath($Path)`<br>`   b. $normalized = $fullPath.ToUpperInvariant()`<br>`   c. $hashBytes = [System.Security.Cryptography.SHA256]::Create().ComputeHash([System.Text.Encoding]::UTF8.GetBytes($normalized))`<br>`   d. $hex = ($hashBytes \| ForEach { $_.ToString('x2') }) -join ''`<br>`   e. return 'Global\VBASrcPorter_Target_' + $hex.Substring(0,16)`<br>`3. If $Kind -eq 'LogWrite' Then return 'Global\VBASrcPorter_LogWrite_' + $ScriptName + '_' + $LogDate`（9.1節参照、本書新規確定分） |
| 例外 | なし（純粋関数） |
| 呼び出し元 | 全Public関数（Target）、`Enter-VbaSrcPorterLock`呼び出し前段、`Write-VbaSrcPorterLog`（LogWrite） |
| 備考 | **純粋関数**。Pester単体テスト対象（10.1節）。要件定義書T-31（大文字小文字・相対/絶対パス差異の正規化）はこの関数の単体テストで直接検証可能。 |

#### `Enter-VbaSrcPorterLock`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Enter-VbaSrcPorterLock -MutexName [string]` |
| 戻り値 | `[PSCustomObject] @{ Acquired=[bool]; Mutex=[System.Threading.Mutex]; WasAbandoned=[bool] }` |
| 処理疑似コード | `1. $createdNew = $false`<br>`2. $mutex = New-Object System.Threading.Mutex($false, $MutexName, [ref]$createdNew)`<br>`3. Try { $acquired = $mutex.WaitOne(0); $wasAbandoned = $false }`<br>`4. Catch [System.Threading.AbandonedMutexException] { $acquired = $true; $wasAbandoned = $true }`<br>`5. If $wasAbandoned Then Write-VbaSrcPorterLog -Level WARN -ErrorCode 0 -Message '前回実行が異常終了した可能性（Abandoned Mutex検知）' -TargetPath $MutexName`（3.4節依存関係に基づきLogger.ps1へ委譲）<br>`6. return @{Acquired=$acquired; Mutex=$mutex; WasAbandoned=$wasAbandoned}` |
| 例外・エラー | 呼び出し元は`Acquired=$false`の場合、`$mutex.Dispose()`を実行した上で終了コード`61`を記録する（要件定義書3.5節） |
| 呼び出し元 | 5公開関数すべて（Target Mutex・Excel自動化Mutex双方の取得に共通利用） |

#### `Exit-VbaSrcPorterLock`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Exit-VbaSrcPorterLock -Mutex [System.Threading.Mutex] -Acquired [bool]` |
| 戻り値 | なし |
| 処理疑似コード | `1. If $Acquired -eq $true Then Try { $Mutex.ReleaseMutex() } Catch { }（Release失敗は握りつぶす。Disposeは必ず実行するため二重解放例外で処理全体を止めない）`<br>`2. $Mutex.Dispose()` |
| 呼び出し元 | 5公開関数の`finally`ブロック。要件定義書3.5節末尾「Mutexは`finally`ブロックで確実に`ReleaseMutex()`・`Dispose()`する」に対応 |

#### `Test-VbaSrcPorterFileLock`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Test-VbaSrcPorterFileLock -Path [string] -Access [string]('ReadOnly'\|'Exclusive')` |
| 戻り値 | `[bool]`（`$true`=ロック中） |
| 処理疑似コード | `1. $fileAccess, $fileShare = 3.2節LockAccess対応表に従い決定`<br>`   （ReadOnly → [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read）`<br>`   （Exclusive → [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None）`<br>`2. Try {`<br>`     $handle = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, $fileAccess, $fileShare)`<br>`     $handle.Close()`<br>`     return $false`<br>`   }`<br>`3. Catch [System.IO.IOException] { return $true }` |
| 例外・エラー | `IOException`以外（`FileNotFoundException`等）は再送出し、呼び出し元が終了コード`99`（未分類）として扱う |
| 呼び出し元 | 5公開関数すべて。Target Mutex取得直後・その他一切のファイルアクセスより前（要件定義書3.4節4項・付録B-2是正） |

---

### 4.2 `ComHelper.ps1`

#### `Test-AccessVbomEnabled`（**v1.1.0新設・付録G-2 No.1是正**）

| 項目 | 内容 |
|---|---|
| シグネチャ | `Test-AccessVbomEnabled` |
| 戻り値 | `[bool]`（`$true`=`AccessVBOM`が`1`、`$false`=`0`・未設定・判定不能のいずれか） |
| 処理疑似コード | `1. $c2rPath = 'HKCU:\Software\Microsoft\Office\ClickToRun\Configuration'`<br>`2. If Test-Path $c2rPath Then`<br>`     $verRaw = (Get-ItemProperty -Path $c2rPath -Name VersionToReport -ErrorAction SilentlyContinue).VersionToReport`<br>`     If $verRaw -ne $null Then $majorVersion = ($verRaw -split '\.')[0] + '.0'`（例："16.0.17928.20000" → "16.0"）<br>`3. If $majorVersion -eq $null Then`（Click-to-Runキー不在＝MSI版インストールの可能性。要件定義書3.2節1項のCOM経由取得は本関数の呼び出しタイミング（Excel COMセッション生成前）では使用不可のため、レジストリ列挙による代替判定を行う）<br>`     $candidates = Get-ChildItem 'HKCU:\Software\Microsoft\Office' -ErrorAction SilentlyContinue \|`<br>`       Where-Object { $_.PSChildName -match '^\d+\.\d+$' -and (Test-Path (Join-Path $_.PSPath 'Excel\Security')) } \|`<br>`       Sort-Object { [double]$_.PSChildName } -Descending`<br>`     If $candidates.Count -eq 0 Then return $false`（バージョン特定不能＝安全側で「無効」とみなし呼び出し元で終了コード10として処理させる。要件定義書3.2節3項「VBProjectへのアクセスを試行せず」を優先する安全側判定）<br>`     $majorVersion = $candidates[0].PSChildName`<br>`4. $secPath = "HKCU:\Software\Microsoft\Office\$majorVersion\Excel\Security"`<br>`5. $accessVbom = (Get-ItemProperty -Path $secPath -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM`<br>`6. return ($accessVbom -eq 1)` |
| 例外・エラー | レジストリアクセス自体が例外を送出した場合（権限不足等）も捕捉して`$false`を返す（本関数は例外を外部へ送出しない設計とし、判定不能＝ブロックの安全側原則を一貫させる）。要件定義書3.2節3項が定める「値が0、または値自体が存在しない場合を含む」を`$accessVbom -eq 1`の否定条件として単純化し、`$null -eq 1`が`$false`となるPowerShellの標準比較挙動により未設定ケースも自動的に無効側へ倒れる |
| 呼び出し元 | `Export-VbaProject`, `Import-VbaProject`（いずれもTarget Mutex取得より前段、Excel COMセッション生成より大幅に前段で呼び出す。要件定義書3.2節4項「VBProjectへのアクセスを試行せず」を満たすため、本関数はCOM経由のバージョン取得を一切用いない） |
| 備考 | **純粋関数ではない**（レジストリという外部リソースを読み取るため）が副作用は持たない（書き込みを一切行わない）。10.1節のユニットテスト対象からは除外し（レジストリ状態のモックがPester標準機構では困難なため）、`RequiresExcel`タグの統合テストT-03側で間接検証する |

#### `New-ExcelComSession`

| 項目 | 内容 |
|---|---|
| シグネチャ | `New-ExcelComSession` |
| 戻り値 | `[PSCustomObject] @{ Excel=[__ComObject] }` |
| 処理疑似コード | `1. $excel = New-Object -ComObject Excel.Application`<br>`2. $excel.Visible = $false`<br>`3. $excel.DisplayAlerts = $false`<br>`4. $excel.AutomationSecurity = 3`（msoAutomationSecurityForceDisable）<br>`5. return @{Excel=$excel}` |
| 例外 | COM生成失敗時は終了コード`70`として呼び出し元へ伝播（例外を捕捉せずそのまま送出し、Public関数側`catch`で`70`を記録） |
| 呼び出し元 | `Export-VbaProject`, `Import-VbaProject`, `Test-MessageSheet` |

#### `Get-ExcelProcessIdSnapshot`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Get-ExcelProcessIdSnapshot` |
| 戻り値 | `[int[]]` 現在稼働中の`EXCEL.EXE`プロセスID一覧 |
| 処理疑似コード | `1. return (Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'").ProcessId` |
| 呼び出し元 | `New-ExcelComSession`呼び出しの直前（Before）・直後（After）の2回、各Public関数から呼び出す |
| 備考 | **本書新規確定**：基本設計書4.3節は`Get-OwnedExcelProcessId -Phase Before/After`という単一関数名で記述しているが、`-Phase After`の戻り値（差分）を得るには`-Phase Before`時点のPID集合を保持しておく必要があり、単一のステートレス関数として素直に実装できない。本書ではスナップショット取得（本関数）と差分解決（次項`Resolve-OwnedExcelProcessId`）を分離する。基本設計書の`-Phase`という語彙は「Before相当のスナップショット取得」「After相当の差分解決」という2呼び出しの意図を表す命名として、Public関数側の呼び出し順序（本書5章）に引き継ぐ。 |

#### `Resolve-OwnedExcelProcessId`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Resolve-OwnedExcelProcessId -Before [int[]] -After [int[]]` |
| 戻り値 | `[PSCustomObject] @{ OwnedPid=[int]; IsAmbiguous=[bool] }` |
| 処理疑似コード | `1. $diff = $After \| Where-Object { $_ -notin $Before }`<br>`2. If $diff.Count -ne 1 Then return @{OwnedPid=$null; IsAmbiguous=$true}`（要件定義書3.1節8c：複数件検出時は終了コード99）<br>`3. return @{OwnedPid=$diff[0]; IsAmbiguous=$false}` |
| 呼び出し元 | 各Public関数（Excel COM使用系3関数）。`IsAmbiguous=$true`の場合、呼び出し元はエラーレコードへ`ErrorCode=99`を追加し処理を中断する |
| 備考 | **純粋関数**。Pester単体テスト対象。 |

#### `Close-ExcelComSession`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Close-ExcelComSession -Session [PSCustomObject] -Workbook [__ComObject] -OwnedPid [int] -SaveChanges [bool]` |
| 戻り値 | なし |
| 処理疑似コード | `1. If $SaveChanges -eq $true Then $Workbook.Save() Else $Workbook.Close($false)`（Saveを実行済みの場合はCloseへ`$false`を渡し二重保存を避ける。要件定義書3.1節4項）<br>`2. $Session.Excel.Quit()`<br>`3. 生成順の逆順（VBComponent→VBComponents→VBProject→Worksheet→Workbook→Application）で取得済みCOM参照を配列から取り出し`<br>`   ForEach ($obj in $comObjectStack) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) \| Out-Null }`<br>`4. Remove-Variable -Name Workbook, Excel -ErrorAction SilentlyContinue`<br>`5. [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()`<br>`6. [System.GC]::Collect(); [System.GC]::WaitForPendingFinalizers()`（要件定義書3.1節7項：2回連続実行）<br>`7. $pidSetFinal = Get-ExcelProcessIdSnapshot`<br>`8. If $OwnedPid -in $pidSetFinal Then`<br>`     Write-VbaSrcPorterLog -Level ERROR -ErrorCode 99 -Message 'Quit()完了後もownedPidが残存' -TargetPath $OwnedPid`<br>`     Stop-Process -Id $OwnedPid -Force` |
| 例外・エラー | 手順1〜6のいずれかで例外が発生しても手順7〜8は`finally`相当として必ず実行する設計とする（COMリークと孤立プロセスの二重発生を防止） |
| 呼び出し元 | `Export-VbaProject`, `Import-VbaProject`, `Test-MessageSheet` |

---

### 4.3 `VbaSyncCore.ps1`

#### `Backup-SrcSnapshot`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Backup-SrcSnapshot -SrcRoot [string] -BackupRoot [string]` |
| 戻り値 | `[string]` 生成したスナップショットディレクトリの絶対パス |
| 処理疑似コード | `1. $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'`<br>`2. $dest = Join-Path $BackupRoot ('src_snapshot\' + $timestamp)`<br>`3. ForEach ($sub in @('modules','classes','forms')) {`<br>`     $srcSub = Join-Path $SrcRoot $sub`<br>`     $destSub = Join-Path $dest $sub`<br>`     New-Item -ItemType Directory -Path $destSub -Force \| Out-Null`<br>`     Get-ChildItem $srcSub -File \| ForEach {`<br>`       [System.IO.File]::Copy($_.FullName, (Join-Path $destSub $_.Name), $true)`<br>`     }`<br>`   }`<br>`4. return $dest` |
| 例外 | 個別ファイルコピー失敗は例外を送出せず、エラーレコード（`Level=WARN`）へ記録し継続する（退避処理自体の失敗でExport全体を止めない設計とする。ただし全件失敗時は呼び出し元が`99`を検討） |
| 呼び出し元 | `Export-VbaProject`（要件定義書2.1.2節手順3） |

#### `Clear-VbaSrcExportTarget`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Clear-VbaSrcExportTarget -SrcRoot [string]` |
| 戻り値 | なし |
| 処理疑似コード | `1. Remove-Item (Join-Path $SrcRoot 'modules\*.bas') -Force -ErrorAction SilentlyContinue`<br>`2. Remove-Item (Join-Path $SrcRoot 'classes\*.cls') -Force -ErrorAction SilentlyContinue`<br>`3. Remove-Item (Join-Path $SrcRoot 'forms\*.frm') -Force -ErrorAction SilentlyContinue`<br>`4. Remove-Item (Join-Path $SrcRoot 'forms\*.frx') -Force -ErrorAction SilentlyContinue`<br>`5. ForEach ($dir in @('modules','classes','forms')) { New-Item -ItemType Directory -Path (Join-Path $SrcRoot $dir) -Force \| Out-Null }` |
| 設計上の制約 | `src/ribbon/`, `config/`, `backup/`, `logs/`, `work/`には一切アクセスしない（要件定義書2.1.2節手順9・G1）。本関数の実装は`$SrcRoot`配下の`modules/classes/forms`3サブディレクトリのみをハードコードした対象とし、ワイルドカードによる`src/`全体削除は設計上禁止する |
| 呼び出し元 | `Export-VbaProject`（`-WhatIf`非指定時のみ。2.5節ShouldProcess判定後） |

#### `Export-VbaComponents`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Export-VbaComponents -VBProject [object] -SrcRoot [string]` |
| 戻り値 | `[PSCustomObject[]]`（各要素：`@{Name; Type; ExportedPath}`） |
| 処理疑似コード | `1. $results = New-Object System.Collections.Generic.List[object]`<br>`2. ForEach ($component in $VBProject.VBComponents) {`<br>`     If $component.Type -notin @(1,2,3) Then Continue`（100は対象外）<br>`     $ext = 3.2節ComponentType対応（1→.bas, 2→.cls, 3→.frm）`<br>`     $targetPath = Join-Path $SrcRoot (種別ディレクトリ + '\' + $component.Name + $ext)`<br>`     $component.Export($targetPath)`<br>`     $results.Add(@{Name=$component.Name; Type=$component.Type; ExportedPath=$targetPath})`<br>`   }`<br>`3. return $results` |
| 備考 | `.frm`の場合、VBEの`Export()`が`.frx`を同時生成する（要件定義書2.1.6節）。本関数は`.frx`のバイト操作を一切行わず、生成を待つのみ |
| 呼び出し元 | `Export-VbaProject` |

#### `Export-DocumentModuleCode`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Export-DocumentModuleCode -VBProject [object] -SrcRoot [string]` |
| 戻り値 | なし |
| 処理疑似コード | `1. ForEach ($component in $VBProject.VBComponents) {`<br>`     If $component.Type -ne 100 Then Continue`<br>`     $lineCount = $component.CodeModule.CountOfLines`<br>`     If $lineCount -eq 0 Then $text = '' Else $text = $component.CodeModule.Lines(1, $lineCount)`<br>`     $path = Join-Path $SrcRoot ('modules\__Document_' + $component.Name + '.bas')`<br>`     Set-Content -Path $path -Value $text -Encoding <CP932相当のエンコーディングオブジェクト> -NoNewline`<br>`   }` |
| 呼び出し元 | `Export-VbaProject`（要件定義書2.1.5節） |

#### `Get-ExistingVbaComponentMap`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Get-ExistingVbaComponentMap -VBProject [object]` |
| 戻り値 | `[System.Collections.Generic.Dictionary[string,int]]`（キー：`ToUpperInvariant()`正規化名、値：Type） |
| 処理疑似コード | `1. $map = New-Object 'System.Collections.Generic.Dictionary[string,int]'`<br>`2. ForEach ($component in $VBProject.VBComponents) { $map[$component.Name.ToUpperInvariant()] = $component.Type }`<br>`3. return $map` |
| 呼び出し元 | `Import-VbaProject` |

#### `Resolve-ComponentConflict`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Resolve-ComponentConflict -ExistingMap [Dictionary[string,int]] -ComponentName [string] -TargetExtension [string]('.bas'\|'.cls'\|'.frm')` |
| 戻り値 | `[string]`（`ConflictResolution`列挙値：`'NewImport'` / `'RemoveThenImport'` / `'InjectCode'` / `'TypeMismatch'`） |
| 処理疑似コード | `1. $key = $ComponentName.ToUpperInvariant()`<br>`2. If $ExistingMap.ContainsKey($key) -eq $false Then return 'NewImport'`<br>`3. $existingType = $ExistingMap[$key]`<br>`4. If $existingType -eq 100 Then return 'InjectCode'`<br>`5. $expectedType = 拡張子→Type変換（.bas→1, .cls→2, .frm→3）`<br>`6. If $existingType -eq $expectedType Then return 'RemoveThenImport'`<br>`7. return 'TypeMismatch'` |
| 例外 | なし |
| 備考 | **純粋関数**。副作用（実際のRemove/Import実行）を一切持たない設計とし、基本設計書5.1.3節が明記する「単一責任原則・テスト容易性」要求を満たす。Pester単体テスト対象（CT相当ではなく通常ユニットテストとして10章で扱う） |
| 呼び出し元 | `Import-VbaComponents` |

#### `Import-VbaComponents`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Import-VbaComponents -VBProject [object] -SrcRoot [string] -ExistingMap [Dictionary[string,int]] -ShouldProcessCallback [scriptblock] -ErrorRecords [System.Collections.Generic.List[object]]` |
| 戻り値 | `[bool]`（`$true`=即時中断（`TypeMismatch`検出）、`$false`=全件処理完了） |
| 処理疑似コード | `1. $targets = Get-ChildItem $SrcRoot -Recurse -Include *.bas,*.cls,*.frm \| Where-Object { $_.Name -notlike '__Document_*' }`<br>`2. ForEach ($file in $targets) {`<br>`     $name = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)`<br>`     $resolution = Resolve-ComponentConflict -ExistingMap $ExistingMap -ComponentName $name -TargetExtension $file.Extension`<br>`     Switch ($resolution) {`<br>`       'TypeMismatch' { $ErrorRecords.Add(ErrorCode=32,...); return $true }`（原本保護のためその場で中断。要件定義書2.1.3節手順9c）<br>`       'InjectCode' {`<br>`          If (& $ShouldProcessCallback "コード注入: $name") Then Import-DocumentModuleCode の該当コンポーネント単体処理を実行`<br>`          Else ログのみ記録（DryRun）`<br>`       }`<br>`       'RemoveThenImport' {`<br>`          If (& $ShouldProcessCallback "Remove→Import: $name") Then`<br>`             既存コンポーネントを$VBProject.VBComponents.Remove()`<br>`             .frmの場合、事前検証（Test-FrxPresence, Test-OleObjectBlobReference）を実施し、`<br>`               不在→ErrorRecords.Add(33), Continue（当該フォームのみスキップ）`<br>`               参照名不一致→ErrorRecords.Add(34), Continue`<br>`             $VBProject.VBComponents.Import($file.FullName)`<br>`          Else ログのみ記録（DryRun）`<br>`       }`<br>`       'NewImport' { 同上のRemoveThenImportからRemoveを除いた手順 }`<br>`     }`<br>`   }`<br>`3. return $false` |
| 例外・エラー | `TypeMismatch`検出時は即時`return $true`により呼び出し元（`Import-VbaProject`）へ「中断」を通知する。`33`/`34`は当該アイテムのみ`Continue`し全体は継続する（要件定義書2.1.3節手順10・非対称性） |
| 呼び出し元 | `Import-VbaProject` |
| 備考 | `$ShouldProcessCallback`は`$PSCmdlet.ShouldProcess`をラップしたスクリプトブロックとして呼び出し元（Public関数）から注入する。これにより本Private関数はPSCmdletコンテキストを直接持たずに`-WhatIf`分岐を実装できる（Private層がPSCmdletに依存しない設計とし、単体テスト時のモック容易性を確保） |

#### `Import-DocumentModuleCode`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Import-DocumentModuleCode -VBProject [object] -ComponentName [string] -SourceFilePath [string]` |
| 戻り値 | なし |
| 処理疑似コード | `1. $component = $VBProject.VBComponents.Item($ComponentName)`<br>`2. $codeModule = $component.CodeModule`<br>`3. If $codeModule.CountOfLines -gt 0 Then $codeModule.DeleteLines(1, $codeModule.CountOfLines)`（0件時はスキップ。要件定義書2.1.5節） <br>`4. $text = Get-Content -Path $SourceFilePath -Raw -Encoding <CP932相当>`<br>`5. $codeModule.AddFromString($text)` |
| 呼び出し元 | `Import-VbaComponents`（`InjectCode`分岐時） |

#### `Test-FrxPresence`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Test-FrxPresence -FrmPath [string]` |
| 戻り値 | `[bool]`（`$true`=対応する`.frx`が同一ディレクトリ・同一ベース名で存在） |
| 処理疑似コード | `1. $frxPath = [System.IO.Path]::ChangeExtension($FrmPath, '.frx')`<br>`2. return Test-Path $frxPath -PathType Leaf` |
| 呼び出し元 | `Import-VbaComponents`（`.frm`インポート時の事前検証。不在時は`33`） |

#### `Test-OleObjectBlobReference`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Test-OleObjectBlobReference -FrmPath [string]` |
| 戻り値 | `[bool]`（`$true`=一致） |
| 処理疑似コード | `1. $frmText = Get-Content -Path $FrmPath -Raw -Encoding <CP932相当>`<br>`2. $match = [regex]::Match($frmText, 'OleObjectBlob\s*=\s*"([^"]+)"')`<br>`3. If $match.Success -eq $false Then return $true`（参照行自体が存在しない場合は不一致判定の対象外とする）<br>`4. $referencedName = $match.Groups[1].Value`<br>`5. $actualName = [System.IO.Path]::GetFileName([System.IO.Path]::ChangeExtension($FrmPath, '.frx'))`<br>`6. return ($referencedName -eq $actualName)` |
| 呼び出し元 | `Import-VbaComponents`（`.frm`インポート時の事前検証。不一致時は`34`） |
| 備考 | **純粋関数**（ファイル読み取りのみで副作用なし）。Pester単体テスト対象 |

#### `Compare-FrxHash`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Compare-FrxHash -PathBefore [string] -PathAfter [string]` |
| 戻り値 | なし |
| 処理疑似コード | `1. If (Test-Path $PathBefore) -eq $false Then return`（Export前に既存.frxがない新規フォームは比較対象外）<br>`2. $hashBefore = (Get-FileHash -Algorithm SHA256 -Path $PathBefore).Hash`<br>`3. $hashAfter = (Get-FileHash -Algorithm SHA256 -Path $PathAfter).Hash`<br>`4. If $hashBefore -ne $hashAfter Then`<br>`     Write-VbaSrcPorterLog -Level WARN -ErrorCode 0 -Message '.frxハッシュ不一致（VBE再生成による差異の可能性、処理は継続）' -TargetPath $PathAfter` |
| 例外 | 送出しない（要件定義書2.1.6節：処理は中断しない） |
| 呼び出し元 | `Export-VbaComponents`実行後、`.frm`を含むコンポーネントについて`Export-VbaProject`から呼び出す |

---

### 4.4 `ZipXmlHelper.ps1`

#### `Get-RibbonEntry`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Get-RibbonEntry -ZipArchive [System.IO.Compression.ZipArchive]` |
| 戻り値 | `[PSCustomObject] @{ Found14=[bool]; Found07=[bool]; Entry14=[ZipArchiveEntry]; Entry07=[ZipArchiveEntry] }` |
| 処理疑似コード | `1. $entry14 = $ZipArchive.GetEntry('customUI/customUI14.xml')`<br>`2. $entry07 = $ZipArchive.GetEntry('customUI/customUI.xml')`<br>`3. return @{Found14=($entry14 -ne $null); Found07=($entry07 -ne $null); Entry14=$entry14; Entry07=$entry07}` |
| 呼び出し元 | `Export-RibbonXml` |

#### `Save-RibbonMetaJson`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Save-RibbonMetaJson -DestFilePath [string] -ContentType [string] -RelationshipType [string]` |
| 戻り値 | なし |
| 処理疑似コード | `1. $metaPath = $DestFilePath + '.meta.json'`<br>`2. $obj = @{contentType=$ContentType; relationshipType=$RelationshipType}`<br>`3. $obj \| ConvertTo-Json -Compress \| Set-Content -Path $metaPath -Encoding UTF8` |
| 呼び出し元 | `Export-RibbonXml`（要件定義書2.2.2節手順8） |

#### `Resolve-RibbonContentType`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Resolve-RibbonContentType -RibbonFilePath [string] -Kind [string]('CustomUI2007'\|'CustomUI2010Plus')` |
| 戻り値 | `[PSCustomObject] @{ ContentType=[string]; RelationshipType=[string] }` |
| 処理疑似コード | `1. $metaPath = $RibbonFilePath + '.meta.json'`<br>`2. If Test-Path $metaPath Then`<br>`     $meta = Get-Content $metaPath -Raw \| ConvertFrom-Json`<br>`     return @{ContentType=$meta.contentType; RelationshipType=$meta.relationshipType}`<br>`3. Else`<br>`     If $Kind -eq 'CustomUI2010Plus' Then $defaultRelType = URL_2007型 Else $defaultRelType = URL_2006型`（**v1.1.0是正・付録G-2 No.7**：v1.0.0は三項演算子`?:`を用いており、1.4節が定める疑似コード記述規則（PS7.x固有構文不使用）と自己矛盾していた）<br>`     return @{ContentType='application/xml'; RelationshipType=$defaultRelType}` |
| 呼び出し元 | `Import-RibbonXml`（要件定義書2.2.4節手順7・8、G5対応） |
| 備考 | **純粋関数**（ファイル読み取りのみ）。Pester単体テスト対象。T-08・T-22の期待値（既定値`application/xml`との文字列完全一致）はこの関数の単体テストで直接検証する |

#### `Remove-ObsoleteRibbonEntry`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Remove-ObsoleteRibbonEntry -ZipArchive [ZipArchive] -ObsoleteKind [string]('CustomUI2007'\|'CustomUI2010Plus')` |
| 戻り値 | `[bool]`（`$true`=除去実施、`$false`=対象エントリなしで何もしなかった） |
| 処理疑似コード | `1. If $ObsoleteKind -eq 'CustomUI2010Plus' Then $partName = 'customUI/customUI14.xml' Else $partName = 'customUI/customUI.xml'`<br>`2. $entry = $ZipArchive.GetEntry($partName)`<br>`3. If $entry -eq $null Then return $false`<br>`4. $entry.Delete()`<br>`5. Content_Types.xmlを読み込み、対応するOverride要素（PartName一致）を削除し書き戻す`<br>`6. _rels/.relsを読み込み、対応するRelationship要素（Target一致）を削除し書き戻す`<br>`7. return $true` |
| 呼び出し元 | `Import-RibbonXml`（要件定義書2.2.4節手順5、付録B-5是正。T-28で検証） |

#### `Set-RibbonEntry`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Set-RibbonEntry -ZipArchive [ZipArchive] -Kind [string] -Content [string] -ContentType [string] -RelationshipType [string]` |
| 戻り値 | `[PSCustomObject] @{ IsNewEntry=[bool] }` |
| 処理疑似コード | `1. $partName = Kind→パス変換（customUI/customUI14.xml または customUI/customUI.xml）`<br>`2. $existing = $ZipArchive.GetEntry($partName)`<br>`3. $isNew = ($existing -eq $null)`<br>`4. If $isNew -eq $false Then $existing.Delete()`<br>`5. $newEntry = $ZipArchive.CreateEntry($partName)`<br>`6. Using $newEntry.Open()の書き込みストリームへ$Contentを書き込む`<br>`7. If $isNew -eq $true Then`<br>`     Content_Types.xmlを読み込み、同一PartNameのOverrideが存在しなければ追加（存在すればskip、重複禁止）`<br>`     _rels/.relsを読み込み、既存Relationship要素のId属性（rIdN形式）から最大N値を求め、rId(N+1)を新規採番して`<br>`       <Relationship Id="rId(N+1)" Type="$RelationshipType" Target="$partName"/>を追加`<br>`8. return @{IsNewEntry=$isNew}` |
| 例外・エラー | Content_Types.xml／_rels/.relsのパース失敗時は例外を送出し、呼び出し元が`41`として捕捉する |
| 呼び出し元 | `Import-RibbonXml`（要件定義書2.2.4節手順6〜8） |

#### `Test-XmlWellFormed`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Test-XmlWellFormed -Content [string]` |
| 戻り値 | `[bool]` |
| 処理疑似コード | `1. Try { [xml]$dummy = $Content; return $true }`<br>`2. Catch { return $false }` |
| 呼び出し元 | `Import-RibbonXml`（要件定義書2.2.4節手順9。失敗時`41`＋バックアップ復元） |
| 備考 | **純粋関数**。Pester単体テスト対象（T-09相当） |

---

### 4.5 `Logger.ps1`

#### `Write-VbaSrcPorterLog`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Write-VbaSrcPorterLog -Level [string]('INFO'\|'WARN'\|'ERROR') -ErrorCode [int] -Message [string] -TargetPath [string] [-StackTrace [string]] [-LogDir [string]='./logs'] [-ScriptName [string]]` |
| 戻り値 | なし |
| 処理疑似コード | `1. $record = @{timestamp=(Get-Date).ToString('o'); errorCode=$ErrorCode; targetPath=$TargetPath; stackTrace=$StackTrace}`<br>`2. $json = $record \| ConvertTo-Json -Compress`<br>`3. $logDate = Get-Date -Format 'yyyyMMdd'`<br>`4. $logFile = Join-Path $LogDir ($ScriptName + '_' + $logDate + '.log')`<br>`5. $mutexName = Get-VbaSrcPorterMutexName -Kind LogWrite -ScriptName $ScriptName -LogDate $logDate`<br>`6. $lockResult = Enter-VbaSrcPorterLock -MutexName $mutexName`（9.1節：本書新規確定の追記排他機構）<br>`7. Try { [System.IO.File]::AppendAllText($logFile, $json + [Environment]::NewLine, (New-Object System.Text.UTF8Encoding($false))) }`（BOMなしUTF-8）<br>`8. Finally { Exit-VbaSrcPorterLock -Mutex $lockResult.Mutex -Acquired $lockResult.Acquired }` |
| 例外 | ログ出力自体の失敗は上位処理を止めない（`Try/Catch`で握りつぶし、可能であれば標準エラー出力へフォールバック出力する）。ログ機構の障害でモジュール本体の終了コード判定を巻き込まないための設計判断 |
| 呼び出し元 | 全Public関数、`LockManager.ps1`（Abandoned WARN）、`ComHelper.ps1`（強制終了ERROR）、`VbaSyncCore.ps1`（frxハッシュ不一致WARN）、`ZipXmlHelper.ps1`（多重定義WARN） |
| 備考 | 9.1節でCT-04（複数プロセス同時追記時の非破壊）に対する排他設計の詳細を扱う |

#### `Invoke-LogRetentionSweep`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Invoke-LogRetentionSweep -LogDir [string]` |
| 戻り値 | なし |
| 処理疑似コード | `1. $threshold = (Get-Date).AddDays(-180)`<br>`2. Get-ChildItem (Join-Path $LogDir '*.log') \| Where-Object { $_.LastWriteTime -lt $threshold } \| Remove-Item -Force` |
| 呼び出し元 | 各Public関数の起動直後（要件定義書3.3節6項、T-29） |

#### `Invoke-BackupRetentionSweep`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Invoke-BackupRetentionSweep -BackupDir [string] -TargetFileName [string] -Mode [string]('File'\|'SrcSnapshot') [-MaxGenerations [int]=50]` |
| 戻り値 | なし |
| 処理疑似コード | `1. If $Mode -eq 'File' Then $items = Get-ChildItem $BackupDir -Filter ($TargetFileName + '.*.bak')`<br>`2. Else $items = Get-ChildItem (Join-Path $BackupDir 'src_snapshot') -Directory`<br>`3. If $items.Count -le $MaxGenerations Then return`<br>`4. $sorted = $items \| Sort-Object LastWriteTime`（昇順＝最古が先頭）<br>`5. $removeCount = $items.Count - $MaxGenerations`<br>`6. $sorted \| Select-Object -First $removeCount \| Remove-Item -Recurse -Force`（1回のスイープで超過分すべてを削除。要件定義書は「新規生成時に51件目に達した時点で最古1件のみ削除」と規定するため、通常運用下では$removeCountは常に1だが、手動でのファイル追加等により複数超過した場合も安全側に倒し実件数ベースで一括是正する） |
| 呼び出し元 | `Import-VbaProject`（バックアップ生成直後）、`Export-VbaProject`（`src_snapshot`生成直後） |

---

### 4.6 `ExitCodeResolver.ps1`

#### `Resolve-FinalExitCode`

| 項目 | 内容 |
|---|---|
| シグネチャ | `Resolve-FinalExitCode -DetectedCodes [int[]]` |
| 戻り値 | `[int]` |
| 処理疑似コード | `1. If $DetectedCodes -eq $null -or $DetectedCodes.Count -eq 0 Then return 0`<br>`2. ForEach ($code in $script:ExitCodePriority) { If $code -in $DetectedCodes Then return $code }`<br>`3. return 99`（優先順位配列に存在しないコードが混入した場合の防御的フォールバック。設計上到達しないはずだが未分類例外として扱う） |
| 例外 | なし |
| 備考 | **純粋関数**。3.1節の配列定数の並び順が「33/34同順位時は33を採用」という副次規則を暗黙に実装する（3.1節参照）。Pester単体テスト対象。T-23はこの関数の単体テストで直接検証可能（`@(33,34)`を入力し`33`が返ることを確認） |
| 呼び出し元 | 全Public関数の`finally`末尾 |

---

## 5. Public関数 詳細設計

各関数は「パラメータ検証」→「初期化チェック（AccessVBOM等、該当する場合）」→「Mutex取得〜本処理〜Mutex解放」→「終了コード確定」の順で構成する。`try/catch/finally`は関数全体を包む単一の構造とし、`catch`ブロックで未捕捉例外を`ErrorCode=99`として記録する。

**共通ローカル変数規約（v1.1.0明記・付録G-2 No.8）**：5.1〜5.5全ての関数は、関数冒頭（パラメータ検証直後）で`$errorRecords = New-Object System.Collections.Generic.List[object]`（3.3節）を初期化する。これは3.3節の全Public関数共通規約であり、以下各節では5.1節を除き表内に個別の「ローカル変数」行を設けず本規約を暗黙の前提とする（重複記載による保守コスト増を避けるため）。同様にExcel COMを使用する関数（5.1・5.2・5.5）は`$ownedPid`を`Try`突入前に`$null`で明示初期化する（付録G-2 No.4）。

### 5.1 `Export-VbaProject`

| 項目 | 内容 |
|---|---|
| シグネチャ | `function Export-VbaProject { [CmdletBinding(SupportsShouldProcess=$true, ConfirmImpact='High')] param([Parameter(Mandatory)][string]$WorkbookPath, [Parameter(Mandatory)][string]$OutputDir) }` |
| 戻り値 | `[int]` 終了コード |
| ローカル変数 | `$errorRecords`（3.3節構造のList）、`$targetMutex`、`$eaMutex`、`$excelSession`、`$workbook`、`$ownedPid` |
| 処理疑似コード | `0. Invoke-LogRetentionSweep`<br>`1. If (Test-AccessVbomEnabled) -eq $false Then $errorRecords.Add(10); return Resolve-FinalExitCode`（4.2節`Test-AccessVbomEnabled`、要件定義書3.2節。**v1.1.0是正**：v1.0.0は「9.1節手順」という誤った節番号を参照しており、実体となるPrivate関数が本書に存在しなかった）<br>`2. $targetMutex = Enter-VbaSrcPorterLock -MutexName (Get-VbaSrcPorterMutexName -Path $WorkbookPath -Kind Target)`<br>`   → Acquired=$false なら $errorRecords.Add(61) → return`<br>`3. Try {`<br>`     If Test-VbaSrcPorterFileLock -Path $WorkbookPath -Access ReadOnly Then $errorRecords.Add(60); return`<br>`     $snapshotPath = Backup-SrcSnapshot -SrcRoot (srcルート) -BackupRoot (backupルート)`<br>`     Invoke-BackupRetentionSweep -Mode SrcSnapshot ...`<br>`     $eaMutex = Enter-VbaSrcPorterLock -MutexName (Get-VbaSrcPorterMutexName -Kind ExcelAutomation)`<br>`       → Acquired=$false なら $errorRecords.Add(61); return`<br>`     $ownedPid = $null`（**v1.1.0是正・付録G-2 No.4**：finally到達時に未定義とならないよう明示的に初期化し、null合成に依存しない）<br>`     Try {`<br>`       $pidBefore = Get-ExcelProcessIdSnapshot`<br>`       $excelSession = New-ExcelComSession`<br>`       $pidAfter = Get-ExcelProcessIdSnapshot`（**v1.1.0是正・付録G-2 No.3**：`Workbooks.Open`より前に取得する。プロセス生成主体は`New-Object -ComObject Excel.Application`＝`New-ExcelComSession`であり`Workbooks.Open`ではないため、ここで差分確定させることで`Open`失敗時も`$ownedPid`が有効な状態を維持し孤立プロセス検知（`Close-ExcelComSession`）を機能させる）<br>`       $ownedResult = Resolve-OwnedExcelProcessId -Before $pidBefore -After $pidAfter`<br>`       If $ownedResult.IsAmbiguous Then $errorRecords.Add(99); Return`<br>`       $ownedPid = $ownedResult.OwnedPid`<br>`       $workbook = $excelSession.Excel.Workbooks.Open($WorkbookPath, $false, $true)`（UpdateLinks=false, ReadOnly=true。失敗時は例外送出、呼び出し元catchで71を記録。この時点で既に$ownedPidは確定済みのためCloseの孤立プロセス検知は正常に機能する）<br>`       If ($PSCmdlet.ShouldProcess($OutputDir, 'src配下の削除およびVBAコンポーネントExport')) {`<br>`         Clear-VbaSrcExportTarget -SrcRoot $OutputDir`<br>`         $exported = Export-VbaComponents -VBProject $workbook.VBProject -SrcRoot $OutputDir`<br>`         Export-DocumentModuleCode -VBProject $workbook.VBProject -SrcRoot $OutputDir`<br>`         ForEach ($item in $exported) { If $item.Type -eq 3 Then Compare-FrxHash -PathBefore (Join-Path $snapshotPath ('forms\' + $item.Name + '.frx')) -PathAfter (Join-Path $OutputDir ('forms\' + $item.Name + '.frx')) }`（**v1.1.0是正・付録G-2 No.9**：`$PathBefore`は手順3で取得済みの`$snapshotPath`配下の退避コピーを指すことを明示。v1.0.0は引数を「...」と省略しており一意に確定できなかった）<br>`       } Else { ログのみ記録（削除・Export予定一覧をWrite-VbaSrcPorterLog INFO出力） }`<br>`     } Finally {`<br>`       Close-ExcelComSession -Session $excelSession -Workbook $workbook -OwnedPid $ownedPid -SaveChanges $false`<br>`       Exit-VbaSrcPorterLock -Mutex $eaMutex.Mutex -Acquired $eaMutex.Acquired`<br>`     }`<br>`   } Finally { Exit-VbaSrcPorterLock -Mutex $targetMutex.Mutex -Acquired $targetMutex.Acquired }`<br>`4. ForEach ($rec in $errorRecords) { Write-VbaSrcPorterLog @rec }`<br>`5. return Resolve-FinalExitCode -DetectedCodes ($errorRecords.ErrorCode)` |
| Mutex取得順序 | Target → （ロック検知）→ src_snapshot退避 → Excel自動化 → 本処理 → Excel自動化解放 → Target解放（要件定義書2.1.2節、基本設計書4.2節の順序原則） |
| 主要エラーコード | 10, 60, 61, 70, 71, 99 |

### 5.2 `Import-VbaProject`

| 項目 | 内容 |
|---|---|
| シグネチャ | `function Import-VbaProject { [CmdletBinding(SupportsShouldProcess=$true, ConfirmImpact='High')] param([Parameter(Mandatory)][string]$WorkbookPath, [Parameter(Mandatory)][string]$SourceDir, [string]$BackupDir='./backup') }` |
| 戻り値 | `[int]` 終了コード |
| 処理疑似コード | `0. Invoke-LogRetentionSweep`<br>`1. If (Test-AccessVbomEnabled) -eq $false Then $errorRecords.Add(10); return Resolve-FinalExitCode`（4.2節`Test-AccessVbomEnabled`。**v1.1.0是正**：Export-VbaProjectと同様、v1.0.0の誤参照を解消）<br>`2. Target Mutex取得（失敗時61）`<br>`3. $aborted = $true; $ownedPid = $null`（**v1.1.0是正・付録G-2 No.4**：Try突入前に明示初期化する。v1.0.0は両変数ともTry内部でのみ代入され、`Workbooks.Open`失敗等でTry序盤の例外が発生した場合、Finally内`$saveChanges = ($aborted -eq $false)`が未定義変数の暗黙null比較挙動に依存する設計だった。明示的に「安全側＝保存しない・PID不明」で初期化することで、決定論性（G4）に沿った意図の明示化を行う）<br>`   Try {`<br>`     If Test-VbaSrcPorterFileLock -Access Exclusive Then $errorRecords.Add(60); return`<br>`     $backupPath = Join-Path $BackupDir ($WorkbookPathのファイル名 + '.' + (Get-Date -Format yyyyMMdd_HHmmss) + '.bak')`<br>`     [System.IO.File]::Copy($WorkbookPath, $backupPath, $true)`<br>`     Invoke-BackupRetentionSweep -Mode File ...`<br>`     Excel自動化Mutex取得（失敗時61）`<br>`     Try {`<br>`       $pidBefore = Get-ExcelProcessIdSnapshot`<br>`       $excelSession = New-ExcelComSession`<br>`       $pidAfter = Get-ExcelProcessIdSnapshot`（**v1.1.0是正・付録G-2 No.3**：`Workbooks.Open`より前に取得。理由はExport-VbaProject 5.1節と同一）<br>`       $ownedResult = Resolve-OwnedExcelProcessId -Before $pidBefore -After $pidAfter`<br>`       If $ownedResult.IsAmbiguous Then $errorRecords.Add(99); return`<br>`       $ownedPid = $ownedResult.OwnedPid`<br>`       $workbook = $excelSession.Excel.Workbooks.Open($WorkbookPath, $false, $false)`（ReadOnly=false。失敗時は例外送出、呼び出し元catchで71を記録。この時点で$ownedPidは既に確定済み）<br>`       $existingMap = Get-ExistingVbaComponentMap -VBProject $workbook.VBProject`<br>`       $shouldProcessCb = { param($desc) $PSCmdlet.ShouldProcess($desc, 'VBAコンポーネント変更') }`<br>`       $aborted = Import-VbaComponents -VBProject $workbook.VBProject -SrcRoot $SourceDir -ExistingMap $existingMap -ShouldProcessCallback $shouldProcessCb -ErrorRecords $errorRecords`<br>`       If $aborted -eq $false Then`<br>`         If ($PSCmdlet.ShouldProcess($WorkbookPath, 'wb.Save()')) { $workbook.Save() } Else { ログのみ記録 }`<br>`     } Finally {`<br>`       $saveChanges = ($aborted -eq $false)`<br>`       Close-ExcelComSession -Workbook $workbook -OwnedPid $ownedPid -SaveChanges $saveChanges`<br>`       Excel自動化Mutex解放`<br>`     }`<br>`   } Finally { Target Mutex解放 }`<br>`4. 全ErrorRecordsをログ出力`<br>`5. return Resolve-FinalExitCode` |
| 設計上の要点 | `$aborted=$true`（`TypeMismatch`検出）の場合、`wb.Save()`を実行せず`Close-ExcelComSession`へ`SaveChanges=$false`を渡す。既にRemove/Importが完了した他コンポーネントがあっても未保存のままブックを破棄することで原本を保護する（要件定義書2.1.3節手順9c、基本設計書5.1.2節設計注記と一致） |
| 主要エラーコード | 10, 32, 33, 34, 60, 61, 70, 71, 99 |

### 5.3 `Export-RibbonXml`

| 項目 | 内容 |
|---|---|
| シグネチャ | `function Export-RibbonXml { [CmdletBinding()] param([Parameter(Mandatory)][string]$WorkbookPath, [Parameter(Mandatory)][string]$OutputDir) }`（ShouldProcess非対応：読み取り専用のため。基本設計書3.1節） |
| 戻り値 | `[int]` |
| 処理疑似コード | `0. Invoke-LogRetentionSweep`（**v1.1.0追加・付録G-2 No.5**：v1.0.0は本ステップの記載漏れがあり、4.5節`Invoke-LogRetentionSweep`が定める「呼び出し元：各Public関数の起動直後」の規約に反していた）<br>`1. Target Mutex取得（失敗時61）`<br>`2. Try {`<br>`     If Test-VbaSrcPorterFileLock -Access ReadOnly Then $errorRecords.Add(60); return`<br>`     $zip = [System.IO.Compression.ZipFile]::Open($WorkbookPath, 'Read')`<br>`     Try {`<br>`       $ribbon = Get-RibbonEntry -ZipArchive $zip`<br>`       If $ribbon.Found14 -eq $false -and $ribbon.Found07 -eq $false Then`<br>`         Write-VbaSrcPorterLog -Level INFO -Message 'NoCustomUI'`（エラーではなく正常終了）<br>`       Else {`<br>`         If $ribbon.Found14 -and $ribbon.Found07 Then Write-VbaSrcPorterLog -Level WARN -Message '多重定義'`<br>`         If $ribbon.Found14 Then`<br>`           customUI14.xmlをsrc/ribbon/へ抽出し、Content_Types/_relsから実測ContentType/RelationshipTypeを取得`<br>`           Save-RibbonMetaJson -DestFilePath ... -ContentType ... -RelationshipType ...`<br>`         If $ribbon.Found07 Then 同様に customUI.xml側を処理`<br>`       }`<br>`     } Finally { $zip.Dispose() }`<br>`   } Finally { Target Mutex解放 }`<br>`3. ログ出力・Resolve-FinalExitCode` |
| 主要エラーコード | 60, 61, 99 |
| 備考 | Excel COM・AccessVBOMチェックいずれも不使用（要件定義書2.2.1節・3.2節4項） |

### 5.4 `Import-RibbonXml`

| 項目 | 内容 |
|---|---|
| シグネチャ | `function Import-RibbonXml { [CmdletBinding(SupportsShouldProcess=$true, ConfirmImpact='High')] param([Parameter(Mandatory)][string]$WorkbookPath, [Parameter(Mandatory)][string]$SourceFile, [string]$BackupDir='./backup') }` |
| 戻り値 | `[int]` |
| 処理疑似コード | `0. Invoke-LogRetentionSweep`<br>`1. Target Mutex取得（失敗時61）`<br>`2. Try {`<br>`     If Test-VbaSrcPorterFileLock -Access Exclusive Then $errorRecords.Add(60); return`<br>`     バックアップ複製（Import-VbaProjectと同様の命名規則）`<br>`     $content = Get-Content -Path $SourceFile -Raw -Encoding UTF8`<br>`     If (Test-XmlWellFormed -Content $content) -eq $false Then`<br>`       $errorRecords.Add(41); return`（**本書新規確定（v1.1.0是正）**：この時点では原本ワークブックのZIPをまだ一切Openしていないため、復元処理は不要かつ実行しない。妥当性検証をZIP更新オープンより前段に置くことで、検証失敗時に「ZipArchiveがUpdateモードでOpen中の同一パスへCopy-Itemで上書きを試みる」という共有違反、および仮に上書きが成立した場合でも後続の`$zip.Dispose()`が旧バッファ内容を復元後ファイルへ再書き込みしてしまう二次破損の双方を構造的に排除する（v1.0.0の設計はこの2つの操作が同一Try区間内でZipArchiveオープン中に発生しており、T-09の期待結果「原本ブックが編集前と同一ハッシュ」を安定して満たせなかった）<br>`     $kind = $SourceFileの拡張子から判定（customUI14.xml→CustomUI2010Plus, customUI.xml→CustomUI2007）`<br>`     $zip = [System.IO.Compression.ZipFile]::Open($WorkbookPath, 'Update')`<br>`     Try {`<br>`       $existing = Get-RibbonEntry -ZipArchive $zip`<br>`       If $kind -eq 'CustomUI2010Plus' Then $obsoleteKind = 'CustomUI2007' Else $obsoleteKind = 'CustomUI2010Plus'`<br>`       $switchDetected = ($obsoleteKind -eq 'CustomUI2007' -and $existing.Found07) -or ($obsoleteKind -eq 'CustomUI2010Plus' -and $existing.Found14)`<br>`       If $switchDetected Then`<br>`         If ($PSCmdlet.ShouldProcess($WorkbookPath, '旧customUIエントリ除去')) { Remove-ObsoleteRibbonEntry -ZipArchive $zip -ObsoleteKind $obsoleteKind } Else { ログのみ記録 }`<br>`       If ($PSCmdlet.ShouldProcess($WorkbookPath, 'customUIエントリ書込')) {`<br>`         $ct = Resolve-RibbonContentType -RibbonFilePath $SourceFile -Kind $kind`<br>`         Set-RibbonEntry -ZipArchive $zip -Kind $kind -Content $content -ContentType $ct.ContentType -RelationshipType $ct.RelationshipType`<br>`       } Else { ログのみ記録 }`<br>`     } Finally { $zip.Dispose() }`<br>`     $rezip = [System.IO.Compression.ZipFile]::Open($WorkbookPath, 'Read')`<br>`     Try { $verifyEntry = Get-RibbonEntry -ZipArchive $rezip; アサート的にFound14/Found07を確認しWARNのみ（失敗を終了コードには反映しない） }`<br>`     Finally { $rezip.Dispose() }`<br>`   } Finally { Target Mutex解放 }`<br>`3. ログ出力・Resolve-FinalExitCode` |
| 主要エラーコード | 31（**注記**：要件定義書2.2.4節手順5の除去処理により通常は31が発生しない設計へ改善済みだが、`src/ribbon/`側に`customUI.xml`と`customUI14.xml`が同時配置された不正状態の事前検知は`SourceFile`パラメータが単一ファイルパスであるため呼び出し元スクリプトの責務となる。本関数はこの事前検証を`5.4節本書新規注記`として呼び出し元ドキュメント（利用者向けREADME等）で明示することを推奨する）, 41, 60, 61, 99 |
| **v1.1.0是正注記** | 上記処理疑似コードの`Test-XmlWellFormed`呼び出し位置は、v1.0.0では`Remove-ObsoleteRibbonEntry`実行および`$zip`のUpdateモードOpenより後段（ZIP更新操作の内側）にあり、検証失敗時の`Copy-Item`によるバックアップ復元が`$zip`（未Dispose・ファイルをロック中の可能性があるZipArchiveハンドル）と同一ファイルパスに対して競合する設計上の欠陥があった。本版でXML読み込み・検証をZIPオープン前へ前倒しし、この欠陥を解消した（付録G-2 No.2参照）。 |

### 5.5 `Test-MessageSheet`

| 項目 | 内容 |
|---|---|
| シグネチャ | `function Test-MessageSheet { [CmdletBinding()] param([Parameter(Mandatory)][string]$WorkbookPath) }`（ShouldProcess非対応：読み取り専用） |
| 戻り値 | `[PSCustomObject] @{ ExitCode=[int]; Errors=[string[]] }` |
| 処理疑似コード | `0. Invoke-LogRetentionSweep`（**v1.1.0追加・付録G-2 No.5**）<br>`1. Target Mutex取得（失敗時61）`<br>`2. Try {`<br>`     If Test-VbaSrcPorterFileLock -Access ReadOnly Then $errorRecords.Add(60); return`<br>`     Excel自動化Mutex取得（失敗時61）`<br>`     $ownedPid = $null`（v1.1.0是正・付録G-2 No.4と同様の明示初期化）<br>`     Try {`<br>`       $pidBefore = Get-ExcelProcessIdSnapshot`<br>`       $excelSession = New-ExcelComSession`<br>`       $pidAfter = Get-ExcelProcessIdSnapshot`（**v1.1.0是正・付録G-2 No.3**：`Workbooks.Open`より前に取得。理由は5.1節と同一）<br>`       $ownedResult = Resolve-OwnedExcelProcessId -Before $pidBefore -After $pidAfter`<br>`       If $ownedResult.IsAmbiguous Then $errorRecords.Add(99); return`<br>`       $ownedPid = $ownedResult.OwnedPid`<br>`       $workbook = $excelSession.Excel.Workbooks.Open($WorkbookPath, $false, $true)`（失敗時は例外送出、呼び出し元catchで71を記録）<br>`       $sheet = $workbook.Worksheets \| Where-Object { $_.Name -eq 'MessageSheet' }`<br>`       If $sheet -eq $null Then 51で終了`<br>`       $data = $sheet.UsedRange.Value2`（2次元配列。7.5節参照）<br>`       A列全行を正規表現 ^MSG-\d{4}$ で検証 → 不一致行を列挙、1件でもあれば52`<br>`       A列重複検査 → 重複があれば53`<br>`       B列空欄検査 → 該当あれば54`<br>`       B列255文字超過検査 → 該当あれば55`<br>`       上記いずれも非該当ならExitCode=0`<br>`     } Finally { COM解放7手順・Excel自動化Mutex解放 }`<br>`   } Finally { Target Mutex解放 }`<br>`3. 全ErrorRecordsをログ出力`<br>`4. return @{ExitCode=(Resolve-FinalExitCode); Errors=(該当行番号等をテキスト化した配列)}` |
| 主要エラーコード | 51, 52, 53, 54, 55（要件定義書4.1節記載分）。基本設計書3.2節付録E指摘5の解釈に基づき、`60, 61`に加え`70, 71, 99`もCOM使用に伴い技術的に発生し得るためエラーレコード機構上は捕捉対象とするが、要件定義書4.1節の表自体は`70/71/99`を主要エラーコード欄に含めていない（未解決事項として基本設計書3.2節末尾に記載済み）。本書はこの解釈をそのまま踏襲し、実装上は`70/71/99`もエラーレコードへ記録可能な設計としつつ、要件定義書側表記の修正は本書のスコープ外とする |

---

## 6. VBA側 詳細設計

### 6.1 `IMessageRepository.cls`

| メンバ | シグネチャ | 実装 |
|---|---|---|
| インターフェースメソッド1 | `Public Function GetMessage(ByVal MessageId As String) As String` | 本体なし（インターフェース宣言のみ） |
| インターフェースメソッド2 | `Public Sub ClearCache()` | 本体なし |

配置：`src/interfaces/IMessageRepository.cls`。`Attribute VB_PredeclaredId`は付与しない（インターフェースはインスタンス化されないため不要）。

### 6.2 `IErrorLogger.cls`

| メンバ | シグネチャ |
|---|---|
| インターフェースメソッド | `Public Sub LogError(ByVal Source As String, ByVal ErrNumber As Long, ByVal ErrDescription As String)` |

配置：`src/interfaces/IErrorLogger.cls`。

### 6.3 `clsMessageRepository.cls`

**属性**：`Implements IMessageRepository`、`Attribute VB_PredeclaredId = True`

**プライベート変数**

| 変数名 | 型 | 内容 |
|---|---|---|
| `m_Cache` | `Object`（`Scripting.Dictionary`後期バインディング） | MessageID→MessageTextのキャッシュ |
| `m_Initialized` | `Boolean` | 初回読み込み済みフラグ |

**`IMessageRepository_GetMessage` 処理疑似コード**

```markdown
1. If m_Initialized = False Then
     On Error GoTo ErrHandler
     Set m_Cache = CreateObject("Scripting.Dictionary")
     Dim ws As Worksheet: Set ws = ThisWorkbook.Worksheets("MessageSheet")
     Dim data As Variant: data = ws.UsedRange.Value2   ' セル単位ループ禁止・一括取得
     Dim i As Long
     For i = 2 To UBound(data, 1)                      ' 2行目（ヘッダの次）から
         If Len(data(i, 1)) > 0 Then
             m_Cache(CStr(data(i, 1))) = CStr(data(i, 2))
         End If
     Next i
     m_Initialized = True
2. If m_Cache.Exists(MessageId) Then
     IMessageRepository_GetMessage = m_Cache(MessageId)
   Else
     IMessageRepository_GetMessage = "[UNDEFINED:" & MessageId & "]"
   End If
   Exit Function
ErrHandler:
   clsErrorLogger.LogError "clsMessageRepository.GetMessage", Err.Number, Err.Description
   Err.Raise Err.Number, , Err.Description   ' 再送出（局所MsgBox捕捉を行わない）
```

**`IMessageRepository_ClearCache` 処理疑似コード**

```markdown
1. Set m_Cache = Nothing
2. m_Initialized = False
```

設計注記：`m_Cache`・`m_Initialized`はいずれもクラスモジュール内`Private`であり、既定インスタンス（`PredeclaredId`）を通じて`clsMessageRepository.GetMessage(...)`という呼び出しのみを外部公開する。この属性行がExport/Importパイプラインを介し`.cls`ファイル先頭に維持されることをCT-07で検証する（8.6節・本書10.4節）。

### 6.4 `clsErrorLogger.cls`

**属性**：`Implements IErrorLogger`、`Attribute VB_PredeclaredId = True`

**`IErrorLogger_LogError` 処理疑似コード**

```markdown
1. Dim ws As Worksheet
2. If シート"__ErrorLog"が存在しない場合、非表示シートとして新規作成しヘッダ行(timestamp, source, errNumber, errDescription)を1行目に設定
3. Set ws = ThisWorkbook.Worksheets("__ErrorLog")
4. Dim nextRow As Long: nextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
5. ws.Cells(nextRow, 1).Value = Format(Now, "yyyy-mm-ddThh:mm:ss")
   ws.Cells(nextRow, 2).Value = Source
   ws.Cells(nextRow, 3).Value = ErrNumber
   ws.Cells(nextRow, 4).Value = ErrDescription
6. Call RotateIfExceeds10000(ws)
```

**`RotateIfExceeds10000`（Private）処理疑似コード**

```markdown
1. Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
2. If lastRow < 10000 + 1 Then Exit Sub    ' ヘッダ含め10,000行未到達
3. Dim archivePath As String
   archivePath = ThisWorkbook.Path & Application.PathSeparator & "logs" & Application.PathSeparator & _
                 "errorlog_archive_" & Format(Now, "yyyymmdd_hhmmss") & ".ndjson"
   ' v1.1.0是正（付録G-2 No.6）：VBAのカレントディレクトリはExcel起動経路に依存し不定であるため、
   ' 相対パス"logs/..."では出力先が安定しない。ThisWorkbook.Path基準の絶対パスに固定する。
   ' logsフォルダが存在しない場合は事前にMkDir相当の存在確認・作成を行う（Dir()関数での存在チェック後、
   ' 存在しなければMkDirを実行してからファイル書き込みを行う）
4. 2行目〜1001行目（最古1,000行）をNDJSON形式（timestamp/source/errNumber/errDescriptionの4項目）へ変換しarchivePathへ書き出す
5. ws.Rows("2:1001").Delete                 ' 削除・詰め直し
```

設計注記：判定は`lastRow`の実カウントに基づく（G4準拠、経過日数推定は用いない）。本処理はVBA側`clsErrorLogger`が自己完結して実行し、PowerShell側からの追加操作は不要（要件定義書2.3.3(c)、CT-08）。

### 6.5 `modMessageAccessor.bas`

```vb
Public Function GetMessage(ByVal MessageId As String) As String
    GetMessage = clsMessageRepository.GetMessage(MessageId)   ' 完全委譲・ロジック二重実装禁止
End Function

Public Sub ClearMessageCache()
    clsMessageRepository.ClearCache()
End Sub
```

配置：`src/modules/modMessageAccessor.bas`（標準モジュール、Type=1として通常のExport/Import対象。8.4節是正済み）。

### 6.6 `modController.bas`

```vb
Public Sub エントリーポイント処理()
    On Error GoTo FinalHandler
    ' アプリケーション全体の処理呼び出し
    Exit Sub
FinalHandler:
    clsErrorLogger.LogError "modController", Err.Number, Err.Description
    MsgBox "エラーが発生しました: " & Err.Description   ' ユーザー向け通知の唯一の実施箇所
End Sub
```

配置：`src/modules/modController.bas`。`clsErrorLogger`からバブルアップした`Err.Raise`の最終捕捉点として、ユーザー向け`MsgBox`通知はこのプロシージャのみが行う（要件定義書2.3.3(c)「全モジュール・クラスは個別に`MsgBox`でエラー捕捉せず」の遵守点）。

---

## 7. データ構造 詳細設計

### 7.1 既存コンポーネント辞書

`Get-ExistingVbaComponentMap`が返す構造。`System.Collections.Generic.Dictionary[string,int]`。キーは`Name.ToUpperInvariant()`、値は`vbext_ComponentType`値（1/2/3/100）。

### 7.2 `meta.json` スキーマ

| フィールド | 型 | 内容 |
|---|---|---|
| `contentType` | string | 例：`"application/xml"` |
| `relationshipType` | string | 例：`"http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"`（customUI14.xml時）／`"http://schemas.microsoft.com/office/2006/relationships/ui/extensibility"`（customUI.xml時） |

保存先：`src/ribbon/<ファイル名>.meta.json`（例：`customUI14.xml.meta.json`）。生成主体：`Export-RibbonXml`のみ。読み取り専用消費：`Import-RibbonXml`。

### 7.3 NDJSONログレコード（PowerShell側）

| フィールド | 型 | 内容 |
|---|---|---|
| `timestamp` | string (ISO8601, `.ToString('o')`) | 発生日時 |
| `errorCode` | int | 要件定義書3.7節の値 |
| `targetPath` | string | 対象ファイル・コンポーネントのパス |
| `stackTrace` | string | スタックトレースまたは文脈情報 |

保存先：`logs/<スクリプト名>_<yyyyMMdd>.log`（UTF-8、BOMなし、日次分割）。

### 7.4 NDJSONログレコード（VBA側）

| フィールド | 型 | 内容 |
|---|---|---|
| `timestamp` | string | 発生日時 |
| `source` | string | 呼び出し元プロシージャ名 |
| `errNumber` | long | `Err.Number` |
| `errDescription` | string | `Err.Description` |

保存先：`__ErrorLog`シート（稼働中）、`logs/errorlog_archive_<yyyyMMdd_HHmmss>.ndjson`（ローテーション退避先）。項目名はPowerShell側と意図的に非対称（`errorCode`⇔`errNumber`等）だが、両ログを横断解析する際の対応関係は本表と7.3節を突き合わせることで一意に確定できる。

### 7.5 `MessageSheet` 読み取り構造（`Range.Value2`）

`ws.UsedRange.Value2`は1始まりの2次元`Variant`配列（`data(行, 列)`）として返る。`data(1,1)`〜`data(1,3)`がヘッダー行、`data(2,1)`以降がデータ行。列インデックス：1=MessageID、2=MessageText、3=Description。VBA側（`clsMessageRepository`）・PowerShell側（`Test-MessageSheet`のCOM経由読み取り）のいずれも本構造を前提とする。

### 7.6 `config/settings.json`（範囲外の明示）

要件定義書1.3節はディレクトリ構成表に`config/settings.json`（「対象ブックパス、除外モジュールリスト等」）を記載しているが、要件定義書4.1節の5公開関数のI/Fはいずれも`-WorkbookPath`等の値を呼び出し元から直接パラメータとして受け取る設計であり、いずれの公開関数のアルゴリズムからも`settings.json`を読み込む手順は存在しない。基本設計書もスキーマを定義していない。

**本書の判断**：`settings.json`は本バージョン（v1.0.0）の5公開関数のいずれからも参照されない設定ファイルであり、スキーマ定義・読み込み処理の詳細設計は本書のスコープ外とする。将来的に呼び出し元スクリプト（本モジュールの利用者側）が独自に`settings.json`を読み込み、その内容を`-WorkbookPath`等のパラメータへ変換して5公開関数を呼び出す運用は妨げないが、これは本モジュール自体の設計対象ではない。要件定義書側でこの位置づけを明確化する要否は、要件定義書起点の確認事項として記録する（基本設計書3.2節付録E指摘5と同種の「上位文書起点の未解決事項」として扱う）。

---

## 8. 終了コード集約 詳細設計

### 8.1 優先順位テーブルの実装

3.1節で確定した`$script:ExitCodePriority`配列をそのまま実装の単一情報源とする。優先順位表（要件定義書3.6節）・基本設計書7.2節との対応は以下のとおり一致する。

| 配列インデックス | コード | 意味 |
|---|---|---|
| 0 | 10 | AccessVBOM未許可 |
| 1 | 20 | 実行ポリシーRestricted |
| 2 | 61 | 多重実行検知 |
| 3 | 60 | ファイルロック中 |
| 4 | 70 | Excel起動失敗 |
| 5 | 71 | ワークブックOpen失敗 |
| 6 | 31 | customUI二重存在 |
| 7 | 41 | XMLパース不正 |
| 8 | 32 | 型不一致コンフリクト |
| 9 | 33 | .frx不在スキップ |
| 10 | 34 | OleObjectBlob不一致スキップ |
| 11〜15 | 51〜55 | メッセージ検証系 |
| 16 | 99 | 汎用未分類 |
| 17 | 0 | 正常 |

**v1.1.0新規注記（付録G-2 No.7）**：上表のうちコード`20`（実行ポリシーRestricted）のみ、他の16コードと終了コードの伝播経路が構造的に異なる。`20`は2.2節`VBA-SrcPorter.psm1`の`Import-Module`実行時点でスクリプト実行を中断する例外として送出され、いずれのPublic関数も呼び出される前に確定するため、本節が前提とする「Public関数内で`$errorRecords`へ蓄積し`Resolve-FinalExitCode`へ渡す」というパイプラインを一度も通過しない。したがって`20`が他コード（例：`10`や`60`）と同一の`$DetectedCodes`集合内で競合する場面は実運用では発生しない。`$script:ExitCodePriority`配列に`20`を含めているのは、呼び出し元ラッパースクリプトが`Import-Module`の例外を捕捉し`Resolve-FinalExitCode`へ`@(20)`単独で渡す運用（例：`try { Import-Module ... } catch { exit (Resolve-FinalExitCode -DetectedCodes @(20)) }`）を許容するための一貫性維持目的であり、優先順位判定ロジック上の実挙動に影響するものではない。

### 8.2 `Resolve-FinalExitCode` 呼び出しタイミング一覧

| Public関数 | 呼び出しタイミング | 想定される`$DetectedCodes`の例 |
|---|---|---|
| `Export-VbaProject` | `finally`ブロック外側、ログ出力直後 | `@()`（正常）／`@(10)`／`@(60)`／`@(99)` |
| `Import-VbaProject` | 同上 | `@(33,34)`→`33`が返る（T-23） |
| `Export-RibbonXml` | 同上 | `@()`／`@(60)`／`@(61)` |
| `Import-RibbonXml` | 同上 | `@(41)`／`@(31)` |
| `Test-MessageSheet` | 同上 | `@(53)`／`@(54,55)`→`54`が返る（54が55より優先） |

---

## 9. ロギング・バックアップ同時実行安全性 詳細設計

### 9.1 NDJSON追記の排他制御（CT-04対応・本書新規確定）

**課題**：要件定義書3.3節4項はNDJSON形式（1行1JSON）を規定するが、複数プロセスが同一日次ログファイルへ同時に`AppendAllText`を実行した場合、OSのファイル書き込みバッファリングの挙動次第では行の途中切断・複数プロセスの出力混在が理論上発生し得る（CT-04が検証対象とする事象）。基本設計書6.4節・要件定義書3.3節はこの排他機構を明記していない。

**設計**：`Write-VbaSrcPorterLog`は追記処理（ファイルOpen〜書き込み〜Close相当の`AppendAllText`呼び出し）を、ログファイル単位（スクリプト名＋日付単位）の専用Mutex `Global\VBASrcPorter_LogWrite_<ScriptName>_<yyyyMMdd>` で保護する（4.5節参照）。これはTarget Mutex（対象Excelファイル単位）とは独立した別系統のMutexであり、異なる対象ファイルを操作する複数プロセスが同一日次ログへ書き込む場合（例：`Export-VbaProject`と`Test-MessageSheet`が別ファイルに対し同時実行され、いずれも当日の同名スクリプトログへ出力するケース）にも排他が機能する設計とする。

**Target Mutexとの関係**：LogWrite Mutexの取得・解放はログ1行の書き込みという極めて短時間の区間に限定し、Target Mutexの保持区間全体を巻き込まない。これにより「ログ出力のための排他制御」が「対象ファイル操作全体の排他制御（Target Mutex）」の律速要因とならない設計とする。

### 9.2 世代管理FIFO実装上の注意

`Invoke-BackupRetentionSweep`（4.5節）はバックアップ生成直後に毎回呼び出す設計とし、要件定義書3.3節4項「新規バックアップ生成により件数が51件目に達した時点で最古1件を削除」という記述を、実装上は「バックアップ生成のたびに実件数を再計算し上限超過分を削除する」という等価な冪等処理として実現する。この冪等な実装により、何らかの理由で世代数上限チェックが1回スキップされた場合でも次回実行時に自動的に是正される（決定論性G4に沿った自己修復設計）。

---

## 10. テスト詳細設計（Pester）

### 10.1 テストファイル構成

| ファイル | 対象 |
|---|---|
| `tests/Unit/LockManager.Tests.ps1` | `Get-VbaSrcPorterMutexName`（純粋関数） |
| `tests/Unit/ComHelper.Tests.ps1` | `Resolve-OwnedExcelProcessId`（純粋関数） |
| `tests/Unit/VbaSyncCore.Tests.ps1` | `Resolve-ComponentConflict`, `Test-OleObjectBlobReference`（純粋関数） |
| `tests/Unit/ZipXmlHelper.Tests.ps1` | `Resolve-RibbonContentType`, `Test-XmlWellFormed`（純粋関数） |
| `tests/Unit/ExitCodeResolver.Tests.ps1` | `Resolve-FinalExitCode`（純粋関数） |
| `tests/Integration/*.Tests.ps1` | T-01〜T-31（実Excel環境必須、`-Tag 'RequiresExcel'`） |
| `tests/CharacterizationTests/*.Tests.ps1` | CT-01〜CT-08（実Excel環境必須） |

**本書新規確定事項**：Excel COM（`New-Object -ComObject Excel.Application`）はPester標準の`Mock`機構による差し替えが技術的に困難（COMオブジェクトはCLR型ではなくRCWであり、`Mock`が前提とするPowerShell関数呼び出しの差し替えとは層が異なる）。そのため、本設計では5.1〜5.4節で列挙した「純粋関数」（副作用を持たない関数）を明確に分離し、これらのみを高速なユニットテスト（`-Tag`なし、CI標準実行対象）とする。要件定義書のT-01〜T-31・CT-01〜CT-08はExcel実インスタンスを要する統合テストとして`RequiresExcel`タグを付与し、CI環境の制約に応じて選択実行できる構成とする。

### 10.2 ユニットテスト（純粋関数）記述例

```powershell
Describe 'Get-VbaSrcPorterMutexName' {
    It 'パス表記の大文字小文字差異があっても同一Mutex名を返す（T-31相当）' {
        $name1 = Get-VbaSrcPorterMutexName -Path 'C:\Data\a.xlsm' -Kind Target
        $name2 = Get-VbaSrcPorterMutexName -Path 'c:\data\A.XLSM' -Kind Target
        $name1 | Should -Be $name2
    }
}

Describe 'Resolve-FinalExitCode' {
    It '33と34が同時検出された場合33を返す（T-23相当）' {
        Resolve-FinalExitCode -DetectedCodes @(34, 33) | Should -Be 33
    }
    It '空集合の場合0を返す' {
        Resolve-FinalExitCode -DetectedCodes @() | Should -Be 0
    }
}

Describe 'Resolve-ComponentConflict' {
    It '既存Type=100・同名の場合InjectCodeを返す' {
        $map = New-Object 'System.Collections.Generic.Dictionary[string,int]'
        $map['THISWORKBOOK'] = 100
        Resolve-ComponentConflict -ExistingMap $map -ComponentName 'ThisWorkbook' -TargetExtension '.bas' |
            Should -Be 'InjectCode'
    }
    It '既存Type不一致の場合TypeMismatchを返す（T-04相当）' {
        $map = New-Object 'System.Collections.Generic.Dictionary[string,int]'
        $map['MODA'] = 2
        Resolve-ComponentConflict -ExistingMap $map -ComponentName 'ModA' -TargetExtension '.bas' |
            Should -Be 'TypeMismatch'
    }
}
```

### 10.3 統合テスト（`RequiresExcel`）構成方針

| Describeブロック | 対応テストケース |
|---|---|
| `Export-VbaProject 正常系/異常系` | T-01, T-03, T-06, T-25, T-27 |
| `Import-VbaProject 正常系/異常系` | T-02, T-04, T-05, T-17 |
| `Export-RibbonXml/Import-RibbonXml` | T-07〜T-10, T-22, T-28 |
| `Test-MessageSheet` | T-11〜T-14 |
| `排他制御` | T-15, T-20, T-30, T-31 |
| `非機能` | T-16, T-18, T-19, T-21, T-26, T-29 |
| `終了コード集約` | T-23（純粋関数ユニットテストと重複実施し、統合シナリオとしても検証） |

各`It`ブロックは要件定義書4.2節の「前提条件」列をセットアップ（`BeforeEach`でテスト用`.xlsm`を複製・加工）、「実行操作」列を呼び出し対象、「期待結果」「期待される副作用の検証項目」列を`Should`アサーションとして1:1変換する。原文の前提条件・期待結果は要件定義書を正とし、本書での重複転記は行わない（基本設計書10.2節の方針を継承）。

### 10.4 特性テスト（CT-01〜CT-08）実装方針

`tests/CharacterizationTests/`配下は、VBA側`clsMessageRepository`導入前後の入出力一致を検証するため、テスト対象ブックに「旧実装（標準モジュールレベル`Dictionary`版）」「新実装（`clsMessageRepository`版）」の両方を一時的に共存させ、同一`MessageId`集合に対する戻り値を比較する構成とする（要件定義書T-24のセットアップに準拠）。CT-07（`Attribute VB_PredeclaredId = True`の往復保持）は、Export後の`.cls`ファイル先頭数行を`Get-Content -TotalCount 5`等でテキスト検証する軽量な手法とし、Excel COM経由の呼び出し確認と組み合わせる。

---

## 11. 残存リスクの引き継ぎ

要件定義書付録C・基本設計書11章の3件は本書でも変更なく据え置く。加えて、本書で新規に識別した実装レベルの留意事項を以下に追加する。

4. **LogWrite Mutexの粒度**（9.1節、本書新規識別）：ログ排他はスクリプト名＋日付単位のMutexで保護するが、同一日に多数のPublic関数呼び出しが高頻度に発生する運用では、この単一Mutexがログ書き込みのボトルネックとなる可能性がある。ログ1行あたりの書き込みは数ミリ秒オーダーであり通常運用下では実用上の影響は限定的と判断し、追加の分散排他機構（ファイル分割等）は本版では導入しない。

5. **`Import-RibbonXml`の`src/ribbon/`側二重配置事前検知**（5.4節）：`Import-RibbonXml`は`-SourceFile`パラメータで単一ファイルを受け取る設計のため、`src/ribbon/`配下に`customUI.xml`と`customUI14.xml`が同時配置された状態（要件定義書1.4節が定める不変条件違反）を関数内部だけでは機械的に検知できない。呼び出し元が`-SourceFile`を決定する前段で`src/ribbon/`配下を確認する運用手順（またはラッパースクリプト側での事前チェック）が別途必要になる。本版のスコープでは公開関数のI/Fを変更しない（要件定義書4.1節のシグネチャを正とする）ため、この運用上の注意点を残存事項として記録する。

6. **`Global\`Mutexプレフィックスの権限依存性**（4.1節、v1.1.0外部レビューで新規識別）：`LockManager.ps1`が生成する全Mutex（Target／ExcelAutomation／LogWrite）は`Global\`名前空間を使用する（異なるログオン세션間・RDS環境での排他を成立させるため必須）。`Global\`名前空間でのカーネルオブジェクト生成には既定でWindowsの`SeCreateGlobalPrivilege`（「グローバルオブジェクトの作成」特権）を要し、多くの通常利用環境では対話ログオンユーザーに暗黙付与されるが、GPOでこの特権を管理者のみへ制限する企業ポリシーが適用された端末では、`New-Object System.Threading.Mutex(...)`自体が`UnauthorizedAccessException`を送出する可能性がある。`Enter-VbaSrcPorterLock`（4.1節）はこの例外を明示的には捕捉しないため、発生時はPublic関数側の包括`catch`により終了コード`99`（未分類）として記録される。本版では「管理者権限不要」という要件定義書1.1節の制約と両立する形での`Local\`名前空間へのフォールバック等は導入せず、上記環境依存性を残存リスクとして記録するに留める。

7. **`Test-AccessVbomEnabled`（4.2節）のバージョン判定手段の限定**：要件定義書3.2節1項はExcelバージョン取得手段としてレジストリ（Click-to-Run）とCOM経由（`$excel.Version`）の2通りを許容しているが、本関数はExcel COMセッション生成前（Target Mutex取得よりも前段）に呼び出される設計上の制約から、COM経由の取得を行えない。MSI版Excel等でClick-to-Runレジストリキーが存在せず、かつ`HKCU:\Software\Microsoft\Office\<version>\Excel\Security`が複数バージョン分併存するような非典型的な環境では、本関数のレジストリ列挙ロジック（最大バージョン番号を採用）が実際に使用中のExcelバージョンと一致しない可能性が理論上残る。本版では実害が限定的（対象PC上のExcelインストールは通常単一バージョンである前提、要件定義書1.1節）と判断し、追加のCOMフォールバックは導入しない。

8. **`Test-MessageSheet`のエラーコード表と実装上の捕捉範囲の不一致**（付録Hで従来から継続する既知の未解決事項）：5.5節注記のとおり、要件定義書4.1節の表は`Test-MessageSheet`の主要エラーコードを`51〜55`のみとしているが、実装（Excel COM使用）は`60/61/70/71/99`も技術的に発生しうる。本書はこの解釈の相違を要件定義書起点の未解決事項として踏襲するのみで是正権限を持たない（1.1節）。

---

## 12. 付録：トレーサビリティマトリクス（要件定義書 ⇔ 基本設計書 ⇔ 本書）

| 要件定義書節 | 基本設計書章 | 本書節 |
|---|---|---|
| 1.1 前提環境 | 2.2, 9.2 | 2.1, 2.2 |
| 1.2 モジュール構成・手順5（ShouldProcess） | 2.2, 2.3, 2.5 | 2.1, 2.2, 5.1〜5.4 |
| 1.3 ディレクトリ構成 | 2.4 | 2章 |
| 1.4 エクスポート出力形式仕様 | 5.1.5 | 4.3（Export-VbaComponents等）, 3.2 |
| 2.1.1〜2.1.6 VBAソースコード同期 | 5.1 | 4.3, 5.1, 5.2 |
| 2.2.1〜2.2.4 リボンXML同期 | 5.2 | 4.4, 5.3, 5.4 |
| 2.3.1〜2.3.3 メッセージ管理シート | 5.3, 6.1, 8章 | 5.5, 6章, 7.5 |
| 3.1 COMプロセス解放 | 4.3 | 4.2 |
| 3.2 セキュリティ設定チェック | 9.1 | 4.2（`Test-AccessVbomEnabled`）, 5.1, 5.2 |
| 3.3 バックアップ・ロールバック | 6.5, 6.4 | 4.3, 4.5, 9.2 |
| 3.4 ファイルロック検知 | 4.1, 4.2 | 4.1（Test-VbaSrcPorterFileLock） |
| 3.5 多重実行防止 | 4.2 | 4.1（LockManager全関数） |
| 3.6 終了コード集約規則 | 7.2 | 8章 |
| 3.7 エラーコード一覧 | 7.1 | 3.1, 8.1 |
| 4.1 関数I/O仕様 | 3章 | 5章 |
| 4.2 テストケース検証マトリクス | 10章 | 10章 |
| 付録C（残存リスク） | 11章 | 11章 |

---

## 付録G-1：敵対的レビュー指摘事項と是正内容（v1.0.0初版ドラフト内レビュー）

| No. | 深刻度 | 指摘内容 | 是正内容 |
|---|---|---|---|
| 1 | 重大 | 一次ドラフトはNDJSONログの複数プロセス同時追記に対する排他機構（CT-04が要求する非破壊性）を未定義のまま「1行1JSON形式で記録する」とのみ記述しており、実装者がCT-04を満たす方式を独自判断せざるを得ない状態だった。 | 9.1節を新設し、`Global\VBASrcPorter_LogWrite_<ScriptName>_<yyyyMMdd>`という専用Mutexによる追記直列化を確定した。Target Mutexとは独立系統とし、ログ書き込みが対象ファイル操作全体の排他区間を巻き込まない設計とした。 |
| 2 | 重大 | 基本設計書4.3節の`Get-OwnedExcelProcessId -Phase Before/After`という単一関数名を字面通りPrivate関数として設計すると、`-Phase After`呼び出し時に`-Phase Before`時点のPID集合をどう受け渡すか（グローバル変数か、パラメータか）が未確定のまま実装者に委ねられ、決定論性（G4）の実装保証が本書レベルでは検証不能だった。 | `Get-ExcelProcessIdSnapshot`（スナップショット取得）と`Resolve-OwnedExcelProcessId -Before -After`（純粋な差分解決）に分離し、状態受け渡しをPublic関数側のローカル変数（`$pidBefore`/`$pidAfter`）で明示的に行う設計へ確定した（4.2節）。 |
| 3 | 重大 | `Import-VbaComponents`（VbaSyncCore.ps1）が`-WhatIf`分岐（2.5節・T-27）を実装するには`$PSCmdlet.ShouldProcess`を呼ぶ必要があるが、Private関数は`[CmdletBinding()]`のPSCmdletコンテキストを持たない設計上の矛盾があった。 | `-ShouldProcessCallback [scriptblock]`パラメータとしてPublic関数側から`$PSCmdlet.ShouldProcess`をラップしたスクリプトブロックを注入する設計へ変更した（4.3節）。これによりPrivate層がPSCmdletに直接依存せず、単体テスト時のモックも容易になる。 |
| 4 | 中 | 一次ドラフトはLockManager・ComHelper等がAbandoned Mutex検知時・強制終了時にログ出力する主体を明記しておらず、各Public関数が重複してログ出力コードを持つ設計になりかねなかった。 | 3.4節「Private層内部依存グラフ」を新設し、LockManager/ComHelper/VbaSyncCore/ZipXmlHelperがLogger.ps1へ一方向依存する設計を確定し、DRY原則を満たした。 |
| 5 | 中 | `.psd1`確定値表（2.1節）に`VariablesToExport`が欠落しており、要件定義書1.2節「ワイルドカード`'*'`指定は禁止」の趣旨がFunctionsToExport以外の項目（CmdletsToExport/AliasesToExport/VariablesToExport）すべてに及ぶことが明示されていなかった。 | 2.1節へ`VariablesToExport=@()`を追加した。 |
| 6 | 中 | エラーレコードの収集構造（NDJSON記録と終了コード集約の両方の入力）が各Public関数で個別に設計される前提のまま各節を書き進めており、記録漏れ・二重管理のリスクが構造的に残っていた。 | 3.3節「エラーレコード共通構造」を新設し、全Public関数が単一の`$errorRecords`リストを通じて記録・集約の両方を行う設計へ統一した。 |
| 7 | 中 | `config/settings.json`について、上位文書（要件定義書・基本設計書）がスキーマを未定義のまま一次ドラフトも沈黙しており、実装者が独自にスキーマを創作してしまうリスク（上位文書の権限を超えた仕様追加）があった。 | 7.6節を新設し、5公開関数のいずれからも参照されない設計上の位置づけを明示し、本書のスコープ外である理由を明記した。 |
| 8 | 軽微 | `Resolve-ComponentConflict`等の「純粋関数」がPester単体テストの主要対象となる設計上の利点が、10章のテスト方針記述に反映されていなかった（要件定義書・基本設計書はいずれもExcel COM統合テストのみを前提とした記述だった）。 | 10.1節に「純粋関数と統合テストの分離」方針を新設し、CI高速実行対象と`RequiresExcel`タグ付き統合テストを明確に区分した。10.2節に純粋関数の具体的なPester記述例を追加した。 |
| 9 | 軽微 | `Import-RibbonXml`が単一ファイルパスを受け取るI/F（要件定義書4.1節）のまま、`src/ribbon/`側の二重配置検知（1.4節不変条件）をどこが担うかが一次ドラフトで曖昧だった。 | 11章「残存リスクの引き継ぎ」へ項目5として追加し、公開関数I/Fを変更しないスコープの中での運用上の注意点として明記した。 |

## 付録G-2：敵対的レビュー指摘事項と是正内容（v1.1.0・第三者外部レビュー）

v1.0.0は付録G-1の内部レビューを経て自己評価97/100で確定していたが、これは執筆主体自身によるレビューであり、独立した第三者視点での検証を経たものではなかった。今回、要件定義書v1.0.0（本書が参照する要件定義書v2.1.0の前身版。LockManager等v1.1.0以降の追加要素は未反映）を突き合わせ資料としつつ、本書の記述のみで実装可能かという観点から独立した敵対的レビューを実施し、以下10件を検出・是正した。

| No. | 深刻度 | 指摘内容 | 是正内容 |
|---|---|---|---|
| 1 | 重大 | 5.1節・5.2節の疑似コードは「AccessVBOM確認（9.1節手順）」を手順1として参照しているが、本書の9.1節は「NDJSON追記の排他制御」であり、AccessVBOM確認とは無関係の節である。かつ、AccessVBOM確認処理を実装するPrivate関数は4章のいずれのファイル（LockManager/ComHelper/VbaSyncCore/ZipXmlHelper/Logger/ExitCodeResolver）にも定義されておらず、「実装者が本書のみを見てコードを書き起こせる粒度」（1.1節）という本書の目的そのものに反する欠落だった。要件定義書3.2節が要求する登録レジストリ参照・バージョン判定・安全側判定のロジックが本書のどこにも実体化されていなかった。 | 4.2節`ComHelper.ps1`の先頭に`Test-AccessVbomEnabled`を新設し、レジストリ（Click-to-Run優先、MSI版は`HKCU:\Software\Microsoft\Office`配下の列挙にフォールバック）からのバージョン判定・`AccessVBOM`値取得・安全側`$false`判定の疑似コードを確定した。本関数はExcel COMセッション生成前に呼び出される制約上、COM経由（`$excel.Version`）のバージョン取得を用いない設計とした。5.1節・5.2節の参照を`4.2節 Test-AccessVbomEnabled`へ修正し、12章トレーサビリティマトリクスにも反映した。 |
| 2 | 重大 | 5.4節`Import-RibbonXml`の疑似コードは、XML妥当性検証（`Test-XmlWellFormed`）を`Remove-ObsoleteRibbonEntry`の実行および`$zip`（`ZipArchive`、Updateモード）のOpenより後段に配置していた。検証失敗（コード41）時のバックアップ復元は`Copy-Item $backupPath $WorkbookPath -Force`によって行われるが、この時点で`$zip`はまだ`Dispose()`されておらず対象ファイルへのFileStreamハンドルを保持中であるため、①`Copy-Item`自体が共有違反（`IOException`）で失敗する、②仮に成立しても後続の`Finally`ブロックで`$zip.Dispose()`が実行された際に、ZipArchiveが内部バッファに保持していた変更（Update系操作の遅延書き込み）が復元直後のファイルへ上書きされ、復元が無効化・二次破損する、のいずれかが生じうる設計上の欠陥だった。T-23相当ではなくT-09（「原本ブックが編集前と同一ハッシュであること」）の期待結果を構造的に満たせない可能性があった。 | XMLの読み込み・妥当性検証（`Get-Content`・`Test-XmlWellFormed`）を、ZIPを`Update`モードでOpenする**前**に前倒しする設計へ変更した。検証に失敗した場合はZIPを一切Openしないため、原本ファイルは物理的に未変更のまま処理を終了でき、バックアップ復元処理自体が不要になった（コード41のケースで復元コードパスを削除）。これによりZipArchiveオープン中の排他違反・二次破損リスクを構造的に排除した。 |
| 3 | 重大 | 5.1節（`Export-VbaProject`）・5.2節（`Import-VbaProject`）・5.5節（`Test-MessageSheet`）はいずれも、PIDスナップショット差分（`$pidBefore`/`$pidAfter`→`Resolve-OwnedExcelProcessId`）を`Workbooks.Open()`の**後**に取得する順序だった。`Workbooks.Open()`が失敗し例外を送出した場合（終了コード71該当）、`$pidAfter`取得・`Resolve-OwnedExcelProcessId`呼び出しが一度も実行されないまま`Finally`へ抜けるため、`$ownedPid`が確定せず、`Close-ExcelComSession`の孤立プロセス強制終了ロジック（4.2節手順7〜8）が対象PIDを特定できない。新規に起動されたEXCEL.EXEプロセスを検知・終了できないという、まさに保護すべき障害シナリオ（Workbook Open失敗）において孤立プロセス対策が機能しない構造的欠陥だった。 | PIDスナップショット差分の確定（`$pidAfter`取得・`Resolve-OwnedExcelProcessId`呼び出し）を`New-ExcelComSession`の直後・`Workbooks.Open()`の実行前へ移動した。プロセスを実際に生成する主体は`New-Object -ComObject Excel.Application`（＝`New-ExcelComSession`）であって`Workbooks.Open()`ではないため、この前倒しによって`Open()`失敗時も`$ownedPid`は既に確定済みとなり、`Close-ExcelComSession`の孤立プロセス検知が全ての失敗シナリオで一貫して機能する。 |
| 4 | 中 | 5.2節`Import-VbaProject`の`$aborted`（`Import-VbaComponents`の中断判定）、および5.1・5.2・5.5節の`$ownedPid`は、いずれも`Try`ブロック内部で初めて代入される設計であり、`Try`序盤（例えば`Workbooks.Open()`）で例外が発生した場合、`Finally`ブロックで参照される時点では未定義（`$null`）のままとなる。特に`$saveChanges = ($aborted -eq $false)`はブックを保存するか破棄するかを左右する安全上重要な分岐であり、その結果を「PowerShellにおける`$null -eq $false`の暗黙比較結果」という文書化されていない言語仕様に委ねる設計は、本書が随所で掲げる決定論性（G4）の原則と整合しない。 | `Try`突入前に`$aborted = $true`（安全側＝保存しない）、`$ownedPid = $null`を明示的に初期化する行を疑似コードへ追加した。挙動自体はPowerShellの暗黙比較と一致する（安全側に倒れる）が、設計意図を疑似コード上で明示することで実装者が言語仕様の暗黙挙動を読み解く必要をなくした。 |
| 5 | 中 | 4.5節`Invoke-LogRetentionSweep`の「呼び出し元」欄は「各Public関数の起動直後（要件定義書3.3節6項、T-29）」と定めているにもかかわらず、5.3節`Export-RibbonXml`・5.4節`Import-RibbonXml`・5.5節`Test-MessageSheet`の疑似コードにはこの呼び出しが記載されていなかった（5.1節・5.2節のみステップ0として記載）。 | 5.3節・5.4節・5.5節の疑似コード先頭にステップ0として`Invoke-LogRetentionSweep`を追加し、4.5節の規約と5章全体の実装を一致させた。 |
| 6 | 中 | 6.4節`RotateIfExceeds10000`のアーカイブ出力先が`"logs/errorlog_archive_" & Format(Now, ...) & ".ndjson"`というカレントディレクトリ相対パスで指定されていた。VBAマクロ実行時のカレントディレクトリはExcelの起動経路（直近使用フォルダ、ショートカットの「作業フォルダ」設定等）に依存し不定であるため、想定した`logs/`（ワークブックと同じ`ProjectRoot`配下）にアーカイブが生成される保証がない。 | `ThisWorkbook.Path & Application.PathSeparator & "logs" & ...`という、ワークブック自身の格納場所を基準とした絶対パスへ変更した。あわせて`logs`フォルダの存在確認・自動作成の必要性を注記した。 |
| 7 | 軽微 | 4.4節`Resolve-RibbonContentType`・`Remove-ObsoleteRibbonEntry`、および5.4節`Import-RibbonXml`の疑似コード中に三項演算子（`? :`）が計3箇所使用されていた。1.4節は「疑似コードは...三項演算子...等7.x固有構文を用いない表記で統一する」と明記しており、注記で「実装時はIf/Elseで記述」と断りを入れることで表面上は取り繕っていたものの、疑似コード自体が本書自身の記述規則に違反しているという自己矛盾が3箇所とも解消されていなかった。 | 3箇所すべてを`If/Else`形式の疑似コードへ書き換え、1.4節の記述規則との整合を回復した。 |
| 8 | 軽微 | 8.1節の`$script:ExitCodePriority`優先順位表はコード`20`を他の16コードと同列に列挙しているが、コード`20`は2.2節が定めるとおり`Import-Module`実行時点の例外送出という別経路で確定し、他コードのように`$errorRecords`へ蓄積されて`Resolve-FinalExitCode`へ渡される経路を実際には一度も通過しない。この非対称性が8.1節・8.2節のどこにも説明されておらず、コード20が他コードと同一の`$DetectedCodes`集合内で競合しうるかのような誤解を招きうる記述だった。 | 8.1節末尾に、コード20の終了コード伝播経路が他16コードと構造的に異なる旨、および配列内に含める目的（呼び出し元ラッパーが`Import-Module`例外を捕捉して`Resolve-FinalExitCode`へ単独で渡す運用との整合）を注記として追加した。 |
| 9 | 軽微 | 5.1節`Export-VbaProject`の疑似コードにおける`Compare-FrxHash`呼び出しが`Compare-FrxHash ...`と引数を省略した記述に留まっており、`-PathBefore`に何を渡すか（`Backup-SrcSnapshot`が生成する退避コピーとの対応関係）が疑似コード上一意に確定できなかった。「実装者が本書のみを見て書き起こせる粒度」という1.1節の目的と整合しない省略だった。 | `-PathBefore`に手順内で既に取得済みの`$snapshotPath`（`Backup-SrcSnapshot`の戻り値）配下のパスを、`-PathAfter`にExport先パスを明示する具体的な引数式へ書き換えた。 |
| 10 | 軽微 | 5.1節の関数詳細表にのみ「ローカル変数」行（`$errorRecords`等の列挙）が存在し、5.2〜5.5節の同種の表には対応する行がなく、1.4節が定める記述粒度の統一方針との整合性がやや弱かった（3.3節の共通規約を読者が前提として補う必要があった）。 | 5章冒頭に「共通ローカル変数規約」を新設し、全Public関数が3.3節の`$errorRecords`初期化規約に従うことを明記した上で、5.1節以外では個別の重複記載を行わない方針を明示した。 |

なお、以下3件については本書の設計を変更せず、11章「残存リスクの引き継ぎ」へ項目6〜8として追加記録した（是正ではなく許容リスクとしての明示）：`Global\`Mutexプレフィックスが要求する`SeCreateGlobalPrivilege`への環境依存性、`Test-AccessVbomEnabled`がCOM経由のバージョン取得を行えないことに起因する非典型環境での理論上の誤判定可能性、`Test-MessageSheet`のエラーコード表と実装上の捕捉範囲の不一致（付録G-1由来の既知事項の再掲）。

## 付録H：自己評価スコア

### H.1 v1.0.0の外部再評価（本レビュー開始時点、是正前）

付録Hの原版はv1.0.0を97/100と自己評価していたが、これは執筆主体自身による内部レビュー（付録G-1）の結果であり、独立した第三者視点を経ていなかった。付録G-2で検出した10件（うち重大3件）を踏まえて外部視点から再評価すると、v1.0.0時点の実態は以下のとおりであった。

| 評価観点 | 配点 | 得点（v1.0.0時点） | コメント |
|---|---|---|---|
| 実装可能性 | 25 | 18 | AccessVBOM確認の実体不在（付録G-2 No.1）は「本書のみで実装可能」という本書の目的そのものに反する欠落であり、大幅減点とした |
| 無矛盾性 | 20 | 13 | Import-RibbonXmlのZIPオープン中バックアップ復元（No.2）、ownedPid未解決（No.3）は実装すればT-09・T-16相当のテストが安定して通らない可能性がある構造的矛盾であり、付録G-1が「9件はいずれも是正済み」としていた無矛盾性の評価は外部視点からは維持できなかった |
| トレーサビリティ | 15 | 13 | 8.1節のコード20混在（No.8）、AccessVBOMの誤参照（No.1）により一部の対応関係が実際には辿れなかった |
| データ構造の明確性 | 15 | 14 | 大枠は妥当だが、Compare-FrxHashの引数省略（No.9）等、一部フィールドの具体値が疑似コード上確定していなかった |
| テスト可能性・実装効率 | 15 | 15 | 純粋関数分離の設計方針自体は妥当であり、この観点への実害は確認されなかった |
| VBA側実装粒度 | 10 | 8 | RotateIfExceeds10000のパス不定性リスク（No.6）が未検討だった |
| **合計** | **100** | **81** | 重大3件を含む10件の指摘により、95点の合格基準を満たさない状態だった |

### H.2 v1.1.0（本版・是正後）の自己評価

付録G-2の10件すべてを是正し、残る3件を残存リスクとして11章へ明記した上での自己評価は以下のとおり。

| 評価観点 | 配点 | 得点 | コメント |
|---|---|---|---|
| 実装可能性（関数シグネチャ・疑似コードが実装着手可能な粒度まで具体化されているか） | 25 | 24 | `Test-AccessVbomEnabled`新設によりPrivate25関数・Public5関数・VBA6メンバーすべてにシグネチャ・IPO・疑似コードを備えた。残1点は、`Import-VbaComponents`内の`.frm`関連事前検証呼び出しタイミングをループ内箇条書きで表現しており、実際のネスト構造の完全な一意性は実装時に最終確定が必要な点による（付録G-1由来、未解消） |
| 無矛盾性（上位文書・本書内各節間の整合） | 20 | 19 | 付録G-2の10件はいずれも本版内で是正済み。残1点は、Test-MessageSheetの70/71/99（要件定義書起点の未解決事項、11章8項）に由来する |
| トレーサビリティ | 15 | 15 | 12章マトリクスへ`Test-AccessVbomEnabled`の追加先を反映し、要件定義書・基本設計書・本書の三者間対応を回復した |
| データ構造の明確性（フィールド型・スキーマの具体性） | 15 | 15 | Compare-FrxHashの引数を含め、全データ構造をフィールド型・具体的な導出式レベルで定義した |
| テスト可能性・実装効率（純粋関数分離によるユニットテスト容易性） | 15 | 15 | 8個の純粋関数の分離方針を維持。`Test-AccessVbomEnabled`はレジストリ依存のため純粋関数扱いとせず、統合テスト（T-03）側で検証する位置づけを明記した |
| VBA側実装粒度 | 10 | 9 | `RotateIfExceeds10000`のパスをThisWorkbook.Path基準へ是正。残1点は、NDJSON変換処理のエスケープ処理詳細（ダブルクォート・改行`Chr(10)`混入時の扱い）を実装フェーズへ委ねている点による（付録G-1由来、未解消） |
| **合計** | **100** | **97** | 95点の合格基準を満たす。付録G-1由来の残2件（実装可能性1点・VBA側実装粒度1点）は実装時の最終確定事項として11章の性質に近く、本書の記述粒度の限界として許容する |

---

以上。
