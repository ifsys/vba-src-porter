# 基本設計書：VBA-SrcPorter（VBAソースコード／リボンUI／メッセージ管理 統合同期PowerShellモジュール）

版数：1.1.0　対象：Windows 10/11 + PowerShell 7.x／Windows PowerShell 5.1
リポジトリ名：vba-src-porter
基準文書：`VBA-SrcPorter_システム要件定義書_v2.1.0`（以下「要件定義書」）
作成日：2026-07-11

## 改訂履歴

| 版数 | 内容 |
| --- | --- |
| 1.0.0 | 初版。要件定義書v2.1.0（付録B是正13件を含む）に基づき、アーキテクチャ設計・I/F設計・データ設計・処理方式設計・非機能設計・テスト方針を新規策定 |
| **1.1.0** | **本改訂。敵対的レビューにより13件の指摘（重大5件・中5件・軽微3件）を是正。詳細は付録E、自己評価は付録Fを参照** |

---

## 1. 本書の位置づけ

### 1.1 目的

本書は、要件定義書に定義された「何を実現するか（機能要件・非機能要件・終了コード体系）」を受け、「どのように実現するか（モジュール構造・処理フロー・データ形式・クラス構造）」を確定するための基本設計書である。要件定義書はアルゴリズムレベルの記述を既に含むため、本書はこれを設計者視点で再編集し、以下の付加価値を持たせることを目的とする。

1. モジュール構成図・処理フロー図・クラス図による可視化（要件定義書は文章・表中心）。
2. 機能単位ではなく設計観点（アーキテクチャ／I/F／データ／処理方式／非機能／テスト）単位への再構成。
3. 要件定義書の各節番号・エラーコード・テストケースIDとのトレーサビリティ確保（12章）。

要件定義書に明記済みの数値・判定式・アルゴリズム手順そのものを変更する権限は本書にはない。本書と要件定義書の間に齟齬が生じた場合は要件定義書を正とする。

### 1.2 参照文書

| 文書名 | 版数 |
| --- | --- |
| VBA-SrcPorter システム要件定義書 | 2.1.0 |

### 1.3 用語定義

| 用語 | 定義 |
| --- | --- |
| Target Mutex | `Global\VBASrcPorter_Target_<正規化パスのSHA-256先頭16桁>`。対象ファイル単位の多重実行防止用Mutex（要件定義書3.5節） |
| Excel自動化Mutex | `Global\VBASrcPorter_ExcelAutomation`。モジュール全体でExcel COM生成区間を直列化するMutex |
| ownedPid | Excel自動化Mutex取得区間内でのPID集合差分により一意特定される、本モジュールが起動したEXCEL.EXEのプロセスID |
| PredeclaredId | VBAクラスモジュールの`Attribute VB_PredeclaredId = True`により有効化される既定インスタンス機構。`New`不要でクラス名をそのままオブジェクトとして参照可能にする |
| 特性テスト（Characterization Test） | 既存実装の入出力挙動を固定し、リファクタリング前後で挙動が変化していないことを保証するテスト（`tests/CharacterizationTests/`、CT-01〜CT-08） |
| 残骸ファイル | 前回実行がクラッシュ等で異常終了した際に`work/`配下に残存する未完了の一時ファイル |

### 1.4 設計方針（要件定義書の設計ガードレールの反映）

要件定義書付録Aに定義された設計ガードレール1〜9、および付録Bの是正13件は、以下の形で本書の各章に反映する。

| ガードレール | 反映章 |
| --- | --- |
| G1 影響範囲の明示 | 5.1.1（削除範囲の明示） |
| G2 引数の完全記述 | 3.2（各関数のOpen引数根拠を一覧化） |
| G3 最小権限原則 | 3.2・4.1（関数別ファイルロックレベルの区分、`Test-VbaSrcPorterFileLock`設計。**付録E指摘4是正：旧版は誤って「4.3・6.3」と参照していた**） |
| G4 検知ロジックの決定論性 | 4.2（PID差分方式）・6.5（世代管理・180日ログ保持は静的期限管理として別文脈） |
| G5 未検証値のハードコード禁止 | 5.2.3（meta.json方式） |
| G6 並行性・多重実行の考慮 | 4.2・7.2（Mutex設計・終了コード集約規則） |
| G7 生成コード自体の設計品質 | 8章（VBA側クラス設計） |
| G8 セクション横断の整合性 | 5.1.5（.frx責務分担表） |
| G9 制約条件との無矛盾性 | 6.5（世代管理・ログ保持の定量ポリシー） |

---

## 2. システムアーキテクチャ設計

### 2.1 レイヤー構成

本モジュールは「公開層（Public）」「内部基盤層（Private）」「外部リソース」の3層構造とする。公開層は要件定義書1.2節が定める5関数のみで構成し、内部基盤層への依存は許可するが、外部リソース（COM・ZIP・ファイルシステム・Mutex）への直接アクセスは内部基盤層に集約し、公開層からの直接アクセスは行わない。

```mermaid
graph TD
    subgraph "公開層 (Public/)"
        A1[Export-VbaProject]
        A2[Import-VbaProject]
        A3[Export-RibbonXml]
        A4[Import-RibbonXml]
        A5[Test-MessageSheet]
    end
    subgraph "内部基盤層 (Private/)"
        B1[LockManager.ps1<br/>多重実行防止]
        B2[ComHelper.ps1<br/>COM生成・解放・PID差分]
        B3[VbaSyncCore.ps1<br/>Import/Exportコアロジック]
        B4[ZipXmlHelper.ps1<br/>ZIP/XML操作]
        B5[Logger.ps1<br/>NDJSON出力・保持ローテーション]
        B6[ExitCodeResolver.ps1<br/>終了コード集約規則]
    end
    subgraph "外部リソース"
        C1[Excel.Application<br/>COM Interop]
        C2[System.IO.Compression<br/>ZIP/OOXML]
        C3[ファイルシステム<br/>src/ backup/ work/ logs/]
        C4[名前付きMutex<br/>Global名前空間]
    end
    A1 --> B1
    A2 --> B1
    A3 --> B1
    A4 --> B1
    A5 --> B1
    A1 --> B2
    A2 --> B2
    A5 --> B2
    A1 --> B3
    A2 --> B3
    A3 --> B4
    A4 --> B4
    A1 --> B5
    A2 --> B5
    A3 --> B5
    A4 --> B5
    A5 --> B5
    A1 --> B6
    A2 --> B6
    A3 --> B6
    A4 --> B6
    A5 --> B6
    B1 --> C4
    B2 --> C1
    B4 --> C2
    B3 --> C3
    B5 --> C3
```

設計判断：`ExitCodeResolver.ps1`は各公開関数の処理末尾で呼び出され、実行中に記録された全該当エラーコードの集合から要件定義書3.6節の優先順位表に基づき最終`$LASTEXITCODE`を1件に確定する役割を持つ。個別のエラー記録（NDJSON）と最終終了コードの決定を分離することで、「記録の完全性」と「呼び出し元への単一の終了コード返却」という二つの要求を両立させる。

### 2.2 モジュール構成（.psd1 / .psm1設計）

| 項目 | 設計内容 |
| --- | --- |
| マニフェスト`VBA-SrcPorter.psd1` | `RootModule='VBA-SrcPorter.psm1'`、`ModuleVersion='2.1.0'`（要件定義書版数と一致）、`PowerShellVersion='5.1'`、`FunctionsToExport`に5関数を明示列挙、`CmdletsToExport`/`AliasesToExport`は`@()` |
| ルートモジュール`VBA-SrcPorter.psm1` | `Private/`→`Public/`の順にファイル名昇順でドットソースし、`Export-ModuleMember -Function`で5関数のみ再エクスポート |
| 起動時自己検証 | `(Test-ModuleManifest -Path (Join-Path $PSScriptRoot 'VBA-SrcPorter.psd1')).ExportedFunctions.Keys`で期待値集合を動的取得し、実際にドットソースされた関数名集合と比較。不一致時は`Write-Warning` |
| PS7.4/5.1互換制約 | 三項演算子・パイプライン連鎖`&&`等7.x固有構文を全ファイルで禁止。CI検証はT-18/T-19 |
| 破壊的操作の`ShouldProcess`対応 | `Export-VbaProject`・`Import-VbaProject`・`Import-RibbonXml`の3関数に`[CmdletBinding(SupportsShouldProcess=$true, ConfirmImpact='High')]`を実装。`Export-RibbonXml`・`Test-MessageSheet`は読み取り専用のため非対応 |

### 2.3 起動時自己検証シーケンス

**付録E指摘6是正**：旧版はFunctionsToExportの整合検証のみを描画し、要件定義書1.1節が定める実行ポリシー（`Restricted`）検出チェック（終了コード`20`）が初期化シーケンスから欠落していた。両チェックはいずれも「モジュールインポート直後・個別公開関数の実行より前」に行う初期化処理という共通点を持つため、単一のシーケンス内に統合して設計する。

```mermaid
sequenceDiagram
    participant User as 呼び出し元
    participant Psm1 as VBA-SrcPorter.psm1
    participant Priv as Private/*.ps1
    participant Pub as Public/*.ps1
    participant Manifest as VBA-SrcPorter.psd1

    User->>Psm1: Import-Module VBA-SrcPorter
    Psm1->>Psm1: Get-ExecutionPolicyで実行ポリシー確認
    alt Restricted検出
        Psm1-->>User: 終了コード20相当のエラーをthrow<br/>（モジュール読込自体を中断）
    else RemoteSigned以上
        Psm1->>Priv: 全.ps1をファイル名昇順でドットソース
        Psm1->>Pub: 全.ps1をファイル名昇順でドットソース
        Psm1->>Manifest: Test-ModuleManifestでExportedFunctions取得
        Psm1->>Psm1: ドットソース済み関数名集合と比較
        alt 不一致
            Psm1-->>User: Write-Warning（三重管理防止のため.psd1側を正とする）
        end
        Psm1->>Psm1: Export-ModuleMember -Function（.psd1記載の5関数のみ）
        Psm1-->>User: モジュール読み込み完了
    end
```

設計注記：実行ポリシーチェックはモジュール全体のインポート可否に関わるゲートであり、個別公開関数のTarget Mutex取得（4.2節）より明確に先行する。`Restricted`検出時は`Import-Module`自体を失敗させる設計とし、以降の5公開関数はいずれも呼び出し不可能な状態とする（要件定義書1.1節「実行ポリシー」欄）。

### 2.4 ディレクトリ構成設計

要件定義書1.3節のディレクトリ構成を、生成主体（モジュール本体／Export生成物／実行時生成物）で分類した設計として整理する。

| 分類 | パス | 生成主体 | 用途・設計上の位置づけ |
| --- | --- | --- | --- |
| モジュール本体 | `VBA-SrcPorter.psd1` / `.psm1` | 開発者が管理 | 2.2節参照 |
| モジュール本体 | `Public/`（5ファイル） | 開発者が管理 | 3章I/F設計に対応 |
| モジュール本体 | `Private/`（6ファイル） | 開発者が管理 | 4章内部基盤設計に対応 |
| Export生成物 | `src/modules/` `src/classes/` `src/forms/` | `Export-VbaProject`が生成 | 5.1節。`src/modules/__Document_*.bas`は命名規則により通常Import走査から除外 |
| Export生成物 | `src/interfaces/` | 開発者が管理（VBA側は本モジュールがExportするが定義自体は設計成果物） | `IMessageRepository.cls`, `IErrorLogger.cls`。8.2節 |
| Export生成物 | `src/ribbon/` | `Export-RibbonXml`が生成 | customUI(14).xmlおよび対応する`<ファイル名>.meta.json` |
| テスト成果物 | `tests/CharacterizationTests/` | 開発者が管理 | 10.3節Pester特性テスト |
| 実行時一時領域 | `work/` | 実行時に生成・処理終了後必ず削除 | 6.5節 |
| 実行時生成物 | `backup/*.bak`、`backup/src_snapshot/<timestamp>/` | 実行時に生成、50世代FIFO | 6.5節 |
| 実行時生成物 | `logs/*.log`、`logs/errorlog_archive_*.ndjson` | 実行時に生成、180日保持／`__ErrorLog`10,000行FIFO | 6.4節・8.4節 |
| 設定 | `config/settings.json` | 開発者・利用者が管理 | 対象ブックパス、除外モジュールリスト等 |

設計上の注記：`src/ribbon/`, `config/`, `backup/`, `logs/`, `work/` は`Export-VbaProject`の削除前退避・削除処理（5.1.1節）の対象外であり、この境界はディレクトリ単位で機械的に判定可能な設計としている（誤削除防止、G1対応）。

### 2.5 ShouldProcess／-WhatIf設計（付録E指摘1是正・新設）

**指摘内容**：旧版は2.2節でSupportsShouldProcess実装を宣言しながら、5.1.1／5.1.2／5.2.2の処理フロー図にはその判定分岐が一切描画されておらず、T-27（`-WhatIf`指定時に対象ブック・`src/`のいずれも変更されずログのみ記録、終了コード`0`）を満たす設計が本書内で確認不能だった。

**設計方針**：`$PSCmdlet.ShouldProcess($TargetDescription, $OperationDescription)`の判定は、各処理フロー中の「Mutex取得・ファイルロック検知・バックアップ複製・Excel COM生成・対象列挙」という**副作用のない準備段階の完了後**、かつ「ファイル削除／VBComponents.Remove／ZIPエントリDelete()／wb.Save()」という**破壊的操作の直前**に個別に評価する。これにより、`-WhatIf`指定時であっても「何が変更される予定か」をログへ正確に記録できる（対象列挙自体は実施するため）一方、実際の変更は一切発生させない。

| 関数 | ShouldProcess判定箇所（破壊的操作） | `-WhatIf`時の代替動作 |
| --- | --- | --- |
| `Export-VbaProject` | `src/`配下の削除（5.1.1節DelOld）、および後続のExport実行 | 削除・Exportともにスキップし、削除・Export予定のファイル一覧をログへ記録。`src_snapshot`退避（非破壊的な複製のみ）は通常通り実施 |
| `Import-VbaProject` | 各コンポーネントのRemove→Import／コード注入（5.1.2節）、および末尾の`wb.Save()` | 対象ごとに実行予定の操作種別（新規Import／Remove→Import／コード注入）をログへ記録し、実操作・Saveともにスキップ |
| `Import-RibbonXml` | 旧エントリ除去（5.2.2節RemoveOld）、エントリ書込（WriteEntry）、Content_Types／_rels更新 | いずれもスキップし、書込・削除予定の内容をログへ記録 |

**Mutexとの関係**：`-WhatIf`時もTarget Mutex・（該当する場合）Excel自動化Mutexの取得は通常通り行う。これは、ドライラン実行中に別プロセスが実ファイルへ同時アクセスすることを排他制御の観点から防止するためであり、G6（並行性の考慮）を`-WhatIf`実行時にも一貫させる設計判断である。取得・解放順序（4.2節）に変更はない。

**終了コードとの関係**：`-WhatIf`実行が正常に完了した場合、実行中に検出された該当エラーコード（`32`等の検証エラーは`-WhatIf`下でも通常通り検出・記録される）がなければ、7.2節の集約規則に従い終了コード`0`を返す。破壊的操作をスキップしたこと自体はエラーとして扱わない。

---

## 3. 外部インターフェース設計

### 3.1 公開関数一覧

| 関数名 | 機能分類 | 破壊的操作 | ShouldProcess |
| --- | --- | --- | --- |
| `Export-VbaProject` | VBAソースコード同期（読み出し） | `src/`配下の削除を伴う（対象ブックへの書き込みなし） | 有効 |
| `Import-VbaProject` | VBAソースコード同期（書き込み） | 対象ブックのVBAコンポーネントを変更 | 有効 |
| `Export-RibbonXml` | リボンXML同期（読み出し） | なし | 非対応 |
| `Import-RibbonXml` | リボンXML同期（書き込み） | 対象ブックのOOXML構造を変更 | 有効 |
| `Test-MessageSheet` | メッセージ管理シート検証 | なし | 非対応 |

### 3.2 関数I/F詳細仕様

#### Export-VbaProject

| 項目 | 内容 |
| --- | --- |
| パラメータ | `-WorkbookPath [string]`（必須）、`-OutputDir [string]`（必須） |
| 戻り値 | `[int]` 終了コード |
| `Workbooks.Open`引数 | `UpdateLinks=$false`（外部リンクの意図しない再計算防止）、`ReadOnly=$true`（G3最小権限原則） |
| ファイルロックレベル | `FileAccess.Read, FileShare.Read` |
| 主要エラーコード | 10, 60, 61, 70, 71, 99 |

#### Import-VbaProject

| 項目 | 内容 |
| --- | --- |
| パラメータ | `-WorkbookPath [string]`（必須）、`-SourceDir [string]`（必須）、`-BackupDir [string]`（既定値`./backup`） |
| 戻り値 | `[int]` 終了コード |
| `Workbooks.Open`引数 | `UpdateLinks=$false`、`ReadOnly=$false`（コンポーネントの追加・削除という書き込み操作が必須のため、これが要求すべき最小レベル） |
| ファイルロックレベル | `FileAccess.ReadWrite, FileShare.None` |
| 主要エラーコード | 10, 32, 33, 34, 60, 61, 70, 71, 99 |

#### Export-RibbonXml

| 項目 | 内容 |
| --- | --- |
| パラメータ | `-WorkbookPath [string]`（必須）、`-OutputDir [string]`（必須） |
| 戻り値 | `[int]` 終了コード |
| Excel COM使用 | なし（`AccessVBOM`チェック対象外） |
| ファイルロックレベル | `FileAccess.Read, FileShare.Read` |
| 主要エラーコード | 60, 61, 99 |

#### Import-RibbonXml

| 項目 | 内容 |
| --- | --- |
| パラメータ | `-WorkbookPath [string]`（必須）、`-SourceFile [string]`（必須）、`-BackupDir [string]`（既定値`./backup`） |
| 戻り値 | `[int]` 終了コード |
| Excel COM使用 | なし |
| ファイルロックレベル | `FileAccess.ReadWrite, FileShare.None`（ZIP更新のため排他） |
| 主要エラーコード | 31, 41, 60, 61, 99 |

#### Test-MessageSheet

| 項目 | 内容 |
| --- | --- |
| パラメータ | `-WorkbookPath [string]`（必須） |
| 戻り値 | `[PSCustomObject]`（`ExitCode: int`, `Errors: string[]`） |
| `Workbooks.Open`引数 | `UpdateLinks=$false`、`ReadOnly=$true` |
| Excel COM使用 | あり（シート読み取りのみ）だが`AccessVBOM`チェック対象外（VBProjectへ非アクセス） |
| 主要エラーコード | 51, 52, 53, 54, 55, 60, 61 |

設計注記：`Test-MessageSheet`はExcel COMを使用するがVBAプロジェクトオブジェクトモデルへアクセスしないため、3.2節（要件定義書）のAccessVBOMチェックとは独立させる設計とする。この非対称性（COM使用の有無とAccessVBOMチェック要否が一致しない）は要件定義書付録B-8で明示是正済みの事項であり、本書2.3節（要件定義書）冒頭および9.1節にも明記する。

**付録E指摘5是正**：要件定義書4.1節の関数I/O仕様表は`Test-MessageSheet`の主要エラーコードから`70`（Excelプロセス起動失敗）・`71`（ワークブックOpen失敗）・`99`（未分類例外）を除外しているが、同関数はExcel COMを使用し`Workbooks.Open`を実行する以上、これらは技術的に発生し得る（Excel未起動環境での起動失敗、破損ブックのOpen失敗等）。本書は要件定義書を正とする方針（1.1節）に基づき上表の主要エラーコード列を要件定義書の記載どおりに保つが、これは「発生し得ない」ことを意味するものではなく、要件定義書側で発生確率の低い経路が主要エラーコード一覧から意図的に割愛された（`99`汎用分類への暗黙的な包摂を許容した）ものと解釈する。実装時にこれらの経路が実際に到達可能であることが判明した場合、要件定義書4.1節側の表を修正対象とすべき事項として記録する（本書独自の齟齬ではなく、要件定義書起点の未解決事項として明示）。5.3.1節の処理フロー設計はこの解釈に基づき、Excel自動化Mutex取得・PID差分検知を含む完全なCOMセッション管理を`Test-MessageSheet`にも適用する。

---

## 4. 内部基盤（Private）設計

### 4.1 Private構成一覧と責務

**付録E指摘3・8・12是正**：旧版表は6ファイル構成のはずが重複行により7行になっていた一方、3.4節相当のファイルロック検知・6.5節のバックアップ世代管理・5.2.3節のContentType解決という3つの重要処理について、実装を担う関数がどのファイルにも明示されていなかった（全処理フロー図から参照される処理の実装主体が本書内で特定不能という欠落）。以下の表でこれらを是正する。

| ファイル | 責務 | 主な提供関数（設計レベル） |
| --- | --- | --- |
| `LockManager.ps1` | 多重実行防止・ファイルロック検知（4.2節） | `Enter-VbaSrcPorterLock`, `Exit-VbaSrcPorterLock`, **`Test-VbaSrcPorterFileLock`（新規追加：3.4節相当のロック検知を実装。要求ロックレベルは呼び出し元が`-Access`パラメータ（`ReadOnly`/`Exclusive`）で指定し、内部で`FileShare.Read`/`FileShare.None`へ変換する）** |
| `ComHelper.ps1` | COM生成・解放・PID差分検知（4.3節） | `New-ExcelComSession`, `Close-ExcelComSession`, `Get-OwnedExcelProcessId` |
| `VbaSyncCore.ps1` | VBA Import/Exportコアロジック（5.1節） | `Export-VbaComponents`, `Import-VbaComponents`, `Resolve-ComponentConflict` |
| `ZipXmlHelper.ps1` | ZIP/XML操作・ContentType解決（5.2節） | `Get-RibbonEntry`, `Set-RibbonEntry`, `Remove-ObsoleteRibbonEntry`, **`Resolve-RibbonContentType`（新規追加：5.2.3節のmeta.json優先・既定値フォールバックのContentType/RelationshipType解決を実装）** |
| `Logger.ps1` | NDJSONログ出力・保持ローテーション（6.4節）・バックアップ世代管理（6.5節） | `Write-VbaSrcPorterLog`, `Invoke-LogRetentionSweep`, **`Invoke-BackupRetentionSweep`（新規追加：`backup/*.bak`および`backup/src_snapshot/`双方の50世代FIFO削除を実装。「retention（保持期限管理）」という共通責務のためLogger.ps1へ集約し、ファイル種別ごとの重複実装を避ける）** |
| `ExitCodeResolver.ps1` | 終了コード集約規則（7.2節） | `Resolve-FinalExitCode` |

### 4.2 LockManager設計

Mutex体系

| Mutex | スコープ | 用途 |
| --- | --- | --- |
| `Global\VBASrcPorter_ExcelAutomation` | モジュール全体 | Excel COM自動化区間の直列化（4.3節PID差分検知の前提） |
| `Global\VBASrcPorter_Target_<正規化パスのSHA-256先頭16桁>` | 対象ファイル単位 | 同一対象ファイルへの複数プロセスからの同時操作防止 |

**パス正規化アルゴリズム**：`[System.IO.Path]::GetFullPath($Path)` → `ToUpperInvariant()` → SHA-256計算 → 先頭16桁を16進文字列としてMutex名へ組込。これにより大文字小文字表記・相対/絶対パス表記の差異があっても同一物理ファイルは同一Mutex名へ解決される（要件定義書T-31）。

**取得方式**：全Mutexは`WaitOne(0)`（即時判定）のみを用い、タイムアウト待機は行わない。取得失敗時は即座に該当関数を終了コード`61`で中断する。

**Abandoned Mutex対応**：`WaitOne(0)`実行時に`System.Threading.AbandonedMutexException`が送出された場合、これを捕捉しロック取得成功として処理を継続する。ただし`WARN`レベルで「前回実行が異常終了した可能性」を記録し、`work/`配下の残骸ファイルの有無を確認する設計とする（T-30）。

**取得順序の設計原則**：要件定義書付録B-1・B-2の是正内容を反映し、全公開関数において以下の順序を固定する。

```text
Target Mutex取得 → ファイルロック検知 → （バックアップ複製を伴う操作のみ）バックアップ複製
→ （Excel使用系のみ）Excel自動化Mutex取得 → 本処理 → （Excel使用系）Excel自動化Mutex解放
→ Target Mutex解放
```

**付録E指摘7是正**：「バックアップ複製を伴う操作」の範囲は「対象ブックへ書き込みを行う関数」（`Import-VbaProject`, `Import-RibbonXml`）に限定されない。`Export-VbaProject`は対象ブック自体には書き込まないが、`src/`配下の削除前退避（`src_snapshot`、5.1.1節手順3）というバックアップ複製を必須で伴うため、本原則の適用対象に含まれる。旧版の「（書込系のみ）」という表現は、3.1節I/F一覧表で`Export-VbaProject`が「読み出し」に機能分類されていることと相まって、同関数にバックアップ手順が不要であるかのような誤解を招く曖昧さがあったため、表現を是正した。この順序を関数横断で統一することで、「ロック中ファイルへの複製試行による未分類例外」（旧設計の不整合）を構造的に排除する。

```mermaid
sequenceDiagram
    participant Fn as 公開関数
    participant LM as LockManager
    participant FS as ファイルシステム
    participant Bak as backup/
    participant EA as Excel自動化Mutex
    participant Excel as Excel.Application

    Fn->>LM: Enter-VbaSrcPorterLock(Target Mutex)
    alt 取得失敗
        LM-->>Fn: WaitOne(0)=false
        Fn-->>Fn: 終了コード61で中断
    else 取得成功（Abandoned検知時はWARN記録）
        FS->>Fn: ファイルロック検知（Open/Close試行）
        alt ロック中
            Fn->>LM: Target Mutex解放
            Fn-->>Fn: 終了コード60で中断
        else ロックなし
            Fn->>Bak: バックアップ複製（書込系のみ）
            Fn->>EA: Excel自動化Mutex取得（Excel使用系のみ）
            alt 取得失敗
                Fn->>LM: Target Mutex解放
                Fn-->>Fn: 終了コード61で中断
            else 取得成功
                Fn->>Excel: PID差分方式で本処理を実行
                Fn->>EA: Excel自動化Mutex解放
            end
        end
        Fn->>LM: Target Mutex解放（finally）
    end
```

### 4.3 ComHelper設計（PID差分方式）

決定論的孤立プロセス検知（要件定義書3.1節8項、G4対応）を`ComHelper.ps1`へ集約する。

| 手順 | 設計内容 |
| --- | --- |
| 1 | Excel自動化Mutex取得直後、`Get-OwnedExcelProcessId -Phase Before`にて`$pidSetBefore`を取得 |
| 2 | `New-ExcelComSession`内で`Excel.Application`を生成 |
| 3 | `Get-OwnedExcelProcessId -Phase After`にて`$pidSetAfter`を取得し、差分`$ownedPid`を特定。複数件検出時は`99`を返す（検知前提の破綻） |
| 4 | 本処理完了後、`Close-ExcelComSession`にてCOM解放7手順（生成逆順のReleaseComObject、GC.Collect×2）を実行 |
| 5 | 解放後、`$ownedPid`の残存を再確認し、残存していれば`ERROR`ログ後`Stop-Process -Id $ownedPid -Force` |

時刻（`CreationDate`）ベースの判定・P/Invokeによるウィンドウハンドル特定は設計上禁止する（付録C-1・C-2に理論的限界を残存リスクとして明記済み）。

### 4.4〜4.7

`VbaSyncCore.ps1`・`ZipXmlHelper.ps1`の詳細処理設計は5章、`Logger.ps1`の詳細は6.4節、`ExitCodeResolver.ps1`の詳細は7.2節でそれぞれ扱う。

---

## 5. 機能処理方式設計

### 5.1 VBAソースコード同期機能

#### 5.1.1 Export-VbaProject 処理フロー

```mermaid
flowchart TD
    Start([Export-VbaProject 開始]) --> ChkVBOM{AccessVBOM=1?}
    ChkVBOM -- No --> Err10([終了コード10])
    ChkVBOM -- Yes --> TgtMutex{Target Mutex取得}
    TgtMutex -- 失敗 --> Err61a([終了コード61])
    TgtMutex -- 成功 --> LockChk{ファイルロック検知<br/>Read/Read}
    LockChk -- IOException --> Err60([終了コード60])
    LockChk -- OK --> Snapshot["src_snapshotへ全件退避<br/>(modules/classes/forms)"]
    Snapshot --> EAMutex{Excel自動化Mutex取得}
    EAMutex -- 失敗 --> Err61b([終了コード61])
    EAMutex -- 成功 --> PidBefore[PIDセット取得: Before]
    PidBefore --> OpenExcel["Excel生成→Workbooks.Open<br/>(UpdateLinks=false, ReadOnly=true)"]
    OpenExcel --> PidAfter[ownedPid特定]
    PidAfter --> PidChk{差分1件?}
    PidChk -- No --> Err99([終了コード99])
    PidChk -- Yes --> WhatIfChk{"-WhatIf指定?<br/>(ShouldProcess判定)"}
    WhatIfChk -- "はい" --> DryRun["削除・Exportをスキップ<br/>削除/Export予定をログのみ記録"]
    WhatIfChk -- "いいえ" --> DelOld["src配下の対象拡張子のみ<br/>削除・再作成(ribbon/config等は対象外)"]
    DelOld --> ExportLoop[Type1/2/3を順次Export]
    ExportLoop --> DocMod["Type100はCodeModule.Lines抽出<br/>→__Document_*.bas出力"]
    DocMod --> FrxHash[".frxハッシュ事前/事後比較<br/>(不一致はWARNのみ、継続)"]
    FrxHash --> ComClose[Close/Quit/COM解放7手順]
    DryRun --> ComClose
    ComClose --> PidFinal{ownedPid残存?}
    PidFinal -- Yes --> ForceKill[ERROR記録→Stop-Process -Force]
    PidFinal -- No --> Release
    ForceKill --> Release["Mutex解放(EA→Target)"]
    Release --> End0([終了コード0])
```

設計上の要点（要件定義書付録B-1・B-2是正の反映）：

- 削除前退避（`src_snapshot`）はExcel COM起動より前に実施し、退避完了を復元可能性の起点とする。`-WhatIf`指定時であっても本退避は非破壊的な複製操作のため通常通り実施する（2.5節）。
- 削除範囲は「`src/modules/*.bas`」「`src/classes/*.cls`」「`src/forms/*.frm`+対応`*.frx`」の3種に限定し、`src/ribbon/`, `config/`, `backup/`, `logs/`, `work/`は不可侵領域として設計上明示する（G1）。
- `-WhatIf`分岐（付録E指摘1是正）：ShouldProcess判定はExcel COM生成・コンポーネント列挙が完了した後、実際の削除・Export直前に行う。これにより`-WhatIf`時でも「何を削除・Exportする予定か」を正確にログへ記録できる。

#### 5.1.2 Import-VbaProject 処理フロー

```mermaid
flowchart TD
    Start([Import-VbaProject 開始]) --> ChkVBOM{AccessVBOM=1?}
    ChkVBOM -- No --> Err10([終了コード10])
    ChkVBOM -- Yes --> TgtMutex{Target Mutex取得}
    TgtMutex -- 失敗 --> Err61a([終了コード61])
    TgtMutex -- 成功 --> LockChk{ファイルロック検知<br/>ReadWrite/None}
    LockChk -- IOException --> Err60([終了コード60])
    LockChk -- OK --> Backup["backup/へブック複製<br/>(.<timestamp>.bak)"]
    Backup --> EAMutex{Excel自動化Mutex取得}
    EAMutex -- 失敗 --> Err61b([終了コード61])
    EAMutex -- 成功 --> PidBefore[PIDセット取得: Before]
    PidBefore --> OpenExcel["Excel生成→Workbooks.Open<br/>(ReadOnly=false)"]
    OpenExcel --> PidAfter[ownedPid特定]
    PidAfter --> PidChk{差分1件?}
    PidChk -- No --> Err99([終了コード99])
    PidChk -- Yes --> BuildDict["既存コンポーネント辞書構築<br/>Key=ToUpperInvariant(名前), Value=Type"]
    BuildDict --> Loop{各インポート対象を判定}
    Loop -- "既存Type=100と同名" --> InjectGate{"-WhatIf指定?"}
    Loop -- "既存Type=1/2/3かつ拡張子一致" --> RmImpGate{"-WhatIf指定?"}
    Loop -- "既存Typeと拡張子不一致" --> Err32([終了コード32<br/>Import即時中断・原本保護])
    Loop -- 該当なし --> NewImpGate{"-WhatIf指定?"}
    InjectGate -- はい --> DryRunI["注入予定をログのみ記録"] --> FrmChk
    InjectGate -- いいえ --> Inject[5.1.4節コード注入方式] --> FrmChk
    RmImpGate -- はい --> DryRunR["Remove/Import予定をログのみ記録"] --> FrmChk
    RmImpGate -- いいえ --> RmImp[Remove→Import] --> FrmChk
    NewImpGate -- はい --> DryRunN["新規Import予定をログのみ記録"] --> FrmChk
    NewImpGate -- いいえ --> NewImp[新規Import] --> FrmChk{".frm対象か?"}
    FrmChk -- "対応.frx不在" --> Err33["終了コード33<br/>当該フォームのみスキップ"]
    FrmChk -- "OleObjectBlob名不一致" --> Err34["終了コード34<br/>当該フォームのみスキップ"]
    FrmChk -- "OK/非.frm対象" --> NextItem[次の対象へ]
    Err33 --> NextItem
    Err34 --> NextItem
    NextItem --> LoopEnd{全件処理済み?}
    LoopEnd -- No --> Loop
    LoopEnd -- Yes --> SaveGate{"-WhatIf指定?"}
    SaveGate -- はい --> SkipSave["wb.Save()スキップ"] --> ComClose
    SaveGate -- いいえ --> Save[wb.Save] --> ComClose[Close/Quit/COM解放7手順]
    ComClose --> Release["Mutex解放(EA→Target)"]
    Release --> End0(["最終終了コード<br/>(0 / 32即時中断 / 33・34は7.2節集約)"])
```

設計注記：終了コード`32`は個々のコンポーネントで発生した時点で**その場でImport処理全体を中断**する（原本保護のため、既にRemove/Importが完了した他コンポーネントは`wb.Save()`未実行のままCOM解放へ進む＝ブックは未保存状態で破棄される設計。**付録E指摘9是正：`Err32`ノードを終端形状へ変更し中断であることを図面上も明示**）。一方`33`/`34`は当該フォームのみをスキップし処理を継続する非同期エラーであり、この非対称性はコンフリクト回避マトリクス（5.1.3節）で明示する。**付録E指摘1是正**：`-WhatIf`分岐は各対象の操作種別確定後（コンフリクト判定はShouldProcessの対象外であり通常通り実施）、実際のRemove/Import/注入/Save直前に個別評価する（2.5節）。

#### 5.1.3 コンフリクト判定ロジック設計

| 既存コンポーネントType | インポート対象拡張子 | 判定結果 | 継続性 |
| --- | --- | --- | --- |
| なし | .bas/.cls/.frm | 新規Import | 継続 |
| 1 (StdModule) | .bas | Remove→Import | 継続 |
| 2 (ClassModule) | .cls | Remove→Import | 継続 |
| 3 (MSForm) | .frm | Remove→Import（関連.frx同時削除・再作成） | 継続 |
| 100 (Document) | 同名.bas/.cls | Import不可、コード注入方式へ切替 | 継続 |
| 1/2/3のいずれか | 型不一致の拡張子 | 中断 | **処理全体中断** |

判定関数`Resolve-ComponentConflict`（`VbaSyncCore.ps1`）は、既存辞書（`ToUpperInvariant`正規化キー）とインポート対象ファイルの拡張子から求まる新Typeとの照合のみを行う純粋関数として設計し、副作用（Remove/Import実行）は呼び出し元へ分離する（テスト容易性・単一責任原則）。

#### 5.1.4 ドキュメントモジュール処理設計

| フェーズ | 処理内容 |
| --- | --- |
| Export | `.CodeModule.Lines(1, .CodeModule.CountOfLines)`取得 → `src/modules/__Document_<コンポーネント名>.bas`へテキスト出力。プレフィックス`__Document_`により通常Import走査対象から機械的に除外 |
| Import | 対応する`__Document_<コンポーネント名>.bas`存在時、`CountOfLines > 0`を事前判定した上で`DeleteLines(1, CountOfLines)`実行（0件時はスキップし引数不正エラーを回避）→ `AddFromString(ファイル全文)`で注入 |

設計理由：`ThisWorkbook`・各`SheetX`（Type=100）はCOM制約上`Remove`不可であるため、通常のRemove→Importフローに乗せられない。テキストレベルの全置換という代替フローを専用に設計する。

#### 5.1.5 FRXバイナリ保護設計（責務分担）

要件定義書付録B-8ではなくガードレール8（節間の矛盾解消）に基づき、フェーズ別に責務を一意化する。

| フェーズ | 実行主体 | 本モジュールの責務 |
| --- | --- | --- |
| Export | VBE（`VBComponent.Export()`） | SHA-256の事前/事後取得と比較ログ出力のみ（検証専任、バイト生成は行わない） |
| Import | VBE（`VBComponent.Import()`） | `OleObjectBlob`参照名と実ファイル名の一致検証、`.frx`物理存在確認の事前検証のみ |
| バックアップ退避 | 本モジュール（`[System.IO.File]::Copy`） | `.frx`を含む全ファイルのバイト単位複製。モジュール内で唯一`.frx`をバイト操作する箇所 |

`.frx`はテキストストリームとして一切開かない設計とする。ハッシュ不一致は警告ログのみに留め処理を中断しない（VBE側の再生成仕様上、完全一致は保証されないため。付録C-3）。

---

### 5.2 リボンXML同期機能

#### 5.2.1 Export-RibbonXml 処理フロー

| 手順 | 設計内容 |
| --- | --- |
| 1 | Target Mutex取得（失敗時`61`） |
| 2 | ファイルロック検知（`Read/Read`、失敗時`60`） |
| 3 | ZIPを`Read`モードでOpen |
| 4-7 | `customUI/customUI14.xml`優先で存在確認・抽出。両不在は`NoCustomUI`として正常終了（`INFO`）、両存在は`WARN`付きで両方抽出 |
| 8 | 抽出エントリに対応する`[Content_Types].xml`のContentType、`_rels/.rels`のRelationshipTypeを実測し`<ファイル名>.meta.json`へ保存（G5、5.2.3節参照） |
| 9 | `finally`でTarget Mutex解放 |

設計注記：本機能はExcel COMを一切使用しないため`AccessVBOM`チェックの対象外である（3.2節）。

#### 5.2.2 Import-RibbonXml 処理フロー（バージョン切替対応）

```mermaid
flowchart TD
    Start([Import-RibbonXml 開始]) --> TgtMutex{Target Mutex取得}
    TgtMutex -- 失敗 --> Err61([終了コード61])
    TgtMutex -- 成功 --> LockChk{ファイルロック検知<br/>排他}
    LockChk -- IOException --> Err60([終了コード60])
    LockChk -- OK --> Backup[backup/へ複製]
    Backup --> ZipOpen[ZIPをUpdateモードでOpen]
    ZipOpen --> VerSwitch{"配置ファイルとZIP内既存が<br/>customUI⇔customUI14で相違?"}
    VerSwitch -- 切替あり --> WhatIfChk1{"-WhatIf指定?"}
    VerSwitch -- 切替なし --> WhatIfChk2
    WhatIfChk1 -- はい --> DryRun1["除去予定をログのみ記録"] --> WhatIfChk2{"-WhatIf指定?"}
    WhatIfChk1 -- いいえ --> RemoveOld["旧エントリ・Override要素・<br/>Relationship要素を削除"] --> WhatIfChk2
    WhatIfChk2 -- はい --> DryRun2["書込予定をログのみ記録"] --> Dispose
    WhatIfChk2 -- いいえ --> WriteEntry["対象エントリDelete→CreateEntry<br/>で再作成・書込"]
    WriteEntry --> NewEntry{新規追加か?}
    NewEntry -- No --> ParseChk
    NewEntry -- Yes --> CTResolve["meta.json優先で<br/>ContentType/RelationshipType決定"]
    CTResolve --> OverrideAdd["Content_Types.xmlへ<br/>Override追加(重複時skip)"]
    OverrideAdd --> RelAdd["_rels/.relsへ<br/>Relationship追加(rId採番)"]
    RelAdd --> ParseChk{XMLパース検証}
    ParseChk -- 例外 --> Err41([終了コード41<br/>バックアップから復元])
    ParseChk -- OK --> Dispose["ZipArchive.Dispose(finally)"]
    Dispose --> ReVerify["再Open(Read)して読み出し検証<br/>(-WhatIf時は変更なし確認のみ)"]
    ReVerify --> Release[Target Mutex解放]
    Release --> End0([終了コード0])
```

設計注記（付録B-5是正の反映）：バージョン切替時の旧エントリ除去（ZIPエントリ・Override・Relationshipの3点セット）を欠かすと、1.4節が定める「customUI/customUI14いずれか一方のみ」という不変条件が格納先ZIP側で破られる。本設計では「切替検知→旧エントリ除去→新エントリ書込」を単一フロー内の必須分岐として組み込み、除去漏れを構造的に防止する。**付録E指摘1是正**：`-WhatIf`分岐は「旧エントリ除去」「エントリ書込（Override/Relationship追加を含む）」の2つの破壊的操作それぞれの直前に個別評価する。`-WhatIf`時はXMLパース検証（構文チェックのみで書込を伴わないため）は実施せず、再Open検証も「変更が発生していないこと」の確認に読み替える。

#### 5.2.3 ContentType / RelationshipType解決設計

未検証値のハードコード禁止（G5）を満たすため、以下の優先順位を持つ解決関数として設計する。

1. `src/ribbon/<ファイル名>.meta.json`が存在する場合：その値をそのまま採用（Export時の実測値）。
2. メタファイルが存在しない場合（対象ブックにリボンXMLパートが一度も存在したことがない）：既定値`application/xml`（OOXML ECMA-376 Part 2 §10.1.2.2.5準拠）を使用。既定値は要件定義書T-08にてExcel実生成値との文字列完全一致を検証済み。

| 判定基準 | customUI.xml (2007) | customUI14.xml (2010+) |
| --- | --- | --- |
| ルート要素名前空間 | `http://schemas.microsoft.com/office/2006/01/customui` | `http://schemas.microsoft.com/office/2009/07/customui` |
| RelationshipType既定値 | `.../2006/relationships/ui/extensibility` | `.../2007/relationships/ui/extensibility` |
| 格納パス | `customUI/customUI.xml` | `customUI/customUI14.xml` |

---

### 5.3 メッセージ管理シート機能

#### 5.3.1 Test-MessageSheet 処理フロー

**付録E指摘2是正**：旧版はTarget Mutex取得からいきなり`Workbooks.Open`へ進んでおり、Excel COMを使用するにもかかわらずExcel自動化Mutex取得（4.2節）・PID差分検知（4.3節）の手順が欠落していた。手順10の「COM解放（3.1節）」は本来PID差分検知を前提とする手続きであり、起点となるPID取得が存在しないまま参照先だけが存在する矛盾があった。以下の表で是正する。

| 手順 | 設計内容 |
| --- | --- |
| 1 | Target Mutex取得（失敗時`61`） |
| 2 | ファイルロック検知（`Read/Read`、失敗時`60`） |
| 3 | **Excel自動化Mutex取得（失敗時、Target Mutex解放後`61`）。3.1節8aの直列化前提はExcel COMを使用する全関数に共通で適用するため、本関数も対象とする** |
| 4 | **`Get-OwnedExcelProcessId -Phase Before`にて`$pidSetBefore`取得** |
| 5 | `Workbooks.Open($Path, $false, $true)`（`ReadOnly=true`） |
| 6 | **`Get-OwnedExcelProcessId -Phase After`にて`$ownedPid`特定（複数件検出時`99`）** |
| 7 | `MessageSheet`存在確認（不在時`51`） |
| 8 | A列書式検証：`^MSG-\d{4}$`（不一致時`52`、該当行全件列挙） |
| 9 | A列重複検査（重複時`53`、該当行2件以上列挙） |
| 10 | B列空欄検査（該当時`54`） |
| 11 | B列255文字超過検査（該当時`55`、実文字数含め列挙） |
| 12 | 7〜11全合格時のみ`0` |
| 13 | `finally`でCOM解放7手順（`$ownedPid`残存確認・強制終了判定を含む）→Excel自動化Mutex解放→Target Mutex解放の順で実行 |

本機能はVBProjectへアクセスしないため`AccessVBOM`チェックの対象外とする設計とする（3.2節・9.1節）。一方でExcel COM自体は使用するため、COMセッション管理（Excel自動化Mutex・PID差分検知）は`Export-VbaProject`等と同一の`ComHelper.ps1`（4.3節）を共通利用する設計とし、実装の二重化を避ける。

#### 5.3.2 VBA側アーキテクチャ設計

グローバル変数排除・エラーハンドラ統一（G7対応）を目的に、以下のクラス構造で設計する。

```mermaid
classDiagram
    class IMessageRepository {
        <<interface>>
        +GetMessage(MessageId) String
        +ClearCache() void
    }
    class IErrorLogger {
        <<interface>>
        +LogError(Source, ErrNumber, ErrDescription) void
    }
    class clsMessageRepository {
        <<PredeclaredId>>
        -m_Cache : Object
        -m_Initialized : Boolean
        +IMessageRepository_GetMessage(MessageId) String
        +IMessageRepository_ClearCache() void
    }
    class clsErrorLogger {
        <<PredeclaredId>>
        +IErrorLogger_LogError(Source, ErrNumber, ErrDescription) void
        -RotateIfExceeds10000() void
    }
    class modMessageAccessor {
        <<StdModule>>
        +GetMessage(MessageId) String
        +ClearMessageCache() void
    }
    class modController {
        <<StdModule>>
        +エントリーポイント
        +最終エラー捕捉・ユーザー通知
    }
    IMessageRepository <|.. clsMessageRepository : Implements
    IErrorLogger <|.. clsErrorLogger : Implements
    modMessageAccessor ..> clsMessageRepository : 委譲(ロジック二重実装禁止)
    clsMessageRepository ..> clsErrorLogger : 例外発生時に委譲
    modController ..> clsErrorLogger : Err.Raiseバブルアップの最終捕捉点
```

詳細設計は8章で扱う。

---

## 6. データ設計

### 6.1 MessageSheetスキーマ設計

| 列 | 項目名 | データ型 | 制約 |
| --- | --- | --- | --- |
| A | MessageID | 文字列 | `MSG-####`（4桁ゼロパディング）、シート内一意、昇順ソート状態を正とする |
| B | MessageText | 文字列 | 最大255文字（`Chr(10)`改行許容）、空文字不可。欠番によりNULL文言を表現 |
| C | Description | 文字列 | 自由記述、開発者向け。エンドユーザー表示には不使用 |

シート名`MessageSheet`固定（設定変更不可のハードコーディング仕様）。ヘッダー行は1行目固定で3列見出しの完全一致を要求、データは2行目開始。

### 6.2 meta.jsonスキーマ設計

**customUI14.xml（2010+）の場合**（保存先`src/ribbon/customUI14.xml.meta.json`）：

```json
{
  "contentType": "application/xml",
  "relationshipType": "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"
}
```

**customUI.xml（2007）の場合**（保存先`src/ribbon/customUI.xml.meta.json`、**付録E指摘11是正・新設例**）：

```json
{
  "contentType": "application/xml",
  "relationshipType": "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility"
}
```

いずれもファイル名は対応するリボンXMLファイル名に`.meta.json`を付与したものとする。生成主体は`Export-RibbonXml`のみ。`Import-RibbonXml`は読み取り専用で参照する（5.2.3節）。

### 6.3 ログデータスキーマ（NDJSON）

**PowerShell側エラーログ**（`logs/<スクリプト名>_<yyyyMMdd>.log`、UTF-8・BOMなし、1行1JSON）

| 項目 | 型 | 内容 |
| --- | --- | --- |
| `timestamp` | string (ISO8601) | 発生日時 |
| `errorCode` | int | 3.5節（要件定義書）エラーコード表の値 |
| `targetPath` | string | 対象ファイルパス |
| `stackTrace` | string | スタックトレース |

**VBA側エラーログ**（`__ErrorLog`シート、退避先`logs/errorlog_archive_<yyyyMMdd_HHmmss>.ndjson`）

| 項目 | 型 | 内容 |
| --- | --- | --- |
| `timestamp` | string | 発生日時 |
| `source` | string | 呼び出し元プロシージャ名 |
| `errNumber` | long | `Err.Number` |
| `errDescription` | string | `Err.Description` |

PowerShell側4項目・VBA側4項目は項目名レベルで意図的に整合させ、両ログを横断解析する際のスキーマ変換コストを排除する設計とする。

### 6.4 ログ保持ローテーション設計（Logger.ps1）

| ローテーション対象 | 判定基準 | アクション |
| --- | --- | --- |
| `logs/*.log`（日次ファイル） | `LastWriteTime`が180日超過（実測タイムスタンプ判定） | 起動時に該当ファイルを削除（T-29） |
| `__ErrorLog`シート | 行数が10,000行（ヘッダ含む）到達 | 最古1,000行を`logs/errorlog_archive_*.ndjson`へ退避後削除・詰め直し（CT-08、VBA側`clsErrorLogger`が自己完結実行） |

設計上の位置づけ：180日保持判定は「静的ファイルの保持期限管理」であり、3.1節の孤立プロセス検知（動的事象を時刻推定で代替することを禁じるG4）とは適用文脈が異なるため矛盾しない（要件定義書付録B-7で明確化済み）。

### 6.5 バックアップ世代管理設計

| 対象 | 保存先 | 世代上限 | 削除規則 |
| --- | --- | --- | --- |
| Excelブック | `backup/<元ファイル名>.<timestamp>.bak` | 50世代（対象ファイル単位） | `Get-ChildItem`実件数が51件到達時、`LastWriteTime`昇順で最古1件のみ削除（FIFO） |
| srcツリー（Export前退避） | `backup/src_snapshot/<timestamp>/` | 同上（退避処理単位） | 同上 |

世代数カウントは経過日数の推定ではなく実件数の実測に基づく（G4）。

---

## 7. エラー処理・終了コード設計

### 7.1 エラーコード一覧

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

### 7.2 終了コード集約規則（ExitCodeResolver設計）

**設計方針**：1回の実行中に複数種のエラー該当事象が発生し得る（例：Import処理で`33`該当と`34`該当が別コンポーネントで同時発生）。全事象はNDJSONへ個別記録し集約による記録欠落を発生させない。一方、呼び出し元へ返す`$LASTEXITCODE`は単一値でなければならないため、`Resolve-FinalExitCode`関数を以下の決定則で設計する。

**優先順位**（表の掲載順が高優先度）：

`10` ＞ `20` ＞ `61` ＞ `60` ＞ `70` ＞ `71` ＞ `31` ＞ `41` ＞ `32` ＞ `33`/`34` ＞ `51` ＞ `52` ＞ `53` ＞ `54` ＞ `55` ＞ `99` ＞ `0`

優先順位の設計根拠：処理を全く開始・完了できなかった事象ほど高優先度、部分的継続が可能な事象ほど低優先度として配置する。`33`と`34`は同一分類（VBA同期・部分スキップ）につき同順位となるため、両方該当時はコード番号が小さい方（`33`）を採用する副次規則を設ける。

**関数設計（擬似シグネチャ）**：

```text
Resolve-FinalExitCode(-DetectedCodes [int[]]) -> [int]
  入力：実行中に記録された該当エラーコードの集合（重複可、順不同）
  出力：優先順位表に基づき確定した単一の終了コード
  例外系：入力が空集合の場合は0を返す
```

本関数は`Private/ExitCodeResolver.ps1`に単一責任として実装し、各公開関数のfinallyブロック末尾で1回だけ呼び出す設計とする。

---

## 8. VBA側詳細設計

### 8.1 インターフェース定義設計

| ファイル | メンバ | 備考 |
| --- | --- | --- |
| `src/interfaces/IMessageRepository.cls` | `Public Function GetMessage(ByVal MessageId As String) As String`; `Public Sub ClearCache()` | 実装を持たない`Implements`専用インターフェース |
| `src/interfaces/IErrorLogger.cls` | `Public Sub LogError(ByVal Source As String, ByVal ErrNumber As Long, ByVal ErrDescription As String)` | 同上 |

`src/interfaces/`は`src/classes/`と物理ディレクトリを分離し、インターフェース定義と実装クラスの依存方向を明示する（実装がインターフェースに依存し、逆方向の依存を持たないことをディレクトリ構造レベルで強制）。

### 8.2 clsMessageRepository設計

| 項目 | 設計内容 |
| --- | --- |
| 属性 | `Implements IMessageRepository`、`Attribute VB_PredeclaredId = True` |
| 状態 | `Private m_Cache As Object`（`CreateObject("Scripting.Dictionary")`後期バインディング）、`Private m_Initialized As Boolean`。いずれも既定インスタンス内にカプセル化され外部から直接参照不可能 |
| `IMessageRepository_GetMessage` | 初回呼び出し時のみ`MessageSheet`全行を`Range.Value2`で一括取得（セル単位ループ禁止）しDictionaryへ格納（初回O(n)、以降O(1)）。未定義IDには`"[UNDEFINED:" & MessageId & "]"`を返す |
| `IMessageRepository_ClearCache` | `Set m_Cache = Nothing`、`m_Initialized = False` |
| 例外処理 | シート読み込み中の例外は`On Error GoTo ErrHandler`で捕捉し`clsErrorLogger.LogError`呼び出し後`Err.Raise`で再送出（局所`MsgBox`禁止） |

`PredeclaredId`はグローバル変数を用いずに`clsMessageRepository.GetMessage(...)`という簡潔な呼び出しを可能にする設計上の要石であり、Export/Importパイプラインを介した`.cls`ファイル先頭Attribute行のテキスト往復に依存する。この前提の保持はCT-07で検証する（8.6節）。

### 8.3 clsErrorLogger設計

| 項目 | 設計内容 |
| --- | --- |
| 属性 | `Implements IErrorLogger`、`Attribute VB_PredeclaredId = True` |
| `IErrorLogger_LogError` | 発生日時・呼び出し元プロシージャ名・`Err.Number`・`Err.Description`を非表示シート`__ErrorLog`へ1件1行で追記。項目名はPowerShell側NDJSON形式（`timestamp`, `source`, `errNumber`, `errDescription`）と整合させる |
| ローテーション | シート行数が10,000行（ヘッダ含む）到達時、最古1,000行を`logs/errorlog_archive_<timestamp>.ndjson`へ退避後削除・詰め直し。判定は行数実カウントに基づく（G4） |
| エラー通知方針 | 全モジュール・クラスは個別に`MsgBox`捕捉せず本クラスへ委譲後、単一エントリーポイント`modController.bas`まで`Err.Raise`でバブルアップさせる。ユーザー向け通知は`modController`が最上位で一元的に行う |

### 8.4 公開関数シグネチャ設計（互換性維持）

| モジュール | 設計内容 |
| --- | --- |
| `modMessageAccessor.bas` | 既存呼び出し元互換のための薄いラッパー`Public Function GetMessage(ByVal MessageId As String) As String`を残置し、内部実装は`clsMessageRepository.GetMessage(MessageId)`へ完全委譲（ロジック二重実装禁止）。`Public Sub ClearMessageCache()`も`clsMessageRepository.ClearCache()`への委譲のみ |
| `modController.bas` | アプリケーション全体の単一エントリーポイント。`clsErrorLogger`からバブルアップした`Err.Raise`の最終捕捉点として、ユーザー向け通知を一元的に実施 |

**付録E指摘10是正**：`modMessageAccessor.bas`・`modController.bas`はいずれも標準モジュール（Type=1）であり、他の標準モジュールと同様`src/modules/modMessageAccessor.bas`・`src/modules/modController.bas`に物理配置する。2.4節ディレクトリ構成表の「Export生成物：`src/modules/`」に包含され、`Export-VbaProject`／`Import-VbaProject`の通常のRemove→Importフロー（5.1.2節、既存Type=1・拡張子.bas一致）で他の標準モジュールと同一に扱う。`clsMessageRepository.cls`・`clsErrorLogger.cls`は`src/classes/`、`IMessageRepository.cls`・`IErrorLogger.cls`は`src/interfaces/`に配置する（8.1節）。

### 8.5 依存関係の設計原則

- `modMessageAccessor` → `clsMessageRepository` → `IMessageRepository`（インターフェースへの依存であり具象実装への直接依存は呼び出し元に露出させない）
- `clsMessageRepository` → `clsErrorLogger`（例外時のみ）
- `modController` → `clsErrorLogger`（最終捕捉点としての一方向依存）
- いずれの依存方向も循環しない設計とする。

### 8.6 特性テスト（Characterization Test）設計対応表

| テストID | 対象 | 検証内容 |
| --- | --- | --- |
| CT-01 | `GetMessage` | 既存MessageID全件について、旧実装（モジュールレベルDictionary）と新実装（`clsMessageRepository`）の戻り値が一致すること |
| CT-02 | `GetMessage` | 未定義ID指定時、`"[UNDEFINED:" & MessageId & "]"`形式が新旧実装で一致すること |
| CT-03 | `GetMessage`キャッシュ | 2回目以降の呼び出しでシートアクセス（`Range.Value2`）が発生しないこと |
| CT-04 | NDJSONログ追記 | 複数プロセス同時追記時にログ行が破損（途中切断・混在）しないこと |
| CT-05 | バックアップ世代管理 | 世代上限到達時に最古世代のみ削除され、他世代・現行ファイルへ影響がないこと |
| CT-06 | `.frx`バイナリ | Export/Import往復後SHA-256が一致するケースで警告ログが出力されないこと |
| CT-07 | `clsMessageRepository`既定インスタンス | Export→Import往復後も`Attribute VB_PredeclaredId = True`行が保持され既定インスタンス呼び出しが可能であること |
| CT-08 | `__ErrorLog`ローテーション | 10,000行到達時に最古1,000行がアーカイブ退避後削除され、行数が9,000〜10,000の範囲に収まること |

---

## 9. 非機能設計

### 9.1 セキュリティ設計（AccessVBOM）

| 手順 | 設計内容 |
| --- | --- |
| 1 | Excelバージョンをレジストリ`HKCU:\...\ClickToRun\Configuration`の`VersionToReport`、またはCOM経由`$excel.Version`から取得 |
| 2 | `HKCU:\Software\Microsoft\Office\<バージョン>\Excel\Security`配下`AccessVBOM`（DWORD）を`Get-ItemProperty`で取得 |
| 3 | `1`以外（値0または未存在）の場合、VBProjectへアクセス試行せず即座に終了コード`10`。トラストセンター設定手順をエラーメッセージへ含める |
| 4 | チェック対象：`Export-VbaProject`・`Import-VbaProject`（2.1節相当機能）のみ。`Export-RibbonXml`・`Import-RibbonXml`（VBProject非アクセス）、`Test-MessageSheet`（VBProject非アクセス）は対象外 |

### 9.2 動作環境互換設計（PowerShell 7.4 / 5.1）

- `PowerShellVersion='5.1'`を`.psd1`の下限として設定し、全`.ps1`/`.psm1`ファイルにおいて三項演算子・パイプライン連鎖`&&`等7.x固有構文を使用しない設計制約を課す。
- CI／手動検証は同一関数群を両ランタイムで順次実行し、期待終了コードの一致を確認する（T-18、T-19）。

### 9.3 性能設計

| 対象 | 設計方針 |
| --- | --- |
| `GetMessage` | 初回呼び出しのみ`Range.Value2`によるバルク取得（O(n)）、以降はDictionary参照のみ（O(1)）。セル単位ループを設計上禁止 |
| ZIP操作 | `ExtractToDirectory`方式を採用せず、`ZipArchiveEntry`単位のストリーム読み書きに統一し一時ファイルI/Oを削減 |

---

## 10. テスト方針

### 10.1 テストレベル構成

| レベル | 対象 | 実施手段 |
| --- | --- | --- |
| ユニット／機能テスト | 5公開関数の正常系・異常系（T-01〜T-31） | 手動またはPesterによる自動化スクリプト |
| 特性テスト | VBA側旧実装→新アーキテクチャの入出力一致（CT-01〜CT-08） | `tests/CharacterizationTests/`配下のPester |
| 非機能テスト | PID残存確認、PS7.4/5.1互換、世代管理、ログ保持 | T-16, T-18, T-19, T-21, T-29 |
| 排他制御テスト | 多重実行・Mutex放棄・パス正規化 | T-20, T-30, T-31 |

### 10.2 テストケーストレーサビリティ

要件定義書4.2節にT-01〜T-31の全31ケースが定義済みであり、本書はこれを設計対象別に再分類する形でトレーサビリティを確保する（各ケースの前提条件・期待結果の原文は要件定義書を正とし、本書での重複記載は行わない）。

| 設計章 | 対応テストケース |
| --- | --- |
| 5.1（VBAソースコード同期） | T-01〜T-06, T-25 |
| 5.2（リボンXML同期） | T-07〜T-10, T-22, T-28 |
| 5.3（メッセージ管理シート） | T-11〜T-14 |
| 4.2（LockManager） | T-20, T-30, T-31 |
| 4.3（ComHelper／PID差分） | T-16 |
| 6.5（バックアップ世代管理） | T-21 |
| 6.4（ログ保持ローテーション） | T-29 |
| 2.2（モジュール自己検証） | T-26 |
| 2.2（ShouldProcess対応） | T-27 |
| 9.2（PS互換） | T-18, T-19 |
| 7.2（終了コード集約規則） | T-23 |
| 8.6（VBA側特性テスト） | CT-01〜CT-08 |
| 3.3（異常系・原本保護） | T-04, T-05, T-09, T-10, T-15, T-17 |

### 10.3 特性テスト実施方針

CT-01〜CT-08は`tests/CharacterizationTests/`配下にPesterテストとして実装し、VBA側のリファクタリング（モジュールレベルDictionary→`clsMessageRepository`）が既存呼び出し元の入出力契約を一切変更しないことを保証する回帰防止網として位置づける。新機能追加時ではなく、既存挙動保持の証跡として運用する。

---

## 11. 残存リスクの引き継ぎ

要件定義書付録Cに明記された残存リスクは、設計上あえて追加対策を講じない項目として本書でも据え置く。

1. **共有端末環境でのPID差分誤検知**：Mutexで直列化されていない第三者プロセスとのタイミング偶発一致により、極めて低確率で終了コード`99`が発生し得る。シングルユーザーデスクトップ環境を前提とする限り実用上のリスクは限定的と判断し受容。RDS等共有端末での運用時は利用者への別途周知を推奨。
2. **PID再利用による強制終了対象誤りの理論的可能性**：OSによる同一PID番号の再割当てタイミングと処理完了タイミングが理論上重複した場合の誤終了リスク。通常運用下でのPID再利用間隔は本処理の実行時間スケールに対し十分に長く、発生確率は無視し得るとして受容。
3. **`.frx`ハッシュ不一致の完全一致非保証**：VBE側の`.frx`再生成仕様上、完全なバイト一致は保証されない。検知・警告のみを行い、不一致自体をエラーとしない設計を意図的に採用。

これらはいずれも「追加実装コストと実運用上の発生確率」を比較した上での意図的な設計判断であり、実装フェーズにおいて対策漏れとして扱わないよう明記する。

---

## 12. 付録：要件定義書トレーサビリティマトリクス

| 要件定義書節 | 本書対応章 |
| --- | --- |
| 1.1 前提環境 | 2.2, 9.2 |
| 1.2 モジュール構成 | 2.2, 2.3 |
| 1.2 手順5（SupportsShouldProcess／-WhatIf） | 2.2, 2.5 |
| 1.3 ディレクトリ構成 | 2.4 |
| 1.4 エクスポート出力形式仕様 | 5.1.5 |
| 2.1.1〜2.1.6 VBAソースコード同期 | 5.1 |
| 2.2.1〜2.2.4 リボンXML同期 | 5.2 |
| 2.3.1〜2.3.3 メッセージ管理シート | 5.3, 6.1, 8章 |
| 3.1 COMプロセス解放 | 4.3 |
| 3.2 セキュリティ設定チェック | 9.1 |
| 3.3 バックアップ・ロールバック | 6.5, 6.4 |
| 3.4 ファイルロック検知 | 4.1（`Test-VbaSrcPorterFileLock`）, 4.2 |
| 3.5 多重実行防止 | 4.2 |
| 3.6 終了コード集約規則 | 7.2 |
| 3.7 エラーコード一覧 | 7.1 |
| 4.1 関数I/O仕様 | 3章 |
| 4.2 テストケース検証マトリクス | 10章 |
| 付録A（v1.0.0→v2.0.0レビュー） | 1.4 |
| 付録B（v2.0.0→v2.1.0是正13件） | 各章に個別反映（本表内で参照） |
| 付録C（残存リスク） | 11章 |
| 付録D（自己評価） | 参照のみ（要件定義書独自の自己評価であり本書とは別体系） |

---

## 付録E：敵対的レビュー指摘事項と是正内容（v1.0.0→v1.1.0）

| No. | 深刻度 | 指摘内容 | 是正内容 |
| --- | --- | --- | --- |
| 1 | 重大 | 5.1.1／5.1.2／5.2.2の処理フロー図に`$PSCmdlet.ShouldProcess`（`-WhatIf`）判定分岐が一切描画されておらず、2.2節手順5（SupportsShouldProcess実装）・T-27（`-WhatIf`時は無変更・終了コード0）との整合が本書内で確認できなかった。 | 2.5節「ShouldProcess／-WhatIf設計」を新設し、判定箇所・代替動作・Mutexとの関係・終了コードとの関係を明文化。3つのフロー図それぞれに`-WhatIf`分岐と代替経路（ログのみ記録）を追加した。 |
| 2 | 重大 | Test-MessageSheet処理フロー（5.3.1）にExcel自動化Mutex取得・PID差分検知（`ownedPid`）の手順が欠落しており、同関数がExcel COMを使用すると明記しながら、手順末尾で参照する「COM解放（3.1節）」の前提（PID取得）が存在しない矛盾があった。 | 5.3.1節の手順表へExcel自動化Mutex取得・PID差分検知（Before/After）を追加し、`Export-VbaProject`等と同一のComHelper（4.3節）を共通利用する設計であることを明記した。 |
| 3 | 重大 | 4.1節Private構成一覧に、3.4節相当のファイルロック検知処理、および6.5節のバックアップ50世代FIFO処理の実装主体（関数）がいずれも定義されておらず、全処理フロー図が参照する重要処理の実装責任者が本書内で特定不能だった。 | `LockManager.ps1`へ`Test-VbaSrcPorterFileLock`、`Logger.ps1`へ`Invoke-BackupRetentionSweep`を新規追加し、責務を明示した。 |
| 4 | 重大 | 1.4節ガードレール反映表でG3（最小権限原則）の参照先を「4.3・6.3」としていたが、4.3はComHelper（PID差分方式）、6.3はログデータスキーマであり、いずれも読み取り専用/排他ロックの区分とは無関係な誤参照だった。 | 参照先を「3.2・4.1」（関数別ファイルロックレベル、`Test-VbaSrcPorterFileLock`設計）へ修正した。 |
| 5 | 重大 | 3.2節Test-MessageSheetの主要エラーコードに`70`/`71`/`99`が含まれていないが、同関数はExcel COM使用ありと明記している以上、Excel起動失敗・Open失敗・PID差分異常が技術的に発生し得る。要件定義書4.1節の表自体に内在する矛盾を無批判に転記していた。 | 3.2節末尾に、要件定義書起点の未解決事項として明示する注記を追加。5.3.1節は解釈上、完全なCOMセッション管理（Excel自動化Mutex・PID差分検知）を適用する設計とした。 |
| 6 | 中 | 2.3節「起動時自己検証シーケンス」がFunctionsToExport整合検証のみを描画し、要件定義書1.1節が定めるモジュール初期化時の実行ポリシー（`Restricted`）検出→終了コード`20`チェックが図・本文いずれにも存在しなかった。 | シーケンス図の先頭へ実行ポリシーチェックを追加し、`Restricted`検出時は`Import-Module`自体を失敗させる設計であることを本文に明記した。 |
| 7 | 中 | 4.2節「取得順序の設計原則」の「（書込系のみ）バックアップ複製」という表現が、3.1節表で「読み出し」に分類される`Export-VbaProject`のsrc_snapshot退避（必須）を暗黙に除外するように読める曖昧さがあった。 | 表現を「（バックアップ複製を伴う操作のみ）」へ変更し、`Export-VbaProject`が対象に含まれる理由を明記した。 |
| 8 | 中 | 4.1節Private構成一覧表に`LockManager.ps1（Mutex経由）｜排他制御｜上記に同じ`という重複行が存在し、6ファイル構成のはずが7行になっていた。 | 重複行を削除し、正しい6ファイル構成の表へ修正した（指摘3の修正と統合実施）。 |
| 9 | 中 | 5.1.2節フロー図で終了コード32（`Err32`）が後続ノードに未接続であり、「その場で処理全体を中断」という本文説明と図の対応が視覚的に不明瞭だった。他の異常系終端も終端形状が不統一だった。 | `Err32`を含む全異常系終端ノードをスタジアム型（終端形状）へ統一し、正常終了ノードとの視覚的整合を取った。 |
| 10 | 中 | `modController.bas`・`modMessageAccessor.bas`の物理配置パス（`src/modules/`配下）が2.4節・8.4節のいずれにも明記されていなかった。 | 8.4節末尾に配置パスと、通常のExport/Import対象として扱われる旨を明記した。 |
| 11 | 軽微 | 6.2節meta.jsonスキーマ例がcustomUI14.xml（2010+）用のみで、customUI.xml（2007）用の対応値の例示がなかった。 | customUI.xml用のRelationshipType値を用いた例を追加した。 |
| 12 | 軽微 | 4.1節ZipXmlHelper.ps1の提供関数一覧に、5.2.3節のContentType/RelationshipType解決処理を担う関数が明示されていなかった。 | `Resolve-RibbonContentType`を追加した（指摘3の修正と統合実施）。 |
| 13 | 軽微 | フロー図の正常終端ノード（`End0`等）はスタジアム型で統一されていたが、異常終端ノード（`Err`系）は矩形のままで終端であることが視覚的に伝わりにくかった。 | 3つのフロー図全体で終端ノード形状を統一した（指摘9の修正と統合実施）。 |

## 付録F：自己評価スコア

| 評価観点 | 配点 | 得点 | コメント |
| --- | --- | --- | --- |
| 網羅性（要件定義書の全機能・非機能要件が設計へ反映されているか） | 20 | 20 | 5公開関数すべてについてMutex・ファイルロック・COMセッション管理・ShouldProcessが一貫して設計され、初期化時チェック（実行ポリシー）も含め要件定義書1〜3章の主要要素を網羅した |
| 無矛盾性（節間・図表間・要件定義書との整合） | 20 | 19 | 4.1節の実装主体欠落（指摘3）、Test-MessageSheetのCOMセッション欠落（指摘2）、G3誤参照（指摘4）等、節間・図表間の矛盾を本版で解消。指摘5（要件定義書4.1節自体の内在矛盾）は本書側では注記による対処に留め、要件定義書側の修正は本書のスコープ外とした点を1点減点の理由とする |
| トレーサビリティ（要件定義書との対応関係の明確さ） | 15 | 15 | 12章マトリクスに1.2節手順5・3.4節の対応関係を追加し、要件定義書の主要節・付録・テストケースいずれも本書内に対応先を持つ状態を維持した |
| 実装可能性（Private関数の責務・シグネチャが実装着手可能な水準まで具体化されているか） | 20 | 18 | 全6 Privateファイルの提供関数と責務を明示。残2点は、`Test-VbaSrcPorterFileLock`と`ComHelper.ps1`側セッション管理との間で「どちらがロック解放の最終責任を持つか」という実装レベルの所有権詳細が本書のスコープ外に留まる点による |
| 可視化品質（図表による理解容易性、図と本文の整合） | 15 | 15 | 3つの処理フロー図に`-WhatIf`分岐・終端形状統一を適用し、本文の設計判断と図が一対一で対応する状態とした |
| テスト可能性（要件定義書テストケース・特性テストとの対応） | 10 | 10 | T-27（`-WhatIf`）・T-01〜T-31・CT-01〜CT-08のいずれも対応する設計章を持つ状態を維持した |
| **合計** | **100** | **97** | 95点の合格基準を満たす |

---

以上。
