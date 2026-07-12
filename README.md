# vba-src-porter

Excelブック（`.xlsm` / `.xlsb` / `.xlam`）と外部テキストリソース（VBAソースコード、customUI XML、メッセージ管理シート）の双方向同期・検証を行うPowerShellモジュール。

---

## 概要 (Overview)

`vba-src-porter` は、VBE（Visual Basic Editor）に依存しないExcel開発・保守プロセスの構築を支援するCLIモジュールです。  
VBAソースコード（`.bas`, `.cls`, `.frm`, `.frx`）、リボンUI定義（`customUI/customUI.xml`, `customUI14.xml`）、およびメッセージ管理シートをコード管理体系に組み込み、Git等のバージョン管理システム（VCS）やCI/CDパイプラインとの円滑な連携を実現します。

---

## 主な機能 (Key Features)

- **3大リソースの一括同期・検証**
  - **VBAソースコード**: モジュール・クラス・フォームのインポート/エクスポートおよび構文・差分検証。
  - **リボンUI (OOXML)**: Zip/OOXML直接操作による `customUI.xml` / `customUI14.xml` の抽出・注入およびXMLスキーマ検証。
  - **メッセージ管理シート**: 定義シート（多言語対応メッセージ等）のCSV/JSON相互変換および構造検証。
- **決定論的プロセス管理**
  - 単一プロセス排他制御（名前付き `Mutex`）により同時実行競合を回避。
  - 実行前後のプロセスPID差分計測と決定論的COM解放（`ReleaseComObject`＋安全なプロセス強制終了）により、孤立 `EXCEL.EXE` の発生を極限まで排除。
- **データ保護・安全性**
  - 支持動作（`-WhatIf`, `-Confirm` / `SupportsShouldProcess`）に完全対応。
  - 処理実行前の自動多世代バックアップ（デフォルト50世代FIFO）と自動ロールバック機能。

---

## 動作環境 (Requirements)

- **OS**: Windows 10 / Windows 11 (64-bit推奨)
- **PowerShell**: PowerShell 7.4 (Core) / Windows PowerShell 5.1
- **Excel**: Microsoft 365 / Excel 2019 / Excel 2016 (デスクトップ版)
- **VBE設定**: 「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」が有効であること

---

## インストール (Installation)

```powershell
# モジュールのインポート
Import-Module .\src\vba-src-porter.psd1 -Force

```

---

## クイックスタート (Quick Start)

### 1. Excelブックからリソースをエクスポート（抽出）

```powershell
Export-VbaSrcPorter -Path "C:\Projects\App.xlsm" -OutputDir "C:\Projects\src" -Verbose

```

### 2. 外部リソースをExcelブックへインポート（注入）

```powershell
Import-VbaSrcPorter -Path "C:\Projects\App.xlsm" -SourceDir "C:\Projects\src" -Backup

```

### 3. リソースの整合性・構造検証（ドライラン）

```powershell
Test-VbaSrcPorter -Path "C:\Projects\App.xlsm" -SourceDir "C:\Projects\src" -WhatIf

```

---

## 期待されるディレクトリ構造 (Directory Structure)

```text
Projects/
├── App.xlsm                # 対象Excelブック
└── src/                    # 抽出・注入ソースディレクトリ
    ├── vba/                # VBAソースコード
    │   ├── M_Main.bas
    │   ├── C_Logger.cls
    │   └── F_Dialog.frm
    ├── ribbon/             # リボンUI定義
    │   ├── customUI.xml
    │   └── customUI14.xml
    └── config/             # メッセージ・設定定義
        └── messages.json (または messages.csv)

```

---

## セキュリティと注意事項 (Security & Safety)

1. **VBEオブジェクトモデルへの信頼**
インポート/エクスポートの実行には、Excelの [セキュリティ センター] > [マクロの設定] にて「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にする必要があります。
2. **バイナリリソース（.frx）の扱い**
UserForm等のバイナリ部分（`.frx`）を含む場合は、Git等でLFS管理または適切に除外ルールを設定してください。

---

## ライセンス (License)

[MIT License](https://www.google.com/search?q=LICENSE)
