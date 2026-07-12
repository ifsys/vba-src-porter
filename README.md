# vba-src-porter
VBAソースコード（.bas/.cls/.frm/.frx）、リボンUI（customUI/14.xml）、およびメッセージ管理シートをExcelブック（.xlsm/.xlam）と統合同期・検証するPowerShellモジュール。 VBEに依存しない外部ソースコード管理を実現し、Git等のVCSによるバージョン管理、差分比較、CI/CDパイプラインとの連携を強力に支援します。 単一プロセス排他制御（名前付きMutex）や決定論的PID差分によるExcel COM解放の保証、二重化されたバックアップ・ロールバック機能を備え、安全かつ確実なVBA開発の自動化運用を提供します。
