<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# Monacaアプリ工房 (Monaca App Store)

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-VSTO%20Add--In-orange.svg)]()
[![License](https://img.shields.io/badge/Trial-Free%20Trial%20Available-brightgreen.svg)]()

---

## 💡 Monacaアプリ工房とは？

> **Excel を、計測・制御・外観検査・データ管理まで一気通貫で担う統合コンソールへ。**  
> 使い慣れた Excel のシート上に手順を記述するだけで、様々な計測器・PLC・カメラ・データベースをダイレクトにコントロールできる次世代 Excel VSTO アドインシリーズです。

**Monacaアプリ工房** は、工場の自動検査、実験室での特性評価、研究開発におけるデータ収集を「誰もが簡単に・素早く」自動化できるように設計された計測制御プラットフォームです。なお、工房名およびブランド名である「 **Monaca** 」は、当工房のマスコットキャラクター（チワワ）に由来します。

VBA マクロのプログラミングや専用ツールの複雑な学習は一切不要です。最大の特徴は、 **マクロ有効ブック（`.xlsm`）ではなく、安全な標準ファイル形式（`.xlsx`）のままでシーケンス実行ボタンを配置・保存・動作できる** こと。企業の厳しいマクロセキュリティ警告や実行ブロックを完全に回避しながら、 **Excel シートのセルにコマンドやパラメータを書き込み、ボタンを押すだけ** で、各種ハードウェアとの通信から測定値のリアルタイム自動集計・トレーサビリティ管理までをセキュアに実行できます。また、ネットワーク系通信製品は **IPv4 / IPv6 デュアルスタック（`::1` / `[::1]:port` / `DualMode` 待受）に標準対応** しています。

```mermaid
flowchart TD
    subgraph Excel ["Microsoft Excel ワークシート (.xlsx) — VBA マクロ不要"]
        Row["[ 実行 ] | Wait(ms) | Command (命令) | Result (取得結果) | Param 1 | Param 2 ..."]
    end

    Excel --> AddIns
    Tools -. 開発支援・仮想検証・事前解析 .-> Excel

    subgraph AddIns ["1. Excel VSTO アドイン製品（4 製品）"]
        direction LR
        Gpib["GpibAddIn\nGPIB 計測器制御"]
        Term["TermAddIn\n汎用通信・PLC・LXI・USBTMC\n(＋選択型 14 拡張)"]
        Vision["VisionAddIn\n外観・画像検査自動化\n(＋選択型 7 拡張)"]
        DB["DBAddIn\nDB 連携・トレーサビリティ\n(＋選択型 9 拡張)"]
    end

    subgraph Tools ["2. 開発支援・通信テスト・シーケンス解析ツール（6 製品）"]
        direction LR
        C2C["c2c (無償)\n仮想 COM＆電文モニター"]
        TermEmu["TermEmulator\n仮想機器＆PLC スレーブ"]
        SeqAn["SeqAnalyzer\n構文検証＆仕様書生成"]
        DbEmu["DbEmulator\n仮想 DB＆方言変換"]
        VisEmu["VisionEmulator\n仮想カメラ＆異常注入"]
        VisaEmu["VisaEmulator\n仮想 GPIB＆IVI VISA 模擬"]
    end
```

---

## ✨ シリーズ共通のコア特長

1. **VBA マクロ完全不要・標準 `.xlsx` 形式での完全動作（革新的セキュリティ）**
   * シート上の「実行」ボタンや「一括実行（Start）」ボタンはアドイン（VSTO）が動的にイベントをバインドするため、 **標準 `.xlsx` 形式のまま保存・配布・実行が可能** です。マクロセキュリティ警告や実行ブロック（MOTW）を完全に回避できます。
2. **セル直結型シーケンス制御 ＆ 測定データ自動展開**
   * シート上の指定セルから手順枠をワンクリック自動生成し、単発実行・一括連続実行を直感的に切り替え可能。波形や多点計測値・DB 抽出結果の 2 次元配列もセル範囲へ高速展開します。
3. **入力規則（ドロップダウン）連動 ＆ お好みスタイル保存**
   * コマンド定義の選択肢を Excel の「データの入力規則」へ自動適用して入力ミスを防止。現場標準の色・罫線・列幅をテンプレート保存できます。
4. **統一された操作体系とプラグイン選択購入モデル**
   * 全製品で共通の UI 設計・リボン構成・データフォーマットを採用。`TermAddIn`・`VisionAddIn`・`DBAddIn` では必要なプロトコル・検査機能・DB アドオンのみを選択導入でき、画面も選択中の機能のみを表示するシンプル設計です。
5. **多言語 UI 対応（日英切替）＆ 設定変更履歴の自動記録**
   * 日本語／英語／OS 自動判別をワンクリック切替可能。設定変更前後の差分はログへ自動記録され、現場のトレーサビリティ確保に貢献します。

---

## 🔌 製品ラインナップ

### 1. Excel VSTO アドイン製品

※ `TermAddIn`（全 14 拡張）・`VisionAddIn`（全 7 拡張）・`DBAddIn`（全 9 拡張）の各エクステンション一覧および個別リポジトリへのリンクは、それぞれの Excel VSTO アドイン製品ページ内で詳しくご案内しています。

| ステータス | 製品名 | 対象インターフェース / 機能分類 | 試用 | 主な用途・特徴 | 詳細 |
| :---: | :--- | :--- | :---: | :--- | :---: |
| **公開中** | **GpibAddIn** | **GPIB (IEEE-488)**<br>標準 VISA / CONTEC / Interface / デバッグ対応 | **10分間試用可** | DMM・オシロスコープ・電源・電子負荷等の自動測定・データ収集 | [詳細を見る](https://github.com/Monaca-App/GpibAddIn) |
| **公開中** | **TermAddIn** | **シリアル・ネットワーク・PLC・LXI・USBTMC 総合通信**<br>本体基盤 ＋ 選択購入型 14 拡張 | **10分間試用可** | RS-232C・Telnet・主要 5 種 PLC・LXI 6 拡張・USBTMC（USB 計測器）を VISA 不要で統合制御 | [詳細を見る](https://github.com/Monaca-App/TermAddIn) |
| **公開中** | **VisionAddIn** | **検査工程・外観自動化**<br>本体基盤 ＋ 選択購入型 7 拡張 | **10分間試用可** | QR/バーコード・7 セグ・OCR・LED 色判定・外観検査・寸法計測・AI 推論、エビデンス画像自動貼付 | [詳細を見る](https://github.com/Monaca-App/VisionAddIn) |
| **公開中** | **DBAddIn** | **データベース連携・トレーサビリティ**<br>本体基盤 ＋ 選択購入型 9 拡張 | **10分間試用可** | 規格マスタ取得、測定値・波形・画像の DB 自動登録、DPAPI 認証、LAN 断絶時 DPAPI 暗号化 XML 退避・自動再送 | [詳細を見る](https://github.com/Monaca-App/DBAddIn) |

### 2. 開発支援・通信テスト・シーケンス解析ツール

実機ハードウェアが手元にないノート PC 環境や、管理者権限が制限された社内 PC 環境でも、シーケンスの事前開発・構文チェック・異常系テスト・仕様書自動生成を完結できる公式支援ツール群です。

| 分類 | ツール名 | 対応モード / 機能 | 提供状況 | 主な用途・特徴 | 詳細 |
| :---: | :--- | :--- | :---: | :--- | :---: |
| **シリアル・LAN 中継** | **c2c** | 仮想 COM ペア / 8 ピン結線 / TCP・UDP 中継＆電文モニター | **無償提供** | ドライバ・管理者権限・再起動一切不要。`TermAddIn` ポート選択へ自動連携し HEX/ASCII をリアルタイム監視 | [詳細を見る](https://github.com/Monaca-App/c2c) |
| **仮想機器・PLC 模擬** | **TermEmulator** | 10 通信モード / 12 種プロトコル仮想スレーブ / 異常注入 / 自動モック | **公開中**<br>*(10分間試用可)* | SCPI プリセット、遅延・無応答・破損注入、ログからの 1 クリック自動モック生成、`TermAddIn` ライセンス共用 | [詳細を見る](https://github.com/Monaca-App/TermEmulator) |
| **構文検証・仕様書化** | **SeqAnalyzer** | 3 ペイン GUI / CLI・複数ファイル依存解析・多言語 `.Md` 生成 | **公開中**<br>*(10分間試用可)* | 構文エラー・必要拡張 DLL＆ライセンス有効性の一括プリフライト検証、Mermaid フロー図付き多言語仕様書自動生成 | [詳細を見る](https://github.com/Monaca-App/SeqAnalyzer) |
| **DB 変換・仮想模擬** | **DbEmulator** | 8 動作モード / 仮想 DB / SQL 方言変換 / Access ブリッジ / 障害注入 | **公開中**<br>*(10分間試用可)* | 本番 DB 不要の内蔵仮想 DB、異種 DB 方言変換、32/64bit Access・ODBC 分離ブリッジ、`DBAddIn` 退避キュー検証 | [詳細を見る](https://github.com/Monaca-App/DbEmulator) |
| **仮想カメラ・異常注入** | **VisionEmulator** | 7 動作モード / 5 種合成ワーク / 6 大光学異常注入 / 混同行列評価 | **公開中**<br>*(10分間試用可)* | 実機カメラ不要で LED・7 セグ・QR・基板・OCR 映像を配信し光学異常を注入、見逃し率 0% 回帰ベンチマーク | [詳細を見る](https://github.com/Monaca-App/VisionEmulator) |
| **仮想 GPIB・VISA 模擬** | **VisaEmulator** | ハイブリッド IVI VISA 16 API / 仮想 GPIB 計測器 / 異常注入 / SRQ 発火 | **公開中**<br>*(10分間試用可)* | 実機 GPIB・NI-VISA 不要。互換 DLL＋NamedPipe で `GpibAddIn` の標準 VISA 接続・REN/LLO/DCL/IFC/GET/SPL をリアルタイム検証 | [詳細を見る](https://github.com/Monaca-App/VisaEmulator) |

### 3. 統合インストーラー（一括導入・更新ツール）

複数の AddIn・拡張・開発支援ツールをまとめて導入したい場合は、本リポジトリの **`store\publish`**（[`./publish/`](https://github.com/Monaca-App/store/tree/main/publish)）に展開されている統合インストーラー **`MonacaTotalInstaller`** をご利用ください。必要な製品をチェックボックスで選択するだけで、依存関係（本体 ➔ 拡張 ➔ Excel アドイン）を自動解決して一括インストール／最新化／アンインストールできます。

* **配布場所**: [`./publish/`](https://github.com/Monaca-App/store/tree/main/publish)（実行本体: [`MonacaTotalInstaller.exe`](https://github.com/Monaca-App/store/raw/main/publish/MonacaTotalInstaller.exe) ＋ `ja-JP\` 日本語リソース）
* **操作説明書**: [MonacaTotalInstaller 操作説明書](./Manual/MonacaTotalInstaller操作説明書.Md)

---

## 📦 主要製品シリーズ詳細

計測器・PLC 制御に「目視外観検査」「データベース連携」「事前構文・仮想検証」を組み合わせることで、製造・評価ラインの **上流から下流まで一気通貫の自動化** を実現します。

```mermaid
flowchart LR
    Pre["事前検証\n(SeqAnalyzer)"] -. "構文・DLL・ライセンス確認\n多言語仕様書(.Md)生成" .-> QR
    QR["1. 製品 QR 読取\n(VisionAddIn)"] --> DB1["2. 規格マスタ取得\n(DBAddIn)"]
    DB1 --> MEAS["3. 電気計測・PLC 制御\n(GpibAddIn / TermAddIn)"]
    MEAS --> VIS["4. LED 色・外観判定\nエビデンス画像貼付\n(VisionAddIn)"]
    VIS --> DB2["5. 合否・波形・画像登録\n(DBAddIn ＋ オフライン退避)"]
```

### 1. Excel VSTO アドイン製品（4 製品）

* **GpibAddIn（GPIB 機器制御・自動計測） — 公開中**  
  電子計測の標準 GPIB（IEEE-488）に対応。標準 VISA（NI-VISA / Keysight IO Libraries / `VisaEmulator` 自動連携）・CONTEC / Interface ボード切替、実機不要のデバッグ模擬モード、複数台接続＆機能特化 CSV のハイブリッド運用、生成 AI 向けマクロ定義プロンプトを備えます。  
  👉 [GpibAddIn の詳細・取扱説明はこちら](https://github.com/Monaca-App/GpibAddIn)
* **TermAddIn（シリアル・ネットワーク・PLC・LXI・USBTMC 総合通信） — 公開中**  
  .NET マネージド基盤により Excel 32bit / 64bit 双方で VISA 不要動作。共通基盤 Core 全 64 コマンドと、**PLC 5 種・汎用通信 2 種・LAN/LXI 6 種・USB 計測器（USBTMC）1 種の全 14 エクステンション** を選択導入できます。  
  👉 [TermAddIn の詳細・全 14 エクステンション一覧はこちら](https://github.com/Monaca-App/TermAddIn)
* **VisionAddIn（検査工程・外観自動化） — 公開中**  
  撮像・AE/AWB/AF 固定・正規化 ROI 管理・合否枠付き Excel 自動貼付を本体基盤へ集約し、**Read（Barcode / 7Seg / Ocr）・Inspect（Color / Inspect / Measure）・AI（ONNX 推論）の全 7 エクステンション** を選択導入できます（カメラ未接続でもテスト画像入力モードで検証可能）。  
  👉 [VisionAddIn の詳細・全 7 エクステンション一覧はこちら](https://github.com/Monaca-App/VisionAddIn)
* **DBAddIn（データベース連携・トレーサビリティ） — 公開中**  
  共通 15 コマンド・Windows DPAPI 暗号化プロファイル（平文パスワード禁止）・Read-Only ガード・監査 SHA-256 ハッシュ・LAN 断絶時 DPAPI 暗号化 XML 退避キュー（Store & Forward）を本体基盤へ集約し、**Local 3 種・RDB 4 種・Analytics 2 種の全 9 エクステンション** を選択導入できます。  
  👉 [DBAddIn の詳細・全 9 エクステンション一覧はこちら](https://github.com/Monaca-App/DBAddIn)

### 2. 開発支援・通信テスト・シーケンス解析ツール（6 製品）

* **[c2c](https://github.com/Monaca-App/c2c)**（無償提供）: ドライバ不要の仮想 COM ヌルモデム＆Ethernet 中継・HEX/ASCII リアルタイム電文モニター。
* **[TermEmulator](https://github.com/Monaca-App/TermEmulator)**（公開中）: 全 10 通信モード・12 種プロトコル仮想スレーブ・異常注入・ログからの 1 クリック自動モック生成。
* **[SeqAnalyzer](https://github.com/Monaca-App/SeqAnalyzer)**（公開中）: 複数ファイル横断の構文チェック、必要拡張 DLL＆ライセンス一括プリフライト検証、Mermaid 図付き多言語仕様書（`.Md`）自動生成。
* **[DbEmulator](https://github.com/Monaca-App/DbEmulator)**（公開中）: 本番 DB 不要の内蔵仮想 DB、異種 DB 間 SQL 方言ブリッジ、32/64bit Access・ODBC 分離ワーカー、6 大障害注入。
* **[VisionEmulator](https://github.com/Monaca-App/VisionEmulator)**（公開中）: 実機カメラ不要の 5 種合成ワーク配信、6 大光学異常リアルタイム注入、混同行列ベンチマーク＆自動回帰パック生成。
* **[VisaEmulator](https://github.com/Monaca-App/VisaEmulator)**（公開中）: 実機 GPIB・NI-VISA 不要のハイブリッド IVI VISA 仮想 GPIB 計測器（16 API 互換 DLL ＋ NamedPipe）、4 台プリセット、REN/LLO/DCL/IFC/GET/SPL 制御、SRQ 発火＆異常注入。

---

## 🚀 将来拡張ロードマップ（企画・検討中）

公開中シリーズの先を見据え、 **通常 PC 完結型** と **拡張ボード・専用アダプタ連携型** の 2 軸でさらなる機能拡張を企画・検討しています。

### 1. 通常 PC 完結型（追加ボード不要・標準 LAN / USB / Bluetooth）

| カテゴリ | 候補エクステンション | 主な対応仕様・機能 | 想定ユースケース |
| :--- | :--- | :--- | :--- |
| **計測器・通信補完** | **`TermAddIn_SSH`** | SSH-2（対話シェル・単発 Exec）＋ SFTP・DPAPI 認証 | Telnet 禁止環境での組込み Linux・Raspberry Pi・ネットワーク機器・検査サーバ自動化 |
| **スマート FA・IT 連携** | **`TermAddIn_OPCUA`** | OPC UA Client（Read / Write / Browse / Subscription） | ベンダー横断のスマートファクトリー設備・最新 PLC・産業用ロボット連携 |
| | **`TermAddIn_HTTP` / `MQTT`** | REST API / JSON / Webhook、MQTT v3.1.1 / v5.0 | 社内 MES・クラウド連携、異常時の Teams / Slack 自動通知、IoT ブローカー購読 |
| | **`TermAddIn_Siemens` / `EtherNetIP`** | Siemens S7 プロトコル、EtherNet/IP (CIP) | 外資系工場・輸出向け設備の海外主要 PLC 制御 |
| | **`TermAddIn_SNMP`** | SNMP v1 / v2c / v3（Get / Walk / Set / Trap） | ネットワーク機器・UPS・インテリジェント PDU・環境監視装置の自動試験 |
| **無線・IoT 計測** | **`TermAddIn_BLE`** | Bluetooth Low Energy（GATT Client / Notify）・SPP | 無線温湿度計・電力ロガー・IoT センサからのリアルタイムデータ収集 |

### 2. 拡張ボード・専用アダプタ連携型（FA ライン・車載評価・高信頼システム向け）

| 候補製品・拡張 | 対象インターフェース・用途 | 対応予定・対応可能メーカー例 |
| :--- | :--- | :--- |
| **`DIOAddIn`** | **絶縁デジタル入出力（DIO）**<br>リレー切替、治具クランプ制御、ワーク検出、シグナルタワー点灯 | CONTEC（`API-DIO`）、Interface（`GPG-2000`）、NI（`NI-DAQmx`）、Advantech（`DAQNavi`）、ADLINK、MCC 等 |
| **`AIOAddIn`** | **アナログ入出力（A/D・D/A・DAQ）**<br>多点電圧・電流・温度・歪みリアルタイムロギング、アナログ波形出力 | CONTEC（`API-AIO`）、Interface（`GPG-3100/3300`）、NI（`NI-DAQmx`）、Advantech（`DAQNavi`）、LabJack 等 |
| **`TermAddIn_CAN`** | **車載・産業バス（CAN / CAN-FD / LIN）**<br>車載 ECU 評価、EV バッテリ（BMS）監視、モータ制御基板試験、DBC 物理値変換 | PEAK-System（`PCAN-Basic`）、Kvaser（`CANlib`）、CONTEC（`API-CAN`）、Vector（`XL Driver`）、IXXAT 等 |

### 3. 実機なし検証・シミュレータ対応方針（全シリーズ共通）

今後の全製品においても **「実機ハードウェアが手元にない環境でも机上で動作確認・10 分間試用ができること」** を共通方針とします。GPIB 系は内蔵オフライン模擬・`VisaEmulator`、ネットワーク系は `TermEmulator`・`c2c`、外観検査はテスト画像入力・`VisionEmulator`、DB 連携は SQLite・`DbEmulator`、拡張ボード・CAN 系もメーカー公式デモデバイスおよび内蔵仮想シミュレータで実機なし試用に対応します。

---

## 💻 動作環境 (シリーズ共通)

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須ランタイム** | .NET Framework 4.8 ／ Visual Studio 2010 Tools for Office Runtime (VSTO ランタイム) |
| **必須ドライバー** | ・ **GpibAddIn**: 標準 VISA（NI-VISA / Keysight IO Libraries 等）または CONTEC API-GPIB / Interface GPC-4304 等（デバッグモード・`VisaEmulator` 利用時は不要）<br>・ **TermAddIn / VisionAddIn / DBAddIn**: 外部専用ドライバー不要（各拡張の 32/64bit 制約詳細は各製品ページ参照） |

---

## 🎁 試用条件・ライセンス方針

> [!IMPORTANT]
> **ライセンス未配置・無効時の試用動作（10 分間の期間限定試用モード）**  
> ライセンスファイルがない場合、または無効な場合は、導入前の動作確認にいつでも利用できる **10 分間の試用モード** として動作します。  
> * **Excel アドイン**: アドイン起動から **10 分間の期間限定版** として動作し、10 分超過後は未保有機能のコマンド実行をスルー（結果セルへ `"NOP"` 転記・初回のみ案内通知）します。  
> * **スタンドアロン起動**: **10 分間の期間限定版** として動作し、10 分経過後に通知を表示して通信を停止・操作をロックします。

* **柔軟な料金プラン**: 一括購入（買い切り）に加え、月額・週額サブスクリプションをご用意（Stripe 決済対応）。
* **ライセンス配信メールと迷惑メール対策**: ご購入後のライセンスファイル・案内メールは送信元 **「sales@monaca-app-store.com」** より配信されます。迷惑メールフォルダをご確認いただくか、事前に受信許可をお願いいたします。
* **完全なファイル互換性**: 試用環境で作成した Excel シーケンスシート（`.xlsx`）も、ライセンス有りの本番 PC へ移行すればそのまま制限なく自動実行できます。

---

## ❓ よくある質問（Q&A・トラブル早見表）

### Q1. インストーラーがたくさんありますが、どれを入れればいいですか？
**A.** 迷った場合は、本リポジトリの [`publish/`](https://github.com/Monaca-App/store/tree/main/publish) フォルダに展開されている統合インストーラー **`MonacaTotalInstaller`**（[`publish/MonacaTotalInstaller.exe`](https://github.com/Monaca-App/store/raw/main/publish/MonacaTotalInstaller.exe)）を使ってください。必要な AddIn（Vision / DB / Term / GPIB）やエミュレータをチェックボックスで選んで一括インストールでき、GitHub リポジトリから最新インストーラーを検索・自動取得することもできます。単体製品だけ導入したい場合は各製品の `.msi` を個別実行しても構いません。

### Q2. 実機（カメラ・計測器・PLC・DB サーバー）が手元になくても試せますか？
**A.** はい、**すべて実機なしで動作確認できます**。
* **VisionAddIn**: `VisionEmulator`（仮想カメラ・合成ワーク・異常注入）
* **DBAddIn**: `DbEmulator` またはローカル SQLite
* **TermAddIn**: `TermEmulator`（シリアル / TCP / PLC / LXI 模擬）または `c2c`（仮想 COM ポート）
* **GpibAddIn**: 本体内蔵の **軽量オフライン模擬モード**（例：`--profile=ADCMT_7461A_Sim`）または **`VisaEmulator`**（ハイブリッド IVI VISA 仮想 GPIB 計測器）

### Q3. サンプル Excel を開いたのに「スタート」や「起動」ボタンが押せません。
**A.** Excel の保護ビュー（または旧版サンプルに残存する ActiveX コントロールのブロック）が働いています。現行版では **ActiveX 非依存のセル内ハイパーリンク方式** を標準採用しているため、保護ビュー解除（「編集を有効にする」）のみで即座に動作します。旧版 ActiveX ブックをお使いの場合は、リボンの「スタイル適用 / ボタン整列」からワンクリックで新方式へ一括移行できます。
1. シート上部の黄色いバーで **「編集を有効にする」** → **「コンテンツの有効化」** をクリックしてください。
2. ダウンロードしたファイルの場合は、Excel を閉じてファイルのプロパティから **「許可する（ブロック解除）」** にチェックを入れて開き直してください。

### Q4. シート上の起動ボタンに書く `--profile=...` とは何ですか？
**A.** **「どの機器・カメラ・DB の設定を使って起動するか」をシートから自動指定するオプション**です（全 4 AddIn 共通仕様）。プロファイル名だけを書けば `Desktop\Monaca\<製品名>\<名前>.xml` を自動検索し、`.xml` パスを直接指定することもできます（インプロセス・外部 `.exe` 両対応）。

### Q5. `Setting.xml` とプロファイル XML（`Desktop\Monaca\<製品名>\*.xml`）の違いは？
**A.** **プロファイル XML** はカメラ ROI・接続先・通信条件などラインや機器ごとに共有する設定、**`Setting.xml`** は画面表示状態や現在選択中のプロファイル名など PC 個別の状態を保存します。

### Q6. 「基本設定」と「詳細設定」の使い分けは？
**A.** 最初は **基本設定（主要項目）だけ** で動作します。タイムアウト微調整・再接続バックオフ・高度なフィルタ係数などは代表的な推奨値がデフォルトで入っているため、現場でのチューニング時のみ「詳細設定」を開いてください。

### Q7. 開発 PC で作った設定やサンプルを、別の現場 PC へ丸ごと移行できますか？
**A.** はい。**現場 PC 移行パック（`.monacapack.zip`）**（`MonacaMigrationPackService`）により、全 4 AddIn のプロファイル XML・シーケンス CSV・テンプレート Excel を 1 つの ZIP へ安全に一括エクスポート／インポートできます。なお、DPAPI 暗号化済みの DB 接続パスワードは別 PC で復号できないため、移行先 PC で再入力してください。

### Q8. シーケンス全体の実行時間が長いのですが、どこが遅いか調べられますか？
**A.** はい。**シーケンス実行時間プロファイラ（`SequenceStepProfiler`）** により各ステップの所要時間（ms）と上位ボトルネックを抽出し、Excel 上でヒートマップ色分け可視化できます。

### 導入時につまずきやすいトラブル早見表

| よくある症状 | まず確認すること | 解決策 |
| :--- | :--- | :--- |
| Excel の起動・スタートボタンが反応しない | 保護ビュー（または旧版 ActiveX ブロック） | 黄色いバーで「編集を有効にする」、またはファイルプロパティで「ブロック解除」。旧版 ActiveX ブックはリボンの「スタイル適用 / ボタン整列」から新方式へ一括移行可能。 |
| `--profile=XXX` を書いたのに読み込まれない | XML の配置場所とファイル名 | `Desktop\Monaca\<製品名>\XXX.xml` に配置されているか確認（または `.xml` パスを指定）。 |
| サンプル CSV を開いたら文字化けした | 文字コード | サンプル `.csv` は **Shift-JIS（BOM なし）** 仕様です。Shift-JIS 指定で開いてください。 |
| 接続テストは通るのにシーケンスでタイムアウトする | 待ち時間・終端文字 | Term は改行コード（CR/LF）と HEX ログを確認。GPIB は「⏱ タイミング分析」で推奨 `Wait(ms)` を確認。 |
| DB へ登録したはずのデータが見当たらない | 退避キュー状態・トランザクション | 退避キューバッジが 1 件以上ならオフライン退避中（復旧後に再送）。`Db_BulkInsertRange` でエラー時は全件ロールバックされます。 |
| 別 PC へ `.monacapack.zip` を移したら DB 接続できない | DPAPI 暗号化パスワード | 仕様どおり保護されているため、移行先 PC の DB プロパティ画面でパスワードを再入力して保存してください。 |

---

## ⚠️ 商標・名称に関する免責事項

「Monaca」の名称は当工房のマスコットキャラクター（チワワ）に由来するものであり、当工房（Monacaアプリ工房）および本サイト・本リポジトリで公開している製品群は、類似の名称を持つ以下のプロジェクト、製品、およびサービスとは一切関係がありません。

* 富士通株式会社の次世代プロセッサ「[FUJITSU-MONAKA](https://global.fujitsu/ja-JP/technology/research/fujitsu-monaka)」
* アシアル株式会社のアプリ開発プラットフォーム「[Monaca](https://ja.monaca.io/)」

---

## 📄 ライセンス & サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](./README.md)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: GitHub の Issue または各製品ページのお問い合わせ窓口までお気軽にご連絡ください。

※ その他、記載されている会社名、製品名、サービス名などは各社の商標または登録商標です。
