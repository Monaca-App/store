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

VBA マクロのプログラミングや専用ツールの複雑な学習は一切不要です。最大の特徴は、 **マクロ有効ブック（`.xlsm`）ではなく、安全な標準ファイル形式（`.xlsx`）のままでシーケンス実行ボタンを配置・保存・動作できる** こと。企業の厳しいマクロセキュリティ警告や実行ブロックを完全に回避しながら、 **Excel シートのセルにコマンドやパラメータを書き込み、ボタンを押すだけ** で、各種ハードウェアとの通信から測定値のリアルタイム自動集計・トレーサビリティ管理までをセキュアに実行できます。また、ネットワーク系通信製品（`TermAddIn` 各 TCP/UDP 拡張・`TermEmulator`・`c2c`）は **IPv4 / IPv6 デュアルスタック（`::1` / `[::1]:port` / `DualMode` 待受）に標準対応** しています。

```mermaid
flowchart TD
    subgraph Excel ["Microsoft Excel ワークシート (.xlsx) — VBA マクロ不要"]
        Row["[ 実行 ] | Wait(ms) | Command (命令) | Result (取得結果) | Param 1 | Param 2 ..."]
    end

    Excel --> Gpib["【 GpibAddIn (公開中) 】\nGPIB (IEEE-488) 計測器・電源制御\nCONTEC / Interface 対応"]
    Excel --> Term["【 TermAddIn (公開中) 】\nシリアル・ネットワーク・PLC・LXI 総合通信基盤"]
    Excel -. 公開予定 .-> PlannedAddIns
    Tools -. 開発支援・仮想検証・事前解析 .-> Excel

    subgraph TermPublished ["TermAddIn 公開中エクステンション群（全 13 種・選択購入型）"]
        direction LR
        T_PLC["PLC・産業バス (5種)\nModbus / Melco / MelcoMC / Omron / Keyence"]
        T_Gen["汎用通信 (2種)\nComm (RS-232C) / Telnet"]
        T_LXI["LAN・LXI 計測器 (6種・VISA不要)\nLxiRaw / LxiVxi11 / LxiHiSlip / LxiEvent / LxiSync / LxiMulti"]
    end
    Term --> TermPublished

    subgraph PlannedAddIns ["公開予定 Core Add-In 群（本体基盤 ＋ 機能別・DB 別独立アドオン）"]
        direction LR
        Vision["【 VisionAddIn (設計中) 】\n外観・画像検査自動化\nBarcode / Color / Inspect / 7Seg / Ocr / Measure / AI"]
        DB["【 DBAddIn (設計中) 】\nデータベース連携・トレーサビリティ\nSQLite / SqlServer / PostgreSQL / MySQL / Oracle / Access / ODBC"]
    end

    subgraph Tools ["公式コンパニオン・開発支援ツール群"]
        direction LR
        C2C["【 c2c (無償公開) 】\nドライバ不要 仮想COM＆電文モニター"]
        TermEmu["【 TermEmulator (公開中) 】\n仮想機器＆12種プロトコル仮想スレーブ"]
        SeqAn["【 SeqAnalyzer (設計中) 】\n構文・DLL・ライセンス検証＆多言語仕様書(.Md)生成"]
    end
```

---

## ✨ シリーズ共通のコア特長

1. **VBA マクロ完全不要・標準 `.xlsx` 形式での完全動作（革新的セキュリティ）**
   * シート上の「実行」ボタンや「一括実行（Start）」ボタンは、アドイン（VSTO）が動的にイベントをバインドして制御します。
   * ワークブック内に VBA マクロコードを一切埋め込まないため、 **標準の `.xlsx`（マクロ無効ブック）形式のままで保存・配布・実行が可能** です。
   * 昨今の Windows / Excel 環境で厳格化されている「マクロセキュリティ警告」「マクロの無効化ブロック（MOTW / Mark of the Web）」を完全にクリアし、社内ネットワークや現場でも安心してシートを共有・運用できます。
2. **セル直結型シーケンス制御**
   * シート上の指定セルを起点として、実行ボタン・待機時間・コマンド・結果・パラメータ枠をワンクリックで自動生成。
   * 個別ステップの「単発実行」と、上から順に一気に流す「一括連続実行（Start）」を直感的に使い分けられます。
3. **測定データのリアルタイム・自動セル展開**
   * 機器から取得したデータは指定の結果セルへ即座に書き込み。波形データや多点計測値、DB 抽出結果などの二次元配列データも、セル範囲へ自動展開されます。
4. **入力規則（ドロップダウン）の自動連動**
   * コマンド定義に設定された選択肢（レンジ設定や測定モード等）が、Excel の「データの入力規則」としてセルへ自動適用され、入力ミスを防ぎます。
5. **お好みスタイルの保存＆テンプレート化**
   * セルの背景色、罫線、フォント、列幅などをカスタマイズした上で「スタイル保存」を行えば、次回以降も現場標準のデザインでシーケンスを作成できます。
6. **統一された操作体系とプラグイン選択購入モデル**
   * `GpibAddIn`・`TermAddIn` はもちろん、公開予定の `VisionAddIn`・`DBAddIn` および将来の拡張製品まで、すべて共通の UI 設計・リボン構成・データフォーマットを採用。必要な機能・プロトコル・DB アドオンのみを選択導入できます。
7. **多言語 UI 対応（グローバル運用）**
   * 画面表示言語を「日本語」「英語」「自動判別（OS 設定準拠）」からいつでもワンクリックで切り替え可能。海外拠点や外国人エンジニアが在籍する測定現場でもスムーズに運用できます。
8. **設定変更履歴の自動記録（安心設計・トレーサビリティ）**
   * 通信パラメータや環境設定を変更して保存した際、変更前後の内容がログファイルへ自動記録されます。ログの保存先やファイル名は画面メニュー（`[設定]` ➔ `[エラー履歴...]` 等）から自由に変更でき、設定ミスの防止や検査ラインのトレーサビリティ確保に貢献します。

---

## 🔌 製品ラインナップ

### 1. Excel VSTO アドイン製品（Core Add-Ins）

| ステータス | 製品名 | 対象インターフェース / 機能分類 | ライセンス未配置時の試用 | 主な用途・特徴 | リンク |
| :---: | :--- | :--- | :---: | :--- | :---: |
| **公開中** | **GpibAddIn** | **GPIB (IEEE-488)**<br>CONTEC / Interface 対応 | **常時試用可**<br>*(10分間試用可)* | デジタルマルチメータ、オシロスコープ、直流安定化電源、電子負荷などの自動測定・データ収集 | [詳細を見る](https://github.com/Monaca-App/GpibAddIn) |
| **公開中** | **TermAddIn** | **シリアル・ネットワーク・PLC・LXI 総合通信基盤**<br>基本通信エンジン＋選択購入型 13 拡張連携 | **常時試用可**<br>*(10分間試用可)* | Excel 上から多様な通信プロトコル・PLC・LAN 計測器を VISA 不要で統合制御 | [詳細を見る](https://github.com/Monaca-App/TermAddIn) |
| **公開予定**<br>*(設計中)* | **VisionAddIn**<br>*(＋ 機能別 7 アドオン)* | **検査工程・外観自動化基盤**<br>`Barcode` / `Color` / `Inspect` / `7Seg` / `Ocr` / `Measure` / `AI` | **常時試用可予定**<br>*(10分間試用可)* | 必要な検査機能だけを選択導入。QR/バーコード読取、LED 点灯色判定、7 セグ OCR、部品有無・寸法計測、エビデンス画像自動貼付 | [詳細を見る](https://github.com/Monaca-App/VisionAddIn) |
| **公開予定**<br>*(設計中)* | **DBAddIn**<br>*(＋ DB 別 9 アドオン)* | **データベース連携・トレーサビリティ基盤**<br>`SQLite` / `SqlServer` / `PostgreSQL` / `MySQL` / `Oracle` / `Access` / `ODBC` 等 | **常時試用可予定**<br>*(10分間試用可)* | 必要な DB アドオンだけを選択導入。規格マスタ自動取得、測定値・波形・画像の DB 自動登録、LAN 断絶時のローカル SQLite 自動退避・復旧時再送 | [詳細を見る](https://github.com/Monaca-App/DBAddIn) |

### 2. TermAddIn 通信エクステンション（公開中 全 13 種）

`TermAddIn` は機能ドメイン単一 DLL（`ExtAnalysis`）アーキテクチャを採用しており、冒頭構成図の **3 グループ（PLC・産業バス 5 種／汎用通信 2 種／LAN・LXI 計測器 6 種）** から、現場で必要な通信規格のエクステンションのみを選択購入・組み合わせて利用できます。

#### ① PLC・産業バス（5 種）

| エクステンション名 | 対象プロトコル / 仕様 | 主な対象機器・用途 | リンク |
| :--- | :--- | :--- | :---: |
| **Modbus エクステンション**<br>(`TermAnalysis.Modbus`) | Modbus RTU / Modbus ASCII / Modbus TCP | 各種 PLC、温調器、インバータ、電力計、各種産業用センサの保持/入力レジスタ読出・書込 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_Modbus) |
| **MELSEC 計算機リンク**<br>(`TermAnalysis.Melco`) | 三菱電機 MELSEC 計算機リンク<br>(形式 1 〜 形式 5、高水準コマンド対応) | MELSEC-Q / L / iQ-R / A / FX シリーズとのビット・ワードデバイス一括読出・書込・サムチェック自動検証 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_Melco) |
| **MELSEC MC プロトコル**<br>(`TermAnalysis.MelcoMC`) | 三菱電機 MELSEC MC プロトコル<br>(QnA 互換 3E フレーム・TCP/IP バイナリ) | MELSEC-Q / L / iQ-R シリーズ CPU・Ethernet 直結での高速ワード・ビット一括読出・書込 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_MelcoMC) |
| **FINS / Sysmac**<br>(`TermAnalysis.Omron`) | オムロン FINS プロトコル (UDP / TCP)<br>& シリアル HostLink 上位リンク | オムロン SYSMAC CS / CJ / CP / NJ / NX シリーズの DM / CIO / WR / HR / EM 一括読出・書込 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_Omron) |
| **KV 上位リンク**<br>(`TermAnalysis.Keyence`) | キーエンス KV 上位リンク通信<br>(Ethernet TCP/UDP 8501・RS-232C) | キーエンス KV-8000 / 7500 / 5500 / 5000 / 3000 / Nano シリーズの DM / EM / MR / R 一括読出・書込 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_Keyence) |

#### ② 汎用通信（2 種）

| エクステンション名 | 対象プロトコル / 仕様 | 主な対象機器・用途 | リンク |
| :--- | :--- | :--- | :---: |
| **Comm エクステンション**<br>(`TermAnalysis.Comm`) | RS-232C, RS-422, RS-485, UART<br>(USB 仮想 COM ポート対応) | シリアル通信計測器、電子天秤、バーコードリーダー、組込みマイコン評価基板、検査治具コントローラ | [詳細を見る](https://github.com/Monaca-App/TermAddIn_Comm) |
| **Telnet エクステンション**<br>(`TermAnalysis.Telnet`) | Telnet (RFC 854 準拠), TCP 生ソケット | ネットワークスイッチ、ルーター、組込み Linux 機器、Ethernet コントローラへのコマンド対話・ログ収集 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_Telnet) |

#### ③ LAN・LXI 計測器（6 種・VISA 不要）

| 分類 | エクステンション名 | 対象プロトコル / 仕様 | 主な対象機器・用途 | リンク |
| :--- | :--- | :--- | :--- | :---: |
| **基本通信** | **LxiRaw エクステンション**<br>(`TermAnalysis.LxiRaw`) | SCPI Raw Socket (TCP 5025 等), IEEE 488.2 バイナリブロック *(mDNS/XML 同梱)* | LAN 対応 DMM・電源・オシロスコープの最も手軽な VISA レス自動計測・波形取得 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiRaw) |
| **基本通信** | **LxiVxi11 エクステンション**<br>(`TermAnalysis.LxiVxi11`) | VXI-11 (ONC RPC / Portmapper 111 / XDR), 帯域外 STB・Clear・Trigger・Lock | LXI Core 必須計測器、GPIB-LAN ゲートウェイ、帯域外ステータス監視・排他ロック制御 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiVxi11) |
| **基本通信** | **LxiHiSlip エクステンション**<br>(`TermAnalysis.LxiHiSlip`) | HiSLIP (TCP 4880 / 同期・非同期 2ch), LXI 1.6 TLS 2.0 暗号化 | 最新世代の高速計測器による大容量波形転送、非同期 SRQ・厳格ロック制御 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiHiSlip) |
| **LXI 拡張** | **LxiEvent エクステンション**<br>(`TermAnalysis.LxiEvent`) | LXI Event Messaging (UDP 224.0.23.159:5044 / TCP), LXI Event Logs | ハードウェア配線なしでの複数機器 LAN イベント同期トリガ・イベントログ時系列収集 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiEvent) |
| **LXI 拡張** | **LxiSync エクステンション**<br>(`TermAnalysis.LxiSync`) | IEEE 1588 PTPv2 時刻同期監視, Timestamped Data 整列, Wired Trigger Bus (WTB) | 複数計測器の PTP 同期確認、未来時刻指定の一斉トリガ、WTB (`LXI0`〜`LXI7`) 制御 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiSync) |
| **運用拡張** | **LxiMulti エクステンション**<br>(`TermAnalysis.LxiMulti`) | マルチ LXI 計測器 同時セッション・エイリアス管理・並列クエリ | 電源＋DMM＋オシロ等の複数 LAN 計測器の一括接続・一斉トリガ・並列自動測定 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiMulti) |

### 3. 開発支援・通信テスト・シーケンス解析ツール（Companion Tools）

実機ハードウェアが手元にないノート PC 環境や、管理者権限が制限された社内 PC 環境でも、シーケンスの事前開発・構文チェック・異常系テスト・仕様書自動生成を完結できる公式支援ツール群です。

| 分類 | ツール名 | 対応モード / 機能 | 提供状況 | 主な用途・特徴 | リンク |
| :---: | :--- | :--- | :---: | :--- | :---: |
| **シリアル・LAN 中継** | **c2c** | **ドライバ不要 仮想ヌルモデム・Ethernet 中継＆通信モニター**<br>仮想 COM ペア / 8 ピン結線 / TCP・UDP 中継 | **無償提供** | カーネルドライバ・管理者権限・OS 再起動一切不要。`TermAddIn` シリアル 5 ドメインのポート選択に自動連携し、HEX / ASCII 電文をリアルタイム監視・CSV 保存 | [詳細を見る](https://github.com/Monaca-App/c2c) |
| **仮想機器・PLC 模擬** | **TermEmulator** | **汎用仮想デバイス＆マルチベンダ PLC スレーブ・エミュレータ**<br>全 10 通信・プロキシ / 12 種プロトコル仮想スレーブ / 異常注入 / 自動モック | **公開中**<br>*(10分間試用可)* | SCPI 標準 5 プリセット、汎用ルール＆7 種チェックサム自動応答、遅延・無応答・破損の異常系テスト、通信ログからの 1 クリック自動モック生成、および既存 `TermAddIn_*.License` 共用対応の 12 種仮想スレーブを提供 | [詳細を見る](https://github.com/Monaca-App/TermEmulator) |
| **構文検証・仕様書化** | **SeqAnalyzer** | **シーケンスファイル解析＆多言語仕様書 (`.Md`) 自動生成ツール**<br>GUI（3 ペイン・D&D 対応） / CLI デュアル構成・CSV / TSV / `.xml`（キャッシュ）・複数ファイル分割構成対応 | **設計中**<br>*(公開予定)* | 各エクステンション DLL の文法定義を動的ロードし、複数ファイル横断の構文チェック・ **必要エクステンション導入有無＆ライセンス有効性の一括検査** 、および Mermaid フロー図付き多言語仕様書（統合 1 冊／`INDEX.md` 分割リンク・日英併記）の完全オフライン自動生成を提供 | [詳細を見る](https://github.com/Monaca-App/SeqAnalyzer) |
| **DB 変換・仮想模擬** | **DbEmulator** | **データベース・インタフェース変換＆仮想 DB エミュレータ**<br>全 8 モード / PG・MySQL・TDS・HTTP・Pipe 受付 / SQL 方言変換 / Access 相互ブリッジ / 6 大障害注入 | **設計中**<br>*(公開予定)* | 本番 DB 不要の内蔵仮想 DB（4 種標準プリセット）と異種 DB 間のプロトコル／SQL 方言リアルタイム変換を提供。32/64bit Access・ODBC ワーカー分離、`DBAddIn` 退避キュー検証、および既存 `DBAddIn_*.License` 全 9 種との相互共用に対応 | [詳細を見る](https://github.com/Monaca-App/DbEmulator) |
| **仮想カメラ・異常注入** | **VisionEmulator** | **仮想カメラ・映像生成＆光学異常注入エミュレータ**<br>全 7 モード / HTTP MJPEG・Folder・Pipe 出力 / 5 種合成ワーク / 6 大光学異常注入 / 混同行列ベンチマーク | **設計中**<br>*(公開予定)* | 実機カメラ・仮想ドライバ不要で LED / 7 セグ / QR / 基板 / OCR 合成映像を配信し、露出・ぼけ・ズレ・欠陥をリアルタイム注入。既存 `VisionAddIn_*.License` 全 7 種と共用した見逃し率 0% 回帰ベンチマークを提供 | [詳細を見る](https://github.com/Monaca-App/VisionEmulator) |

※ 各個別製品・ツールの詳細な取扱説明や最新リリースのダウンロードについては、上記リンクより各公開リポジトリをご確認ください。

---

## 📦 主要製品・公開予定シリーズ詳細

### 🥇 GpibAddIn（GPIB 機器制御・自動計測） — 公開中

電子計測のスタンダードである **GPIB（IEEE-488）** インターフェースに対応した主力アドインです。

* **VBA マクロ不要・標準 `.xlsx` 形式での完全動作**: シート上の実行ボタンや一括実行（Start）はアドイン側から動的に制御されるため、マクロ実行ブロックやセキュリティ警告を完全回避できます。
* **マルチベンダー対応**: メイン画面のメニュー（`[環境設定...]` ➔ `[CONTEC]` または `[Interface]`）から、CONTEC 製ボード（`CGPIB.dll`）および Interface 製ボード（`GPC4304.dll`）をワンクリックで切り替え可能。
* **動作シミュレーションモード**: 実機や GPIB ボードが手元にない開発用 PC でも、`[環境設定...]` ➔ `[Debug]` を有効にすることでドライバー DLL のインストール不要で安全にシーケンス作成・UI 連携テストが可能。
* **完全なファイル互換性**: ライセンスの無い PC（試用環境・ノート PC 等）で作成した Excel シーケンスシートも、ライセンス有りの本番測定 PC へ持っていけばそのまま制限なく自動測定を実行可能。
* **複数台接続＆機能特化 CSV のハイブリッド混在運用**:
  * **複数台接続**: 同じ計測器を複数台つなぐ場合は、CSV ファイルを台数回読み込ませるだけで自動的に `01`〜 の連番が付与され、個別アドレス指定で並行制御が可能。
  * **機能特化型 CSV**: 1 台の計測器に対し、電圧測定用・電流測定用など機能特化した複数 CSV を同一アドレスで併用可能（例: `POWER_MAIN_01`、`DMM_VOLT_01` & `DMM_FREQ_01`、`DMM_VOLT_02` の混在運用）。
* **マクロスクリプト (CSV) ＆生成 AI 連携**: 機器コマンド仕様は可読性の高い CSV で定義。計測器マニュアルからマクロ定義を自動生成できる生成 AI 指示書プロンプトも同梱。

👉 **[GpibAddIn の取扱説明・ダウンロードはこちら](https://github.com/Monaca-App/GpibAddIn)**

---

### 🥈 TermAddIn（シリアル・ネットワーク・PLC・LXI 総合通信制御） — 公開中

Excel ワークシート上からプログラミング（VBA）不要で、シリアル通信、ネットワーク対話、産業用 PLC、および LAN（LXI 規格）計測器制御を包括的に自動化できる総合通信アドインです。内部アーキテクチャとして、.NET マネージド通信基盤に基づく **「全 13 通信ドメイン（PLC 5 種・汎用 2 種・LXI 6 種）」** と **「共通基盤機能（Core）」** を備え、Excel 32bit / 64bit 環境で完全動作します。

#### ① PLC・産業バス（5 種）
1. **Modbus（`Modbus`）**: RTU / ASCII / TCP 対応。`Modbus_Open` / `Close` / `Mode` / `Read`（FC03・FC04） / `Write`（CRC-16 / LRC / MBAP 自動付与）。温調器・インバータ・電力計・各種 PLC 向け。
2. **MELSEC 計算機リンク（`Melco`）**: 三菱電機 MELSEC-Q / L / iQ-R / A / FX の形式 1〜5 全サポート。`Melsec_ReadWord` / `WriteWord` / `ReadBit` / `WriteBit` / `Loopback` / 低水準 `P1s`〜`P5s`。
3. **MELSEC MC プロトコル（`MelcoMC`）**: QnA 互換 3E フレーム（TCP/IP バイナリ）による高速 Ethernet 直結。`Mc_Open` / `Close` / `Mode` / `ReadWord` / `WriteWord` / `ReadBit` / `WriteBit` / `Send` / `Receive`。
4. **OMRON FINS / Sysmac（`Omron`）**: FINS/UDP・FINS/TCP（自動ノード通知）・シリアル HostLink 対応。`Fins_Open` / `Close` / `Mode` / `ReadWord` / `WriteWord` / `ReadBit` / `WriteBit` / `Send` / `Receive`。
5. **KEYENCE KV 上位リンク（`Keyence`）**: Ethernet TCP/UDP 8501・RS-232C シリアル対応（自動 `CR`/`CQ`・データサフィックス・`E0`〜`E6` エラー自動検証）。`Kv_Open` / `Close` / `Mode` / `ReadWord` / `WriteWord` / `ReadBit` / `WriteBit` / `Send` / `Receive`。

#### ② 汎用通信（2 種）
6. **COM ポートシリアル（`Comm`）**: RS-232C / RS-422 / RS-485 / UART / 仮想 COM 対応。`Com_Open` / `Close` / `Mode` / `Send` / `SendFile` / `WaitPrompt`（アイドルリセット型タイムアウト＆分岐対応）。
7. **Telnet / TCP 生ソケット（`Telnet`）**: RFC 854 準拠および生 TCP ソケット。`Telnet_Open` / `Close` / `Mode`（NVT IAC フィルタ） / `Send` / `SendFile` / `WaitPrompt`。

#### ③ LAN・LXI 計測器（6 種・VISA 不要）
外部 VISA ドライバ（NI-VISA / Keysight IO Libraries 等）や Bonjour を一切使わず、OS・.NET 標準機能のみで LXI 計測器を制御できます。
* **基本通信 3 拡張**: `LxiRaw`（SCPI Raw Socket 5025 ＋ IEEE 488.2 バイナリブロック）、`LxiVxi11`（VXI-11 / ONC RPC ＋ 帯域外 STB・Lock・Trigger）、`LxiHiSlip`（HiSLIP 4880 / 同期・非同期 2ch / TLS 2.0）
* **LXI 拡張・運用 3 拡張**: `LxiEvent`（LAN Event Messaging & Event Logs）、`LxiSync`（IEEE 1588 PTPv2 同期監視・未来時刻トリガ・WTB 制御）、`LxiMulti`（複数 LXI 計測器の同時セッション・並列クエリ統括）
* **共通標準機能（各拡張へ無償同梱）**: mDNS 自動機器スキャン、LXI XML 識別情報取得（HTTP / HTTPS）、Web UI 起動、`TermEmulator` 連携、仕様書 PDF からのコマンド CSV 自動生成 AI プロンプト

#### 🛠️ 共通基盤機能群（`Core`）＆ 実機なし仮想検証（`c2c` / `TermEmulator`）
* **共通基盤（全 64 コマンド）**: データ抽出・タイムスタンプ（`Set_Data`, `Time_Stamp`）、変数・演算・サブルーチン・ループ（`Param_*`, `Call`, `Loop`/`Next`）、二次元配列操作（`Array_*`）、条件分岐・Excel 操作（`Judge`, `Jump`, `Excel_*`, `Ext_Call`）、ファイル入出力（`Read_File`, `Write_File`）。
* **実機なし検証連携**: 無償ツール **[c2c](https://github.com/Monaca-App/c2c)** （ドライバ不要仮想 COM ペア＆リアルタイム電文モニター）および **[TermEmulator](https://github.com/Monaca-App/TermEmulator)** （12 種プロトコル仮想スレーブ・異常注入・1 クリック自動モック）により、実機ゼロでも本番同一のシーケンス検証が完結します。

👉 **[TermAddIn の機能詳細・取扱説明はこちら（公開中）](https://github.com/Monaca-App/TermAddIn)**

---

### 🥉 公開予定・設計中シリーズ（外観自動化・DB 連携・シーケンス解析）

計測器・PLC 制御に「目視外観検査」「データベース連携」「事前構文・ライセンス検証」を組み合わせることで、製造・評価ラインの **上流から下流まで一気通貫の自動化** を実現します。

```mermaid
flowchart LR
    Pre["事前検証\n(SeqAnalyzer)"] -. "構文・DLL・ライセンス確認\n多言語仕様書(.Md)生成" .-> QR
    QR["1. 製品 QR 読取\n(VisionAddIn_Barcode)"] --> DB1["2. 規格マスタ取得\n(DBAddIn)"]
    DB1 --> MEAS["3. 電気計測・PLC 制御\n(GpibAddIn / TermAddIn)"]
    MEAS --> VIS["4. LED 色・7セグ判定\nエビデンス画像貼付\n(VisionAddIn)"]
    VIS --> DB2["5. 合否・波形・画像登録\n(DBAddIn ＋ オフライン退避)"]
```

#### ① `VisionAddIn`（検査工程・外観自動化：本体 ＋ 機能別独立アドオン 7 種）

撮像・AE/AWB/AF 固定・ROI 管理・Excel 自動貼付を担う本体基盤と、必要な検査機能だけを選択導入できる 7 つの独立アドオンで構成します（内蔵テスト画像入力モードによりカメラ未接続 PC でも全機能を検証可能）。

| 区分 | 本体 / アドオン名 | 同梱コマンド | 主な機能・用途 | リンク |
| :---: | :--- | :--- | :--- | :---: |
| **本体** | **`VisionAddIn`** | `Cam_Open` / `Close` / `Capture` / `PasteToCell` / `SetROI` | ライブプレビュー、AE/AWB/AF 固定、ROI 管理、アノテーション描画、Excel セル自動貼付 | [詳細を見る](https://github.com/Monaca-App/VisionAddIn) |
| **Read** | **`VisionAddIn_Barcode`** | `Vis_ReadBarcode` | QR / DataMatrix / Code128 / JAN 等の 1D・2D コード読取 | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_Barcode) |
| **Read** | **`VisionAddIn_7Seg`** | `Vis_Read7Seg` | 通信ポートを持たない旧型計測器・温調器の 7 セグメント数値読取 | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_7Seg) |
| **Read** | **`VisionAddIn_Ocr`** | `Vis_Ocr` | 液晶表示・製品銘板・ロット印字の文字認識（日英対応） | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_Ocr) |
| **Inspect** | **`VisionAddIn_Color`** | `Vis_CheckColor` | HSV 色空間による LED 点灯色（赤/緑/青/黄/白/消灯）・点滅周期判定 | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_Color) |
| **Inspect** | **`VisionAddIn_Inspect`** | `Vis_CheckPresence`, `Vis_DiffCheck` | テンプレートマッチングによる部品有無・極性判定、良品マスター差分比較 | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_Inspect) |
| **Inspect** | **`VisionAddIn_Measure`** | `Vis_MeasureDim` | 事前校正スケール（mm/px）に基づく 2 点間距離・外径・面積・傾き計測 | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_Measure) |
| **AI** | **`VisionAddIn_AI`** | `Vis_OnnxInfer` | ONNX Runtime による外観良品／不良品 AI 推論・異常検知 | [詳細を見る](https://github.com/Monaca-App/VisionAddIn_AI) |

#### ② `DBAddIn`（データベース連携・トレーサビリティ：本体基盤 ＋ DB 別独立アドオン 9 種）

共通 14 コマンド・Windows DPAPI 暗号化プロファイル（シート平文パスワード禁止）・Read-Only ガード・監査 SHA-256 ハッシュ・LAN 断絶時のローカル SQLite 退避キュー（Store & Forward）を本体基盤へ集約し、利用する DB ごとに独立アドオンを選択導入できます。

| 区分 | 本体 / アドオン名 | 対象データベース / 接続方式 | 主な用途・特徴 | リンク |
| :---: | :--- | :--- | :--- | :---: |
| **本体基盤** | **`DBAddIn`** *(無償同梱)* | 共通 14 コマンド・DPAPI・Read-Only・退避キュー | 規格 `Db_Lookup`、ノーコード `Db_InsertRow`/`Upsert`、2 次元配列展開、BLOB 保存、冪等再送 | [詳細を見る](https://github.com/Monaca-App/DBAddIn) |
| **Local** | **`DBAddIn_SQLite`** | SQLite（WAL モード） | サーバ不要のローカル単体ロギング、オフライン現場、試用・デモ環境 | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SQLite) |
| **Local** | **`DBAddIn_ODBC`** | 汎用 ODBC | IBM Db2 / SAP HANA / Firebird / 社内独自 DB への汎用ブリッジ | [詳細を見る](https://github.com/Monaca-App/DBAddIn_ODBC) |
| **Local** | **`DBAddIn_Access`** | Microsoft Access（`.accdb` / `.mdb`） | 既存製造現場の Access 資産連携・段階的移行支援 | [詳細を見る](https://github.com/Monaca-App/DBAddIn_Access) |
| **RDB** | **`DBAddIn_SqlServer`** | SQL Server / Express / LocalDB | 国内工場標準・Windows AD 統合認証対応の基幹トレーサビリティ連携 | [詳細を見る](https://github.com/Monaca-App/DBAddIn_SqlServer) |
| **RDB** | **`DBAddIn_PostgreSQL`** | PostgreSQL（＋ TimescaleDB） | オープンソース標準 RDB・JSONB 柔軟格納・時系列拡張対応 | [詳細を見る](https://github.com/Monaca-App/DBAddIn_PostgreSQL) |
| **RDB** | **`DBAddIn_MySQL`** | MySQL / MariaDB | 中小製造業・Web 連携・組込み系検査システム向け | [詳細を見る](https://github.com/Monaca-App/DBAddIn_MySQL) |
| **RDB** | **`DBAddIn_Oracle`** | Oracle Database（マネージド単体 DLL） | 大手製造業・半導体工場の基幹 MES 連携（Oracle Client 導入不要） | [詳細を見る](https://github.com/Monaca-App/DBAddIn_Oracle) |
| **Analytics** | **`DBAddIn_DuckDB`** | DuckDB | 大量波形・CSV・Parquet ファイルの超高速集計・分析 | [詳細を見る](https://github.com/Monaca-App/DBAddIn_DuckDB) |
| **Analytics** | **`DBAddIn_InfluxDB`** | InfluxDB（Line Protocol / Flux） | 温度・電圧・振動などの長時間時系列ロギング・Grafana 可視化連携 | [詳細を見る](https://github.com/Monaca-App/DBAddIn_InfluxDB) |

#### ③ `SeqAnalyzer`（シーケンス解析＆多言語仕様書自動生成ツール）

| 機能領域 | 対応仕様・特徴 |
| :--- | :--- |
| **入力形式・分割構成** | 手書き CSV / TSV（Shift-JIS・UTF-8 自動判別）、シーケンスキャッシュ `.xml`、および複数ファイル分割構成（依存グラフ自動解決・`seq-project.json`） |
| **構文・環境プリフライト** | 各エクステンション DLL の文法定義（`ISequenceGrammarProvider`）を動的ロードし、構文エラー・循環呼び出し・ファイル横断 `Open`/`Close` ペア・ **必要エクステンション導入有無＆RSA-2048 ライセンス有効性** を一括検証 |
| **多言語 `.Md` 自動生成** | Mermaid フローチャート・引数説明付きステップ表を含む仕様書を完全オフラインで自動生成（日本語 / 英語 / 日英併記・統合 1 冊／`INDEX.md` 分割リンク出力対応） |
| **提供形態** | 3 ペイン GUI ツール（D&D 入力・エラー行ジャンプ・ライブプレビュー）および CI / バッチ向けヘッドレス CLI のデュアル構成 |

👉 **[SeqAnalyzer の製品紹介トップページはこちら（設計中）](https://github.com/Monaca-App/SeqAnalyzer)**

---

## 🚀 将来拡張ロードマップ（企画・検討中）

公開予定シリーズの先を見据え、 **通常 PC 完結型** と **拡張ボード・専用アダプタ連携型** の 2 軸でさらなる機能拡張を企画・検討しています。

### 1. 通常 PC 完結型（追加ボード不要・標準 LAN / USB / Bluetooth）

| カテゴリ | 候補エクステンション | 主な対応仕様・機能 | 想定ユースケース |
| :--- | :--- | :--- | :--- |
| **計測器・通信補完** | **`TermAddIn_USBTMC`** | USBTMC Rev 1.0 / USB488（WinUSB 直接制御・VISA 不要） | USB 接続 DMM・オシロ・電源の軽量自動計測（GPIB / LAN / USB / Serial 4 大 I/F 制覇） |
| | **`TermAddIn_SSH`** | SSH-2（対話シェル・単発 Exec）＋ SFTP・DPAPI 認証 | Telnet 禁止環境での組込み Linux・Raspberry Pi・ネットワーク機器・検査サーバ自動化 |
| **スマート FA・IT 連携** | **`TermAddIn_OPCUA`** | OPC UA Client（Read / Write / Browse / Subscription） | ベンダー横断のスマートファクトリー設備・最新 PLC・産業用ロボット連携 |
| | **`TermAddIn_HTTP` / `MQTT`** | REST API / JSON / Webhook、MQTT v3.1.1 / v5.0 | 社内 MES・クラウド連携、異常時の Teams / Slack 自動通知、IoT ブローカー購読 |
| | **`TermAddIn_Siemens` / `EtherNetIP`** | Siemens S7 プロトコル、EtherNet/IP (CIP) | 外資系工場・輸出向け設備の海外主要 PLC 制御 |
| | **`TermAddIn_SNMP`** | SNMP v1 / v2c / v3（Get / Walk / Set / Trap） | ネットワーク機器・UPS・インテリジェント PDU・環境監視装置の自動試験 |
| **無線・IoT 計測** | **`TermAddIn_BLE`** | Bluetooth Low Energy（GATT Client / Notify）・SPP | 無線温湿度計・電力ロガー・IoT センサからのリアルタイムデータ収集 |

### 2. 拡張ボード・専用アダプタ連携型（FA ライン・車載評価・高信頼システム向け）

| 候補製品・拡張 | 対象インターフェース・用途 | 対応予定・対応可能メーカー例 |
| :--- | :--- | :--- |
| **`DIOAddIn`** | **絶縁デジタル入出力（DIO）**<br>リレー切替、治具クランプ制御、ワーク検出、シグナルタワー点灯 | CONTEC（`API-DIO`）、Interface（`GPG-2000`）、NI（`NI-DAQmx`）、Advantech（`DAQNavi`）、ADLINK、Measurement Computing（MCC）、ライフトロン、アドバネット、ヒューマンデータ 等 |
| **`AIOAddIn`** | **アナログ入出力（A/D・D/A・DAQ）**<br>多点電圧・電流・温度・歪みリアルタイムロギング、アナログ波形出力 | CONTEC（`API-AIO`）、Interface（`GPG-3100/3300`）、NI（`NI-DAQmx`）、Advantech（`DAQNavi`）、MCC、ADLINK、LabJack、Keysight USB DAQ 等 |
| **`TermAddIn_CAN`** | **車載・産業バス（CAN / CAN-FD / LIN）**<br>車載 ECU 評価、EV バッテリ（BMS）監視、モータ制御基板試験、DBC 物理値変換 | PEAK-System（`PCAN-Basic`）、Kvaser（`CANlib`）、CONTEC（`API-CAN`）、Vector（`XL Driver`）、IXXAT、Intrepid、ESD、Softing、汎用 SLCAN アダプタ 等 |

### 3. 実機なし検証・シミュレータ対応方針（全シリーズ共通）

今後の全製品においても **「実機ハードウェアが手元にない環境でも机上で動作確認・10 分間試用ができること」** を共通方針とします。ネットワーク系は `TermEmulator`・ローカルモックサーバ、外観検査はテスト画像入力モード、DB 連携はローカル SQLite、拡張ボード・CAN 系もメーカー公式デモデバイス（CONTEC デモデバイス、Kvaser / Vector 仮想 CAN バス等）および内蔵仮想シミュレータで実機なし試用に対応します。

> ※ 上記ロードマップの優先順位や仕様は現場からのご要望・フィードバックに応じて柔軟に調整します。ご要望の機器・プロトコルがございましたら、GitHub Issue またはお問い合わせ窓口よりお気軽にお寄せください。

---

## 💻 動作環境 (シリーズ共通)

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須ランタイム** | .NET Framework 4.8<br>Visual Studio 2010 Tools for Office Runtime (VSTO ランタイム) |
| **必須ドライバー** | ・ **GpibAddIn** : 各メーカーのデバイスドライバー（CONTEC API-GPIB / Interface GPC-4304 等）<br>　※動作シミュレーションモード利用時はメーカー提供ドライバーのインストールも不要<br>・ **TermAddIn** : 外部専用ドライバー不要（.NET 標準マネージド通信基盤により完全動作。実機なしの仮想 COM 折り返しテストも無償ツール [c2c](https://github.com/Monaca-App/c2c) によりカーネルドライバー不要で実行可能） |
| **必要権限** | 各種デバイスドライバーのインストールおよび実行権限（GpibAddIn 等の物理ボード実機通信時のみ） |

> [!NOTE]
> **Excel 32bit / 64bit 環境におけるドライバー制約事項（製品別対称記述）**
> * **GpibAddIn**:
>   * **シミュレーション（Debug モード）**: 物理ドライバー DLL をロードしないため、Excel 32bit 環境 / Excel 64bit 環境のいずれでも完全動作します（実機への物理送受信・物理割り込みは非再現）。
>   * **CONTEC 製（`CGPIB.DLL`）**: Excel 32bit 環境では完全動作。Excel 64bit 環境での実機通信には CONTEC 公式の 64bit 対応ドライバー（API-GPIB x64）の導入が必須となります。
>   * **Interface 製（`gpc4304.dll`）**: Excel 32bit 環境では完全動作。Interface 製ライブラリは 32bit 専用（サポート終了）のため Excel 64bit 環境からは直接ロードできません（実機自動測定時は Excel 32bit 環境での運用が必須）。
> * **TermAddIn**:
>   * .NET Framework 標準のマネージド通信コンポーネント（`System.IO.Ports` / `System.Net.Sockets`）を採用しているため、外部ネイティブ DLL に依存しません。Excel 32bit 環境 / Excel 64bit 環境のいずれでも、全 13 ドメイン（Modbus, Melco, MelcoMC, Omron, Keyence, Comm, Telnet, LxiRaw, LxiVxi11, LxiHiSlip, LxiEvent, LxiSync, LxiMulti）すべてが完全動作します。
>   * さらに、実機シリアル機器がない環境での事前開発・通信デバッグ時も、公式無償ツール **[c2c](https://github.com/Monaca-App/c2c)** を併用することで、カーネルドライバの導入や管理者権限なしに仮想 COM 折り返し通信およびリアルタイム電文監視を行えます。

---

## 🎁 試用条件・ライセンス方針

> [!IMPORTANT]
> **ライセンス未配置・無効時の試用動作（10 分間の期間限定試用モード）**  
> ライセンスファイルがない場合、または無効な場合は、導入前の動作確認にいつでも利用できる **10 分間の試用モード** として動作します。  
> * **Excel アドイン（GpibAddIn / TermAddIn 等）**: アドイン起動から **10 分間の期間限定版** として動作し、10 分超過後は未保有機能のコマンド実行をスルー（結果セルへ `"NOP"` 転記・初回のみ案内通知）します。  
> * **スタンドアロン起動（GPIB.exe / Term.exe / TermEmulator.exe 等）**: **10 分間の期間限定版** として動作し、10 分経過後に通知を表示して通信を停止・操作をロックします。

* **柔軟な料金プラン**: 永続利用できる一括購入（買い切り）に加え、プロジェクト単位で手軽に利用できる月額・週額サブスクリプションをご用意。
* **安全なオンライン決済**: Stripe によるセキュアな決済に対応しています。
* **ライセンス配信メールと迷惑メール対策**: ご購入後のライセンスファイル・案内メールは送信元 **「sales@monaca-app-store.com」** より配信されます。セキュリティソフトやフィルタ設定により迷惑メールフォルダやゴミ箱に振り分けられる場合がございますので、メールが届かない場合は迷惑メールフォルダをご確認いただくか、事前に受信許可（ホワイトリスト登録等）をお願いいたします。
* **ライセンス未適用時の制限事項と完全なファイル互換性**:
  * ライセンス未配置または無効な PC（試用環境やノート PC 等）で作成した Excel シーケンスシートであっても、ライセンス有りの本番測定 PC へ移行すれば一切の制限なくそのまま自動実行でき、事前準備と本番測定のシームレスな分業を保証します。
* 詳しい購入方法やライセンスキーの発行手順は各製品ページをご確認ください。

---

## 🏢 開発元・サポート

* **開発元**: [Monaca アプリ工房 (Monaca App Store)](./README.md)
* **Copyright**: Copyright (C) Monaca App Store 2026 All rights reserved.
* **お問い合わせ**: GitHub の Issue または各製品ページのお問い合わせ窓口までお気軽にご連絡ください。

---

## ⚠️ 商標・名称に関する免責事項

「Monaca」の名称は当工房のマスコットキャラクター（チワワ）に由来するものであり、当工房（Monacaアプリ工房）および本サイト・本リポジトリで公開している製品群は、類似の名称を持つ以下のプロジェクト、製品、およびサービスとは一切関係がありません。

* 富士通株式会社の次世代プロセッサ「[FUJITSU-MONAKA](https://global.fujitsu/ja-JP/technology/research/fujitsu-monaka)」
* アシアル株式会社のアプリ開発プラットフォーム「[Monaca](https://ja.monaca.io/)」

※ その他、記載されている会社名、製品名、サービス名などは各社の商標または登録商標です。
