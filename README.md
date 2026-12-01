<img src="images/Monaca_store.png" align="right" width="130" alt="Monaca Mascot" />

# Monacaアプリ工房 (Monaca App Store)

[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011-blue.svg)](https://www.microsoft.com/)
[![Excel](https://img.shields.io/badge/Excel-2016%20%2F%202019%20%2F%202021%20%2F%20M365-green.svg)](https://www.microsoft.com/excel)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-purple.svg)](https://dotnet.microsoft.com/)
[![Architecture](https://img.shields.io/badge/Architecture-VSTO%20Add--In-orange.svg)]()
[![License](https://img.shields.io/badge/Trial-Free%20Trial%20Available-brightgreen.svg)]()

---

## 💡 Monacaアプリ工房とは？

> **Excel を、すべての計測・制御・自動化の統合コンソールへ。**  
> 使い慣れた Excel のシート上に手順を記述するだけで、様々なデバイスや計測器をダイレクトにコントロールできる次世代 Excel VSTO アドインシリーズです。

**Monacaアプリ工房** は、工場の自動検査、実験室での特性評価、研究開発におけるデータ収集を「誰もが簡単に・素早く」自動化できるように設計された計測制御ソリューションです。なお、工房名およびブランド名である「 **Monaca** 」は、当工房のマスコットキャラクター（チワワ）に由来します。

VBA マクロのプログラミングや専用ツールの複雑な学習は一切不要です。最大の特徴は、 **マクロ有効ブック（`.xlsm`）ではなく、安全な標準ファイル形式（`.xlsx`）のままでシーケンス実行ボタンを配置・保存・動作できる** こと。企業の厳しいマクロセキュリティ警告や実行ブロックを完全に回避しながら、 **Excel シートのセルにコマンドやパラメータを書き込み、ボタンを押すだけ** で、各種ハードウェアとの通信から測定値のリアルタイム自動集計までをセキュアに実行できます。また、ネットワーク系通信製品（`TermAddIn` 各 TCP/UDP 拡張・`TermEmulator`・`c2c`）は **IPv4 / IPv6 デュアルスタック（`::1` / `[::1]:port` / `DualMode` 待受）に標準対応** しています。

```mermaid
flowchart TD
    subgraph Excel ["Microsoft Excel ワークシート (.xlsx)"]
        Row["[ 実行 ] | Wait(ms) | Command (命令) | Result (取得結果) | Param 1 | Param 2 ..."]
    end

    Excel --> Gpib["【 GpibAddIn 】 GPIB 計測器・電源制御アドイン (公開中)"]
    Excel --> Term["【 TermAddIn 】 シリアル・ネットワーク・PLC 総合通信アドイン (公開中)"]
    Excel -. 将来展開 .-> FutureAddIns

    subgraph GpibDetails ["Gpib 制御対象ハードウェア"]
        Gpib --> GpibDev["GPIB (IEEE-488) 通信（CONTEC / Interface 対応） ／ マルチメータ・オシロスコープ・直流安定化電源・電子負荷"]
    end

    subgraph FutureAddIns ["【 独立 Core Add-In 群（公開予定・企画中） 】"]
        direction LR
        Vision["【 VisionAddIn ＋ 機能別アドオン群 (公開予定) 】 検査工程・外観自動化 ／ Barcode・Color・Inspect・7Seg・Ocr・Measure・AI"]
        Db["【 DBAddIn ＋ DB 別アドオン群 (公開予定) 】 データベース連携・トレーサビリティ ／ SQLite・SqlServer・PostgreSQL・MySQL・Oracle・ODBC 等"]
        DioAio["【 DIOAddIn / AIOAddIn (企画中) 】 デジタル・アナログ I/O ボード制御 ／ CONTEC・Interface・NI・Advantech 等"]
    end

    subgraph TermArchitecture ["Term プラグイン・エクステンション体系（ExtAnalysis）"]
        Term --> TermCore["共通通信基盤・コアエンジン (Core / Transport)"]
        C2C["【 c2c 】 ドライバ不要 仮想ヌルモデム＆通信モニター ／ 仮想 COM ペア / TCP ブリッジ / リアルタイム電文監視"] -. 仮想COM折り返し・電文監視 .-> TermCore
        TermEmu["【 TermEmulator 】 汎用仮想デバイス＆PLCスレーブ・エミュレータ ／ 全10通信・プロキシ / 異常系注入 / 自動モック / 12種プロトコル仮想スレーブ"] -. 仮想機器・PLCスレーブ模擬 .-> TermCore
        SeqAn["【 SeqAnalyzer (設計中) 】 シーケンス構文検証＆多言語仕様書 (.Md) 自動生成ツール ／ GUI・CLI両対応 / Mermaid自動描画"] -. 構文チェック・仕様書化 .-> Excel

        TermCore --> ExtPublished
        ExtPublished -. 順次拡張 .-> ExtFuture

        subgraph ExtPublished ["【 公開中エクステンション群 】"]
            direction LR
            Modbus["産業用オープンプロトコル ／ Modbus (RTU / ASCII / TCP)"]
            Melco["PLC・FA 通信 ／ Melco (MELSEC 計算機リンク 形式1〜5)"]
            MelcoMC["PLC・FA 通信 ／ MelcoMC (MELSEC MC 3Eフレーム)"]
            OMRON["PLC・FA 通信 ／ Omron (FINS / Sysmac / HostLink)"]
            KEYENCE["PLC・FA 通信 ／ Keyence (KV 上位リンク)"]
            Comm["汎用シリアル通信 ／ Comm (RS-232C / UART / 仮想COM)"]
            Telnet["ネットワーク対話通信 ／ Telnet (Telnet / TCPソケット)"]
            LxiRaw["LAN 計測器・基本 ／ LxiRaw (SCPI Raw Socket 5025)"]
            LxiVxi11["LAN 計測器・基本 ／ LxiVxi11 (VXI-11 ONC RPC 111)"]
            LxiHiSlip["LAN 計測器・基本 ／ LxiHiSlip (HiSLIP 4880 ＆ TLS 2.0)"]
            LxiEvent["LAN 計測器・LXI拡張 ／ LxiEvent (LAN Event ＆ Event Logs)"]
            LxiSync["LAN 計測器・LXI拡張 ／ LxiSync (IEEE 1588 PTPv2 ＆ WTB)"]
            LxiMulti["LAN 計測器・運用拡張 ／ LxiMulti (マルチ機器同時並列制御)"]
        end

        subgraph ExtFuture ["【 将来拡張エクステンション群（企画・検討中） 】"]
            direction LR
            FutureComm["計測・通信補完 ／ USBTMC (USB488) / SSH・SFTP"]
            FutureFA["スマートFA・IT連携 ／ OPC UA / HTTP・MQTT / 海外PLC / SNMP"]
            FutureAuto["車載・無線 ／ CAN・CAN-FD / BLE・IoT"]
        end
    end
```

---

## ✨ シリーズ共通のコア特長

1. **VBAマクロ完全不要・標準 `.xlsx` 形式での完全動作（革新的セキュリティ）**
   * シート上の「実行」ボタンや「一括実行（Start）」ボタンは、アドイン（VSTO）が動的にイベントをバインドして制御します。
   * ワークブック内に VBA マクロコードを一切埋め込まないため、 **標準の `.xlsx`（マクロ無効ブック）形式のままで保存・配布・実行が可能** です。
   * 昨今の Windows / Excel 環境で厳格化されている「マクロセキュリティ警告」「マクロの無効化ブロック（MOTW / Mark of the Web）」を完全にクリアし、社内ネットワークや現場でも安心してシートを共有・運用できます。
2. **セル直結型シーケンス制御**
   * シート上の指定セルを起点として、実行ボタン・待機時間・コマンド・結果・パラメータ枠をワンクリックで自動生成。
   * 個別ステップの「単発実行」と、上から順に一気に流す「一括連続実行（Start）」を直感的に使い分けられます。
3. **測定データのリアルタイム・自動セル展開**
   * 機器から取得したデータは指定の結果セルへ即座に書き込み。波形データや多点計測値などの二次元配列データも、セル範囲へ自動展開されます。
4. **入力規則（ドロップダウン）の自動連動**
   * コマンド定義に設定された選択肢（レンジ設定や測定モード等）が、Excel の「データの入力規則」としてセルへ自動適用され、入力ミスを防ぎます。
5. **お好みスタイルの保存＆テンプレート化**
   * セルの背景色、罫線、フォント、列幅などをカスタマイズした上で「スタイル保存」を行えば、次回以降も現場標準のデザインでシーケンスを作成できます。
6. **統一された操作体系**
   * `GpibAddIn`・`TermAddIn` はもちろん、今後展開する `DIOAddIn` / `AIOAddIn`・`CameraAddIn / VisionAddIn`・`DBAddIn` まで、すべてのシリーズ製品で共通の UI 設計・リボン構成・データフォーマットを採用。
     1つのアドインを習得すれば、他のデバイス制御や工程自動化も迷わず導入できます。
7. **多言語UI対応（グローバル運用）**
   * 画面表示言語を「日本語」「英語」「自動判別（OS設定準拠）」からいつでもワンクリックで切り替え可能。
     海外拠点や外国人エンジニアが在籍する測定現場でもスムーズに運用できます。
8. **設定変更履歴の自動記録（安心設計・トレーサビリティ）**
   * 通信パラメータや環境設定を変更して保存した際、変更前後の内容がログファイルへ自動記録されます。
     ログの保存先やファイル名は画面メニュー（`[設定]` ➔ `[エラー履歴...]` 等）から自由に変更でき、
     設定ミスの防止や検査ラインにおけるトレーサビリティの確保に貢献します。

---

## 🔌 製品ラインナップ

### 1. Excel VSTO アドイン製品（Core Add-Ins）

| 分類 | 製品名 | 対象インターフェース / デバイス・機能分類 | ステータス | ライセンス未配置時の試用 | 主な用途・特徴 | リンク |
| :---: | :--- | :--- | :---: | :---: | :--- | :---: |
| **Gpib** | **GpibAddIn** | **GPIB (IEEE-488)**<br>CONTEC / Interface 対応 | **公開中** | **常時試用可**<br>*(10分間試用可)* | デジタルマルチメータ、オシロスコープ、直流安定化電源、電子負荷などの自動測定・データ収集 | [詳細を見る](https://github.com/Monaca-App/GpibAddIn) |
| **Term** | **TermAddIn** | **シリアル・ネットワーク・PLC 総合通信基盤**<br>基本通信エンジン＋プラグイン型エクステンション連携 | **公開中** | **常時試用可**<br>*(10分間試用可)* | Excel 上から多様な通信プロトコルを統合制御する通信プラットフォームアドイン | [詳細を見る](https://github.com/Monaca-App/TermAddIn) |
| **公開予定** | **VisionAddIn**<br>*(＋ 機能別独立アドオン群)* | **外観・画像検査基盤＋選択購入型機能アドオン**<br>`VisionAddIn_Barcode` / `Color` / `Inspect` / `7Seg` / `Ocr` / `Measure` / `AI` | **公開予定**<br>*(設計・開発中)* | **常時試用可**<br>*(10分間試用可予定)* | 必要な検査機能だけを選択導入。QR/バーコード読取、LED 点灯色判定、7 セグ OCR、部品有無・寸法計測、エビデンス画像自動貼付 | 設計中 |
| **公開予定** | **DBAddIn**<br>*(＋ DB 別独立アドオン群)* | **データベース連携基盤＋選択購入型 DB アドオン**<br>`DBAddIn_SQLite` / `SqlServer` / `PostgreSQL` / `MySQL` / `Oracle` / `Access` / `ODBC` 等 | **公開予定**<br>*(設計・開発中)* | **常時試用可**<br>*(10分間試用可予定)* | 必要な DB アドオンだけを選択導入。規格マスタ自動取得、測定値・波形・画像の DB 自動登録、LAN 断絶時のローカル SQLite 自動退避・復旧時再送 | 設計中 |
| *将来拡張* | **DIOAddIn** | **Digital I/O (DIO)**<br>絶縁デジタル入出力カード等 | 企画中 | 公開時に設定 | リレー制御、スイッチ状態検知、シリンダ動作制御、製造ラインのインターロック監視 | 準備中 |
| *将来拡張* | **AIOAddIn** | **Analog I/O (AIO)**<br>A/D変換、D/A変換ユニット | 企画中 | 公開時に設定 | 電圧・電流のリアルタイムロギング、各種センサ（温度・圧力・歪み）モニタリング、アナログ波形出力 | 準備中 |

### 2. Term 通信エクステンション・ラインナップ（Term Extensions）

TermAddIn は、機能ドメイン単一 DLL（ExtAnalysis）アーキテクチャを採用しており、通信規格や制御機器ごとのエクステンションを追加・切り替えて柔軟に機能を拡張できます。現在公開中の 13 種エクステンション（汎用通信・PLC 7 種 ＋ LAN（LXI 規格）計測器制御 6 種）に加え、今後も USBTMC（USB 計測器）・SSH/SFTP・OPC UA・HTTP/MQTT・CAN/CAN-FD・BLE など多彩なエクステンションを順次拡張・提供予定です。

| 分類（カテゴリ） | エクステンション名 | 対象プロトコル / 仕様 | 提供状況 | 主な対象機器・用途 | リンク |
| :--- | :--- | :--- | :---: | :--- | :---: |
| **産業用オープンプロトコル** | **Modbus エクステンション**<br>(`TermAnalysis.Modbus`) | Modbus RTU / Modbus ASCII / Modbus TCP | **公開中** | 各種 PLC、温調器、インバータ、電力計、各種産業用センサの保持/入力レジスタ読出・書込 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_Modbus) |
| **PLC・FA 通信** | **MELSEC 計算機リンク エクステンション**<br>(`TermAnalysis.Melco`) | 三菱電機 MELSEC 計算機リンク<br>(形式 1 〜 形式 5、高水準コマンド対応) | **公開中** | MELSEC-Q / L / iQ-R / A / FX シリーズとのビット・ワードデバイス一括読出・書込・サムチェック自動検証 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_Melco) |
| **PLC・FA 通信** | **MELSEC MCプロトコル エクステンション**<br>(`TermAnalysis.MelcoMC`) | 三菱電機 MELSEC MCプロトコル<br>(QnA互換 3Eフレーム・TCP/IP バイナリ交信) | **公開中** | MELSEC-Q / L / iQ-R シリーズ CPU・Ethernet 直結での高速ワード・ビット一括読出・書込 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_MelcoMC) |
| **PLC・FA 通信** | **FINS / Sysmac エクステンション**<br>(`TermAnalysis.Omron`) | オムロン FINS プロトコル (UDP / TCP)<br>& シリアル HostLink 上位リンク | **公開中** | オムロン SYSMAC CS / CJ / CP / NJ / NX シリーズの DM / CIO / WR / HR / EM 一括読出・書込 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_Omron) |
| **PLC・FA 通信** | **KV 上位リンク エクステンション**<br>(`TermAnalysis.Keyence`) | キーエンス KV 上位リンク通信<br>(Ethernet TCP/UDP 8501・RS-232C シリアル) | **公開中** | キーエンス KV-8000 / 7500 / 5500 / 5000 / 3000 / Nano シリーズの DM / EM / MR / R 一括読出・書込 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_Keyence) |
| **汎用シリアル通信** | **Comm エクステンション**<br>(`TermAnalysis.Comm`) | RS-232C, RS-422, RS-485, UART<br>(USB 仮想 COM ポート対応) | **公開中** | シリアル通信計測器、電子天秤、バーコードリーダー、組込みマイコン評価基板、検査治具コントローラ | [詳細を見る](https://github.com/Monaca-App/TermAddIn_Comm) |
| **ネットワーク・端末対話** | **Telnet エクステンション**<br>(`TermAnalysis.Telnet`) | Telnet (RFC 854 準拠), TCP 生ソケット | **公開中** | ネットワークスイッチ、ルーター、組込み Linux 機器、Ethernet コントローラへのコマンド対話・ログ収集 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_Telnet) |
| **LAN 計測器・基本通信** | **LxiRaw エクステンション**<br>(`TermAnalysis.LxiRaw`) | SCPI Raw Socket (TCP 5025 等), IEEE 488.2 バイナリブロック<br>*(VISA 不要・mDNS/XML 識別同梱)* | **公開中** | LAN 対応 DMM・電源・オシロスコープの最も手軽な VISA レス自動計測・波形取得 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiRaw) |
| **LAN 計測器・基本通信** | **LxiVxi11 エクステンション**<br>(`TermAnalysis.LxiVxi11`) | VXI-11 (ONC RPC / Portmapper 111 / XDR), 帯域外 STB・Clear・Trigger・Lock<br>*(VISA 不要・mDNS/XML 識別同梱)* | **公開中** | LXI Core 必須計測器、GPIB-LAN ゲートウェイ、帯域外ステータス監視・排他ロック制御 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiVxi11) |
| **LAN 計測器・基本通信** | **LxiHiSlip エクステンション**<br>(`TermAnalysis.LxiHiSlip`) | HiSLIP (TCP 4880 / 同期・非同期 2ch), LXI 1.6 TLS 2.0 暗号化<br>*(VISA 不要・mDNS/XML 識別同梱)* | **公開中** | 最新世代の高速計測器による大容量波形転送、非同期 SRQ・厳格ロック制御 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiHiSlip) |
| **LAN 計測器・LXI 拡張** | **LxiEvent エクステンション**<br>(`TermAnalysis.LxiEvent`) | LXI Event Messaging (UDP 224.0.23.159:5044 / TCP), LXI Event Logs | **公開中** | ハードウェア配線なしでの複数機器 LAN イベント同期トリガ・イベントログ時系列収集 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiEvent) |
| **LAN 計測器・LXI 拡張** | **LxiSync エクステンション**<br>(`TermAnalysis.LxiSync`) | IEEE 1588 PTPv2 時刻同期監視, Timestamped Data 整列, Wired Trigger Bus (WTB) | **公開中** | 複数計測器の PTP 同期確認、未来時刻指定の一斉トリガ、WTB (`LXI0`〜`LXI7`) 制御 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiSync) |
| **LAN 計測器・運用拡張** | **LxiMulti エクステンション**<br>(`TermAnalysis.LxiMulti`) | マルチ LXI 計測器 同時セッション・エイリアス管理・並列クエリ | **公開中** | 電源＋DMM＋オシロ等の複数 LAN 計測器の一括接続・一斉トリガ・並列自動測定 | [詳細を見る](https://github.com/Monaca-App/TermAddIn_LxiMulti) |
| *計測・通信補完 (企画中)* | **USBTMC エクステンション**<br>(`TermAddIn_USBTMC`) | USBTMC Rev 1.0 / USB488（WinUSB 直接制御・VISA 不要） | 企画中 | USB 接続 DMM・オシロ・電源等の軽量自動計測（GPIB / LAN / USB / Serial 4 大 I/F 制覇） | 準備中 |
| *計測・通信補完 (企画中)* | **SSH / SFTP エクステンション**<br>(`TermAddIn_SSH`) | SSH-2（対話シェル＋単発 Exec）、SFTP、秘密鍵・DPAPI 認証 | 企画中 | Telnet 禁止環境における組込み Linux・ネットワーク機器・検査サーバの自動操作とログ回収 | 準備中 |
| *スマート FA・IT (企画中)* | **OPC UA / HTTP・MQTT エクステンション**<br>(`TermAddIn_OPCUA` / `HTTP` / `MQTT`) | OPC UA Client、REST API / Webhook、MQTT v3.1.1 / v5.0 | 企画中 | スマートファクトリー設備連携、社内 MES・クラウド連携、Teams / Slack 異常通知 | 準備中 |
| *海外 PLC・監視 (企画中)* | **Siemens / EtherNet/IP / SNMP 拡張**<br>(`TermAddIn_Siemens` / `EtherNetIP` / `SNMP`) | Siemens S7、EtherNet/IP (CIP)、SNMP v1/v2c/v3 | 企画中 | 外資系・輸出設備の PLC 制御、ネットワーク機器・UPS・PDU の自動監視試験 | 準備中 |
| *車載・産業バス (企画中)* | **CAN / CAN-FD エクステンション**<br>(`TermAddIn_CAN`) | CAN 2.0 / CAN-FD / LIN（PEAK / Kvaser / CONTEC / Vector 等） | 企画中 | 車載 ECU・EV バッテリ（BMS）・モータ制御基板の評価試験、DBC 物理値変換 | 準備中 |
| *無線・IoT 拡張 (企画中)* | **BLE / IoT エクステンション**<br>(`TermAddIn_BLE`) | Bluetooth Low Energy (GATT Client / Notify), Bluetooth SPP | 企画中 | 無線環境センサ、スマート測定機器、IoT 治具からのリアルタイムロギング | 準備中 |

### 3. 開発支援・通信テスト・仮想エミュレーションツール（Companion & Simulation Tools）

実機の計測器・PLC や RS-232C / RS-485 変換器が手元にないノート PC 環境、またはカーネルドライバの導入・管理者権限が制限された社内 PC 環境でも、Term / TermAddIn や外部通信ソフトのシーケンス開発・異常系テスト・電文監視を即座に実行できる公式ツールを提供しています。

| 分類 | ツール名 | 対応モード / 機能 | 提供状況 | 主な用途・特徴 | リンク |
| :---: | :--- | :--- | :---: | :--- | :---: |
| **シリアル・LAN 中継** | **c2c** | **ドライバ不要 仮想ヌルモデム・Ethernet中継＆通信モニター**<br>仮想 COM ペア / 8ピン結線 / TCP・UDP 中継 | **無償提供** | カーネルドライバ・管理者権限・OS 再起動一切不要。TermAddIn（`Comm` / `Modbus` RTU・ASCII / `Melco` / `Omron` HostLink / `Keyence` KV シリアル）のポート選択に自動連携し、HEX / ASCII 電文をリアルタイム監視・CSV 保存 | [詳細を見る](https://github.com/Monaca-App/c2c) |
| **仮想機器・PLC 模擬** | **TermEmulator** | **汎用仮想デバイス＆マルチベンダ PLC スレーブ・エミュレータ**<br>全10通信・プロキシモード / 12種プロトコル仮想スレーブ / 異常注入 / 自動モック | **公開中**<br>*(10分間試用可)* | SCPI 等の標準 5 プリセット、汎用ルール＆7種チェックサム自動応答、遅延・無応答・破損等の異常系テスト、通信ログからの 1 クリック自動モック生成、および既存 `TermAddIn_*.License` 共用対応の 12 種プロトコル仮想スレーブ＆共有メモリ監視を提供 | [詳細を見る](https://github.com/Monaca-App/TermEmulator) |
| **構文検証・仕様書化** | **SeqAnalyzer** | **シーケンスファイル解析＆多言語仕様書 (`.Md`) 自動生成ツール**<br>GUI（3ペイン・D&D対応） / CLI デュアル構成・CSV / TSV / `.xml`（キャッシュ）・複数ファイル分割構成対応 | **設計中**<br>*(公開予定)* | 各エクステンション DLL の文法定義を動的ロードし、複数ファイル横断の構文チェック・**必要エクステンション導入有無＆ライセンス有効性の一括検査**、および Mermaid フロー図付き多言語仕様書（統合 1 冊／`INDEX.md` 分割リンク・日英併記）の完全オフライン自動生成を提供 | 設計中 |

※各個別製品・ツールの詳細な取扱説明や最新リリースのダウンロードについては、上記リンクより各公開リポジトリをご確認ください。

---

## 📦 ピックアップ製品詳細

### 🥇 GpibAddIn (GPIB 機器制御・自動計測)

電子計測のスタンダードである **GPIB（IEEE-488）** インターフェースに対応した主力アドインです。

* **VBAマクロ不要・標準 `.xlsx` 形式での完全動作**: シート上の実行ボタンや一括実行（Start）はアドイン側から動的に制御されるため、VBA マクロコードの埋め込みが不要。通常のマクロ無効ブック（`.xlsx`）のままでボタンの配置・保存・自動実行が可能です。マクロ実行ブロックやセキュリティ警告を完全回避できます。
* **マルチベンダー対応**: メイン画面のメニュー（[環境設定...] ➔ [CONTEC] または [Interface]）から、CONTEC 製ボード（`CGPIB.dll`）および Interface 製ボード（`GPC4304.dll`）をワンクリックで切り替え可能。
* **動作シミュレーションモード**: 実機や GPIB ボードが手元にない開発用 PC や出張先ノート PC でも、メイン画面のメニュー（[環境設定...] ➔ [Debug]）を有効にすることでドライバー DLL のインストール不要で安全にシーケンスの作成・UI 連携テストが可能。
* **完全なファイル互換性**: ライセンスの無い PC（評価版環境やノート PC 等）で作成した Excel ファイル（シーケンスシート）であっても、ライセンスの有る PC（本番測定環境）に持っていけば何ら問題なくそのまま自動測定を実行可能。
* **複数台接続＆機能特化CSVの柔軟な混在運用**:
  * **複数台接続**: 同じ計測器を複数台つなぐ場合は、CSV ファイルを台数回読み込ませるだけで自動的に `01`〜 の連番が付与されて区別されます。プロパティ画面でそれぞれの機器を選択し、実機ハードウェアに設定されている個別のアドレス（プライマリアドレス等）を指定して「パラメータ反映」で登録するだけで並行制御が可能です。
  * **機能特化型CSV**: 1つの計測器に対し、機能ごと（電圧測定用、電流測定用など）に特化した複数の CSV ファイルを用意することも可能。その際はプロパティ画面でそれぞれの機器に対し、同一のアドレスを指定して「パラメータ反映」で登録します。
  * **ハイブリッド混在運用**: 複数台接続（01〜）と機能特化型CSV（同一アドレス）を1つのシート内で自由に混在させて運用できます（例: 機器1［電源・アドレス1］➔ `POWER_MAIN_01`、機器2［マルチメータ1台目・アドレス22］➔ `DMM_VOLT_01` & `DMM_FREQ_01`、機器3［マルチメータ2台目・アドレス23］➔ `DMM_VOLT_02`）。このような高度で柔軟な測定ラインの構築も、プロパティ画面での簡単な操作だけでスムーズに実現できます。
* **マクロスクリプト (CSV) 連携**: 機器コマンドやパラメータ仕様は可読性の高い CSV で定義。ChatGPT や Claude、Gemini 等の AI を用いて計測器マニュアルからマクロを自動生成できる指示書プロンプトも同梱。

👉 **[GpibAddIn の取扱説明・ダウンロードはこちら](https://github.com/Monaca-App/GpibAddIn)**

---

### 🥈 TermAddIn (シリアル・ネットワーク・PLC 通信制御) — 公開中

TermAddIn は、Excel ワークシート上からプログラミング（VBA）不要で、シリアル通信、ネットワーク対話、産業用オープンプロトコル、および PLC（シーケンサ）通信を包括的に自動化・シーケンス制御できる総合通信アドインです（現在 **公開中** ）。
内部アーキテクチャとして、.NET マネージド通信基盤に基づく **「13大通信機能ドメイン」** （汎用・PLC 7 ドメイン ＋ LAN［LXI 規格］計測器 6 ドメイン）と **「共通基盤機能（Core）」** を備え、高い信頼性と Excel 32bit / 64bit 環境における完全動作を実現しています。

#### 🔌 Term 13大機能分類体系（通信ドメイン：汎用・PLC 7 種 ＋ LXI 計測器 6 種）

1. **Modbus 通信機能群（`Modbus`）**:
   * **概要**: 工場設備や産業機器の標準オープンプロトコルである Modbus 通信を Excel セルからダイレクト制御。
   * **対応モード**: Modbus RTU（シリアル binary）、Modbus ASCII（シリアル ASCII）、Modbus TCP（Ethernet ソケット）。
   * **対象機器**: 各種 PLC、デジタル指示調節計（温調器）、汎用インバータ、スマート電力計、各種産業用センサ等の Modbus スレーブ機器。
   * **主要コマンド・機能**:
     * `Modbus_Open` / `Modbus_Close`: 回線接続オープン・クローズ。
     * `Modbus_Mode`: 伝送モード（`RTU` / `ASCII` / `TCP`）および通信条件の動的設定。
     * `Modbus_Read`: スレーブ局番、ファンクションコード（FC03: 保持レジスタ読出 / FC04: 入力レジスタ読出）、開始アドレス、点数を指定したデータ読出と結果セルへの自動展開。
     * `Modbus_Write`: レジスタへの設定値書込（CRC-16 / LRC / MBAP ヘッダの自動計算・付与）。
2. **MELSEC 計算機リンク通信機能群（`Melco`）**:
   * **概要**: 三菱電機製シーケンサ（MELSEC）とのシリアル／ネットワーク計算機リンク通信を完全自動化。
   * **対応プロトコル**: MELSEC 計算機リンク 形式 1 〜 形式 5（全 5 形式完全サポート）および高水準デバイスアクセス。
   * **対象機器**: 三菱電機 MELSEC-Q / L / iQ-R / A / FX シリーズ シーケンサ・PLC。
   * **主要コマンド・機能**:
     * `Melsec_ReadWord` / `Melsec_WriteWord`: ワードデバイス（D, W, R 等）の一括読み出し・書き込み。
     * `Melsec_ReadBit` / `Melsec_WriteBit`: ビットデバイス（X, Y, M, L 等）の一括読み出し・書き込み。
     * `Melsec_Loopback`: 回線折り返し通信診断（ループバックテスト）。
     * `Melsec_Open` / `Melsec_Close` / `Melsec_Mode`: 回線オープン・クローズおよび通信条件・プロトコル形式（P1 〜 P5）の設定。
     * `Melsec_P1s_S` 〜 `Melsec_P5s_S` / `Melsec_Res_P1s_R` 〜 `Melsec_Res_P5s_R`: 各形式別の低水準フレーム送受信・サムチェック自動検証。
3. **MELSEC MCプロトコル通信機能群（`MelcoMC`）**:
   * **概要**: 三菱電機製シーケンサ（MELSEC）とのイーサネット直接通信（MC プロトコル 3E フレーム・バイナリ交信）を自動化。
   * **対応プロトコル**: MC プロトコル QnA 互換 3E フレーム（TCP/IP バイナリコード）。
   * **対象機器**: 三菱電機 MELSEC-Q / L / iQ-R シリーズ 内蔵 Ethernet ポートおよび Ethernet ユニット。
   * **主要コマンド・機能**:
     * `Mc_Open` / `Mc_Close` / `Mc_Mode`: TCP ソケット接続オープン・クローズ、および通信経路（ネットワーク番号・PC 番号・要求先ユニット I/O・局番）・タイムアウトの動的設定。
     * `Mc_ReadWord` / `Mc_WriteWord`: ワードデバイス（D, W, R, TN, CN 等）の一括読出・書込。
     * `Mc_ReadBit` / `Mc_WriteBit`: ビットデバイス（X, Y, M, L, B, F, V 等）の一括読出・書込。
     * `Mc_Send` / `Mc_Receive`: 任意サブコマンドの生フレーム送信および応答受信。
4. **COM ポートシリアル通信機能群（`Comm`）**:
   * **概要**: RS-232C や USB 仮想シリアルポート経由での機器制御・対話通信・ログ収集。
   * **対応インターフェース**: RS-232C, RS-422, RS-485, UART, USB-Serial 変換ポート。
   * **対象機器**: シリアル通信対応計測器、組込みマイコン評価基板、バーコードリーダー、電子天秤、検査治具コントローラ。
   * **主要コマンド・機能**:
     * `Com_Open` / `Com_Close`: COM ポートのオープン・切断。
     * `Com_Mode`: 通信条件（ボーレート、パリティ、データ長、ストップビット）、フロー制御、送信終端デリミタ（`TXCR` / `TXCRLF` / `NON`）、受信モード（`ASCII` / `BIN`）の動的切替。
     * `Com_Send`: 文字列電文の送信。
     * `Com_SendFile`: 外部テキストファイルを読み込み、行単位で逐次送信。
     * `Com_WaitPrompt`: プロンプト文字列の受信待機（指定タイムアウト ms、タイムアウト時ジャンプ機能）。
5. **Telnet ネットワーク通信機能群（`Telnet`）**:
   * **概要**: LAN / Ethernet ネットワーク経由での Telnet プロトコルおよび生 TCP ソケット通信。
   * **対応プロトコル**: Telnet (RFC 854 準拠), TCP 生ソケット。
   * **対象機器**: ネットワークスイッチ、ルーター、組込み Linux 機器、Ethernet 通信対応コントローラ。
   * **主要コマンド・機能**:
     * `Telnet_Open` / `Telnet_Close`: IP アドレス・TCP ポートへのソケット接続・解放。
     * `Telnet_Mode`: 送信デリミタ、データモード、NVT 制御コード（IAC）フィルタの動的切替。
     * `Telnet_Send` / `Telnet_SendFile`: 文字列電文送信およびテキストファイル逐次送信。
     * `Telnet_WaitPrompt`: プロンプト受信待機。
6. **OMRON FINS / Sysmac 通信機能群（`Omron`）**:
   * **概要**: オムロン製 PLC（SYSMAC CS / CJ / CP / NJ / NX シリーズ）との FINS/UDP・FINS/TCP およびシリアル HostLink 通信を完全自動化。
   * **主要コマンド・機能**:
     * `Fins_Open` / `Fins_Close` / `Fins_Mode`: UDP/TCP（自動ノード通知ハンドシェイク付き）・Serial 回線制御と FINS 経路設定。
     * `Fins_ReadWord` / `Fins_WriteWord` / `Fins_ReadBit` / `Fins_WriteBit` / `Fins_Send` / `Fins_Receive`: DM / CIO / WR / HR / AR / EM 等の高速一括読出・書込および任意電文送受信。
7. **KEYENCE KV 上位リンク通信機能群（`Keyence`）**:
   * **概要**: キーエンス製 PLC（KV-8000 / 7500 / 5500 / 5000 / 3000 / Nano シリーズ）との Ethernet TCP/UDP 上位リンク（ポート 8501）および RS-232C シリアル上位リンク通信を完全自動化。
   * **主要コマンド・機能**:
     * `Kv_Open` / `Kv_Close` / `Kv_Mode`: Ethernet / Serial 回線制御（自動 `CR`/`CQ` 対応）およびデータサフィックス（`.U`/`.S`/`.H`/`.D`/`.L`）設定。
     * `Kv_ReadWord` / `Kv_WriteWord` / `Kv_ReadBit` / `Kv_WriteBit` / `Kv_Send` / `Kv_Receive`: DM / EM / FM / W / R / MR 等の高速読出・書込（`RD`/`RDS`, `WR`/`WRS`, `ST`/`RS`）および `E0`〜`E6` エラー自動検証。

#### 🛠️ 共通基盤機能群（`Core`）
* **データ整形・抽出（`Work`）**: `Set_Data`（`sscanf` / `sprintf` 書式による受信バッファからのデータ抽出・整形・行追記）、`Time_Stamp`（ミリ秒単位の送受信タイムスタンプ自動付与）。
* **パラメータ・演算・サブルーチン（`Param`）**: `Param_Set` / `Param_Get` / `Param_Move`、四則演算・剰余計算（`Param_Add`, `Param_Mul`, `Param_Div`, `Param_Mod`）、サブルーチン呼出（`Call`）、ループ制御（`Loop` / `Next` / `Break`）。
* **配列操作（`Array`）**: 配列の初期化、結合、分割、置換、転置（二次元セル展開対応）。
* **フロー制御・対話（`Sequence` / `Excel`）**: 条件判定（`Judge` / `Excel_Judge`）、ジャンプ（`Jump` / `Excel_Jump`）、シート行ループ（`Excel_Loop` / `Excel_Next`）、ダイアログ表示（`Msg_Box` / `Excel_Msg_Box`）、外部プログラム呼出（`Ext_Call`）。
* **ファイル入出力（`File`）**: テキストファイルの読込・書込・追記（`Read_File`, `Write_File`, `Append_File`）。

#### 🔄 実機なし開発・仮想デバイス模擬・通信モニター連携（`c2c` / `TermEmulator`）
* **ドライバ不要の仮想 COM 折り返しテスト（無償ツール `c2c`）**: 公式コンパニオンツール **[c2c](https://github.com/Monaca-App/c2c)** を起動するだけで、カーネルモードドライバの導入や管理者権限なしに仮想 COM ポートペア（例: `COM10` ⇔ `COM11`、8ピン仮想結線対応）や TCP / UDP 中継を利用できます。
* **シリアル 5 ドメインへの自動ポート連携**: 稼働中の仮想ポートは `Comm`・`Modbus`（RTU / ASCII）・`Melco`（計算機リンク）・`Omron`（HostLink）・`Keyence`（KV シリアル）のポート選択ドロップダウンへ自動表示され、実機がない環境でも本番同一の Excel シーケンスを検証できます。
* **仮想計測器・12 種プロトコル仮想スレーブ＆異常系テスト（`TermEmulator`）**: 総合エミュレータ **[TermEmulator](https://github.com/Monaca-App/TermEmulator)** を組み合わせることで、SCPI 計測器や 12 種プロトコル（産業用・PLC 6 種：Modbus / MELSEC 計算機リンク / MELSEC MC 3E / Telnet / OMRON FINS・HostLink / KEYENCE KV、および LXI 計測器 6 種：LxiRaw / LxiVxi11 / LxiHiSlip / LxiEvent / LxiSync / LxiMulti）の自動応答、共有デバイスメモリ監視、通信ログからの自動モック再現、および無応答・遅延・破損などの異常系テストまで PC 1 台で完結できます（既存の `TermAddIn_*.License` をそのまま相互共用可能）。
* **リアルタイム HEX / ASCII 電文モニター**: 通過する全送受信フレームをミリ秒タイムスタンプ付きで可視化・CSV エクスポートでき、通信デバッグや検査エビデンス取得を強力に支援します。

#### 🌐 LAN（LXI 規格）計測器制御エクステンション群（公開中・VISA レス・選択購入型独立拡張）
* **概要**: 外部 VISA ドライバ（NI-VISA / Keysight IO Libraries 等）や Bonjour を一切使わず、OS・.NET 標準機能のみで LXI 規格対応の LAN 計測器を制御できる独立エクステンション群を **公開中** です。一括パッケージではなく、現場で必要な機能のみを選択購入できる構成を採用しています。
* **独立ラインナップ（公開中）**:
  * **基本通信 3 拡張**: `LxiRaw`（SCPI Raw Socket 5025 ＋ IEEE 488.2 バイナリブロック）、`LxiVxi11`（VXI-11 / ONC RPC ＋ 帯域外 STB・Lock・Trigger）、`LxiHiSlip`（HiSLIP 4880 / 同期・非同期 2ch / TLS 2.0）
  * **LXI 拡張機能・運用拡張 3 拡張**: `LxiEvent`（LAN Event Messaging & Event Logs）、`LxiSync`（IEEE 1588 PTPv2 同期監視・未来時刻トリガ・WTB 制御）、`LxiMulti`（複数 LXI 計測器の同時セッション・並列クエリ統括）
  * **共通標準機能（各拡張へ無償同梱）**: mDNS 自動機器スキャン、LXI XML 識別情報取得（HTTP / HTTPS）、Web UI 起動、`TermEmulator` 仮想シミュレータ連携、および **計測器の仕様書 PDF からコマンド定義 CSV を自動生成する生成 AI プロンプト**

#### 🚀 Term エクステンション拡張ロードマップ（今後の機能拡張予定）
TermAddIn は、機能ドメイン単一 DLL（ExtAnalysis）による高い拡張性を備えており、製造・評価・開発現場からのニーズに応じて、USBTMC（USB 計測器）・SSH/SFTP・OPC UA・HTTP/MQTT・CAN/CAN-FD・BLE・データベース連携などのエクステンションを順次開発・展開していく予定です（詳細は下記の [将来展望・拡張ロードマップ](#-将来展望拡張ロードマップ企画検討中) をご参照ください）。

👉 **[TermAddIn の機能詳細・取扱説明はこちら（公開中）](https://github.com/Monaca-App/TermAddIn)**

---

## 🚀 将来展望・拡張ロードマップ（企画・検討中）

Monaca アプリ工房では、「**Excel（`.xlsx`）を、計測・制御・外観検査・データ管理まで一気通貫で担う統合コンソールへ**」を長期ビジョンとして、以下の新アドイン・エクステンション群を企画・検討しています。導入障壁を抑えた **通常 PC 完結型** と、専門ハードウェアの性能を引き出す **拡張ボード・専用アダプタ連携型** の 2 軸で順次展開を予定しています。

### 1. 通常 PC のみで導入可能（拡張ボード不要・標準 LAN / USB / Bluetooth 完結）

| カテゴリ | 候補製品・拡張名 | 主な対応仕様・機能 | 想定ユースケース |
| :--- | :--- | :--- | :--- |
| **計測器・通信 I/F 補完** | **`TermAddIn_USBTMC`** | USBTMC / USB488（WinUSB 直接制御・VISA 不要） | DMM・オシロ・電源等の USB 直結計測（GPIB / LAN / USB / Serial 4 大計測 I/F の完全制覇） |
| | **`TermAddIn_SSH`** | SSH-2（対話シェル・単発 Exec）＋ SFTP | Telnet 禁止環境における組込み Linux・Raspberry Pi・ネットワーク機器の自動操作・ログ回収 |
| **スマート FA・IT 連携** | **`TermAddIn_OPCUA`** | OPC UA Client（Read / Write / Browse / Subscription） | ベンダー横断のスマートファクトリー設備・最新 PLC・産業用ロボット連携 |
| | **`TermAddIn_HTTP` / `MQTT`** | REST API / JSON / Webhook、MQTT v3.1.1 / v5.0 | 検査結果の社内 MES・クラウド送信、異常時の Teams / Slack 自動通知、IoT 連携 |
| | **`TermAddIn_Siemens` / `EtherNetIP`** | Siemens S7 プロトコル、EtherNet/IP (CIP) | 外資系工場・輸出向け設備の海外主要 PLC 制御 |
| | **`TermAddIn_SNMP`** | SNMP v1 / v2c / v3（Get / Walk / Set / Trap） | ネットワーク機器・UPS・インテリジェント PDU・環境監視装置の自動試験 |
| **無線・IoT 計測** | **`TermAddIn_BLE`** | Bluetooth Low Energy（GATT Client / Notify） | 無線温湿度計・電力ロガー・IoT センサからのリアルタイムデータ収集 |
| **検査工程・外観自動化** | **`VisionAddIn` ＋ 機能別アドオン群**<br>(`VisionAddIn_Barcode` / `Color` / `Inspect` / `7Seg` / `Ocr` / `Measure` / `AI`) | 撮像・ROI 基盤＋検査機能ごとの選択購入型プラグイン DLL（依存ライブラリ完全分離・個別ライセンス） | QR / バーコード読取、LED 点灯色判定、旧型計器の 7 セグ OCR、部品有無・差分・寸法計測、ONNX AI 推論、合否枠付きエビデンス画像のセル自動貼付 |
| **データベース連携・トレーサビリティ** | **`DBAddIn` ＋ DB 別アドオン群**<br>(`DBAddIn_SQLite` / `SqlServer` / `PostgreSQL` / `MySQL` / `Oracle` / `Access` / `ODBC` 等) | DB ごとに独立した選択購入型プラグイン DLL（依存ドライバ完全分離・個別ライセンス） | 規格マスタ自動取得 ➔ 自動計測 ➔ 結果・波形・画像の DB 自動登録、LAN 断絶時のローカル SQLite 自動退避・復旧時再送、DPAPI 暗号化プロファイル管理 |

### 2. 拡張ボード・専用アダプタ連携（FA ライン・車載評価・高信頼システム向け）

| 候補製品・拡張名 | 対象インターフェース・用途 | 対応予定・対応可能メーカー例 |
| :--- | :--- | :--- |
| **`DIOAddIn`** | **絶縁デジタル入出力（DIO）**<br>リレー切替、治具クランプ制御、ワーク検出、シグナルタワー点灯 | CONTEC（`API-DIO`）、Interface（`GPG-2000`）、NI（`NI-DAQmx`）、Advantech（`DAQNavi`）、ADLINK、Measurement Computing（MCC）、ライフトロン、アドバネット、ヒューマンデータ 等 |
| **`AIOAddIn`** | **アナログ入出力（A/D・D/A・DAQ）**<br>多点電圧・電流・温度・歪みリアルタイムロギング、アナログ波形出力 | CONTEC（`API-AIO`）、Interface（`GPG-3100/3300`）、NI（`NI-DAQmx`）、Advantech（`DAQNavi`）、MCC、ADLINK、LabJack、Keysight USB DAQ 等 |
| **`TermAddIn_CAN`** | **車載・産業バス（CAN / CAN-FD / LIN）**<br>車載 ECU 評価、EV バッテリ（BMS）監視、モータ制御基板試験、DBC 物理値変換 | PEAK-System（`PCAN-Basic`）、Kvaser（`CANlib`）、CONTEC（`API-CAN`）、Vector（`XL Driver`）、IXXAT、Intrepid、ESD、Softing、汎用 SLCAN アダプタ 等 |

### 3. 実機なし検証・シミュレータ対応方針（導入前の安心試用）

今後の新規アドイン・エクステンションにおいても、現行シリーズと同様に **「実機ハードウェアが手元にない環境でも机上で動作確認・10 分間試用ができること」** を基本方針とします。

* **ネットワーク・IT 系拡張**: `TermEmulator` 仮想スレーブやローカルモックサーバ（OpenSSH / Mosquitto / OPC UA シミュレータ等）で実機なし検証に対応。
* **外観検査・DB 連携**: テスト画像ファイル入力モード（仮想カメラ対応）およびサーバ不要の SQLite ローカル DB により、PC 単体で全機能を試用可能。
* **拡張ボード・CAN 系**: 各メーカー公式デモデバイス（CONTEC `API-DIO`/`API-AIO` デモデバイス、Kvaser / Vector 仮想 CAN バス等）への対応に加え、アドイン内蔵の仮想シミュレータモードによりボード未装着 PC でもシーケンス作成・検証が可能。

> ※ 上記は現時点の企画・検討ロードマップであり、優先順位や仕様は現場からのご要望・フィードバックに応じて柔軟に調整します。ご要望の機器・プロトコルがございましたら、GitHub Issue またはお問い合わせ窓口よりお気軽にお寄せください。

---

## 💻 動作環境 (シリーズ共通)

| 項目 | システム要件 |
| :--- | :--- |
| **OS** | Windows 10 / Windows 11 (64bit / 32bit) |
| **対応 Excel** | Microsoft Excel 2016 / 2019 / 2021 / Microsoft 365 (デスクトップ版 32bit / 64bit) |
| **必須ランタイム** | .NET Framework 4.8<br>Visual Studio 2010 Tools for Office Runtime (VSTO ランタイム) |
| **必須ドライバー** | ・ **GpibAddIn** : 各メーカーのデバイスドライバー（CONTEC API-GPIB / Interface GPC-4304 等）<br>　※動作シミュレーションモード利用時はメーカー提供ドライバーのインストールも不要<br>・ **TermAddIn** : 外部専用ドライバー不要（.NET 標準マネージド通信基盤により完全動作。また実機なしの仮想 COM 折り返しテストも無償ツール [c2c](https://github.com/Monaca-App/c2c) によりカーネルドライバー不要で実行可能） |
| **必要権限** | 各種デバイスドライバーのインストールおよび実行権限（GpibAddIn の実機通信時のみ） |

> [!NOTE]
> **Excel 32bit / 64bit 環境におけるドライバー制約事項（製品別対称記述）**
> * **GpibAddIn**:
>   * **シミュレーション（Debugモード）**: 物理ドライバー DLL をロードしないため、Excel 32bit 環境 / Excel 64bit 環境のいずれでも完全動作します（実機への物理送受信・物理割り込みは非再現）。
>   * **CONTEC 製（`CGPIB.DLL`）**: Excel 32bit 環境では完全動作。Excel 64bit 環境での実機通信には CONTEC 公式の 64bit 対応ドライバー（API-GPIB x64）の導入が必須となります。
>   * **Interface 製（`gpc4304.dll`）**: Excel 32bit 環境では完全動作。Interface 製ライブラリは 32bit 専用（サポート終了）のため Excel 64bit 環境からは直接ロードできません（実機自動測定時は Excel 32bit 環境での運用が必須）。
> * **TermAddIn**:
>   * .NET Framework 標準のマネージド通信コンポーネント（`System.IO.Ports` / `System.Net.Sockets`）を採用しているため、外部ネイティブ DLL に依存しません。Excel 32bit 環境 / Excel 64bit 環境のいずれでも、全 13 ドメイン（Modbus, Melco, MelcoMC, Omron, Keyence, Comm, Telnet, LxiRaw, LxiVxi11, LxiHiSlip, LxiEvent, LxiSync, LxiMulti）すべてが完全動作します。
>   * さらに、実機シリアル機器がない環境での事前開発・通信デバッグ時も、公式無償ツール **[c2c](https://github.com/Monaca-App/c2c)** を併用することで、カーネルドライバの導入や管理者権限なしに仮想 COM 折り返し通信およびリアルタイム電文監視を行えます。


---

## 🎁 試用条件・ライセンス方針

> [!IMPORTANT]
> **ライセンス未配置・無効時の試用動作について（無料評価期間の廃止）**  
> 日付指定による無料評価期間は廃止し、ライセンスファイルがない場合または無効な場合は、いつでも導入前に動作確認できる **試用モード** として動作します。  
> * **Excel アドイン（GpibAddIn / TermAddIn）**: アドイン起動から **10 分間の期間限定版** として動作し、10 分超過後は未保有機能のコマンド実行をスルー（結果セルへ `"NOP"` 転記・初回のみ案内通知）します。  
> * **スタンドアロン起動（GPIB.exe / Term.exe / TermEmulator.exe）**: **10 分間の期間限定版** として動作し、10 分経過後に通知を表示して通信を停止・操作をロックします。

* **柔軟な料金プラン**: 永続利用できる一括購入（買い切り）に加え、プロジェクト単位で手軽に利用できる月額・週額サブスクリプションをご用意。
* **安全なオンライン決済**: Stripe によるセキュアな決済に対応しています。
* **ライセンス配信メールと迷惑メール対策**: ご購入後のライセンスファイル・案内メールは送信元 **「sales@monaca-app-store.com」** より配信されます。セキュリティソフトやフィルタ設定により迷惑メールフォルダやゴミ箱に振り分けられる場合がございますので、メールが届かない場合は迷惑メールフォルダをご確認いただくか、事前に受信許可（ホワイトリスト登録等）をお願いいたします。
* **ライセンス未適用時の制限事項と完全なファイル互換性**:
  * ライセンス未配置または無効な PC（試用環境やノート PC 等）では、Excel アドイン（`GpibAddIn` / `TermAddIn`）およびスタンドアロン起動（`GPIB.exe` / `Term.exe` / `TermEmulator.exe`）ともに起動から 10 分間の期間限定版として動作します。
  * ライセンス有りのPC（本番測定環境等）へシートを移行すれば、何ら問題なく既存シーケンスも含めて一切の制限なく自動測定が実行可能であり、事前準備と本番測定のシームレスな分業を保証します。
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

※その他、記載されている会社名、製品名、サービス名などは各社の商標または登録商標です。
