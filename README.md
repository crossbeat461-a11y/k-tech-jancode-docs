# JAN Barcode Generator - Technical Design & Logic

![Environment](https://img.shields.io/badge/Environment-Microsoft_Excel-217346?logo=microsoft-excel)
![License](https://img.shields.io/badge/License-Proprietary-blue.svg)

本リポジトリは、Excel VBAを用いた「JANコード一括作成ツール」の設計思想および技術解説を目的としています。
This repository provides a technical overview and the design philosophy behind the Excel VBA-based JAN Barcode Generator.

[Buy Windows — $8](https://buymeacoffee.com/k_tech_studio/e/605204) / [Buy Mac — $8](https://buymeacoffee.com/k_tech_studio/e/605228)  
[Product LP](https://jancode-psi.vercel.app/) / [note Windows (¥1,000)](https://note.com/ktech_dev/n/nf2fc9e3e7bc0) / [note Mac (¥1,000)](https://note.com/ktech_dev/n/n2de43b9c2950)

---

## 🌎 Select Language

<details>
<summary><strong>🇯🇵 日本語解説を表示する (Click to expand)</strong></summary>

### 🛡️ 設計思想：Security & Offline-First
機密性の高い商品情報を扱う現場のセキュリティリスクを考慮し、「100%オフライン・外部依存ゼロ」で完結するように設計されています。

*   **高セキュリティ:** Web APIを利用しないため、インターネット環境のないクローズドなネットワーク内でも安全に使用可能です。
*   **高ポータビリティ:** 外部フォントやアドインのインストール権限がないPC環境でも、Excelさえあれば即座に動作します。

### 🧠 テクニカル・ディープダイブ

#### 1. Binary-to-Cell レンダリングエンジン
JAN規格（ガードバー、センターバー等）を独自のアルゴリズムで101ビットのバイナリシーケンス（1=黒, 0=白）に変換し、Excelのセル幅を0.08まで縮小して塗り分けます。
*   **高精度出力:** `CopyPicture` メソッドを採用。メタファイル形式（ベクトルデータに近い形式）でキャプチャするため、拡大・縮小してもバーがぼやけず、高い読み取り精度を維持します。

#### 2. スマート・バリデーション・ロジック
単なる計算ツールに留まらず、業務エラーを防ぐUI/UXをVBAで実装しています。
*   **論理チェック:** 標準(13桁)/短縮(8桁)を自動判別。チェックデジットの不一致を検出し、セルを青色反転（Interior.Color = 16711680）で強調表示します。
*   **精密なオブジェクト管理:** `Intersect` メソッドを用いて、特定の列にある画像のみを特定して削除・更新。既存の他の図形やレイアウトに影響を与えない安全なクリーンアップを実現しています。

</details>

<details>
<summary><strong>🇺🇸 English Description (Click to expand)</strong></summary>

### 🛡️ Design Philosophy: Security & Offline-First
This project is built with a **"100% Offline, Zero-Dependency"** approach to address security risks in professional environments handling sensitive product data.

*   **Security:** Operates entirely locally without Web APIs, making it safe for use in closed or restricted network environments.
*   **Portability:** Works instantly on any PC with Microsoft Excel, eliminating the need for admin-level font or add-in installations.

### 🧠 Technical Deep Dive

#### 1. Binary-to-Cell Rendering Engine
Converts JAN specifications into a 101-bit binary sequence (1=Black, 0=White). It uses ultra-narrow column widths (0.08) to render patterns directly within Excel cells.
*   **High-Precision Output:** Utilizes the `CopyPicture` method. Capturing as a metafile ensures that barcodes remain sharp even when resized, maintaining high scanning accuracy.

#### 2. Smart Validation Logic
Beyond simple calculation, the tool implements UI/UX features to prevent operational errors via VBA.
*   **Logic Check:** Automatically distinguishes between EAN-13 and EAN-8. It highlights check digit mismatches by color-coding cells in blue (Interior.Color = 16711680).
*   **Precise Object Management:** Uses the `Intersect` method to target and update only specific barcode images. This ensures a safe cleanup process that doesn't interfere with other worksheet elements.

</details>

---

## 🛠️ Environment
*   **Platform:** Microsoft Excel (VBA)
*   **Dependencies:** None (Native Excel features only)

## 👤 Author
**K-Tech Studio**
*   [Buy Windows — $8](https://buymeacoffee.com/k_tech_studio/e/605204)
*   [Buy Mac — $8](https://buymeacoffee.com/k_tech_studio/e/605228)
*   [note Windows](https://note.com/ktech_dev/n/nf2fc9e3e7bc0)
*   [note Mac](https://note.com/ktech_dev/n/n2de43b9c2950)
*   [Portfolio](https://k-tech-lab.vercel.app/)
*   [X (Twitter)](https://x.com/K_Tech_Dev)
*   [GitHub](https://github.com/crossbeat461-a11y)

&copy; 2026 K-Tech Studio. Stay curious.
