<p align="center">
  <img src="./assets/banner.svg" alt="Zorynto Kiten Google スプレッドシート連携" width="100%" />
</p>

<p align="center">
  <a href="./zorynto-sheets.gs">スクリプトを見る（zorynto-sheets.gs）</a> ·
  <a href="https://zorynto.com/addons/sheets">導入ガイド</a> ·
  <a href="https://app.zorynto.com/signup">無料 API キー取得（月 1,000 件）</a>
</p>

## 概要

Google スプレッドシートで選んだ 1 列の住所を **[Zorynto Kiten API](https://zorynto.com/models/kiten)** で分解・検証し、正規化住所・郵便番号・緯度経度・検証レベル・2 種類の指紋（`住所の指紋` / `地番の指紋`）を右の列へ書き込む Google Apps Script テンプレートです。

<p align="center">
  <img src="./assets/flow.svg" alt="Google スプレッドシート処理フロー" width="100%" />
</p>

## 導入手順（30 秒）

1. Google スプレッドシートを開き、上部メニューから **拡張機能 → Apps Script** を開きます。
2. 既定のコードをすべて消し、本リポジトリの **[zorynto-sheets.gs](./zorynto-sheets.gs)** を貼り付けて保存します。
3. スプレッドシートを再読み込みすると、上部メニューに **Zorynto → 住所を整える（サイドバー）** が追加されます。
4. 住所が入っている 1 列を選択し、サイドバーに [Zorynto ダッシュボード](https://app.zorynto.com/signup) の API キーを入力して実行します。

## セキュリティと仕様

- **API キーの分離保管**: `PropertiesService.getUserProperties()`（ご利用者個人の領域）に保存され、スプレッドシートのセルや共有相手には渡りません。
- **重複排除・空行スキップ**: 同じ住所は 1 回にまとめて送信し、空のセルは送信しません。
- **日付化防止**: 文字列列は書き込み前に書式を「書式なしテキスト（`@`）」へ設定するため、`1-2` が日付に変換されません。
- **Zero Data Retention**: 送信された住所テキストは Zorynto のサーバーに保存されません。

## テスト（ロジック検証）

```bash
npm install
npm run check
```

## 関連リンク

- [Google スプレッドシート連携ページ](https://zorynto.com/addons/sheets)
- [2,000 行を超える CSV の一括処理（Pay-As-You-Go）](https://app.zorynto.com/payg)
- [その他の Zorynto 公式アドオン](https://github.com/zorynto)

## ライセンス

[MIT License](./LICENSE)
