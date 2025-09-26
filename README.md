# 📊 見積書ジェネレーター

動画制作・静止画制作の見積書を簡単に作成できるStreamlitアプリケーションです。

## ✨ 主な機能

- **料金表選択**: 新規制作・改訂の項目をチェックボックスで選択
- **オプション管理**: QRコード差し替え、AI音声作成など追加サービス
- **自由記入明細**: カスタム項目の動的追加・削除
- **自動計算**: 小計→値引き→課税対象額→消費税→総合計をリアルタイム計算
- **Excel出力**: 日本の標準的な見積書形式でExcelファイル生成
- **CSV出力**: Google Sheets用フォーマット対応

## 🚀 クイックスタート

### ローカル実行
```bash
# 1. 必要なライブラリをインストール
pip install streamlit openpyxl pandas

# 2. アプリケーション起動
streamlit run app.py

# 3. ブラウザで http://localhost:8501 にアクセス
```

### Docker実行
```bash
# 1. Dockerイメージをビルド
docker-compose up -d

# 2. ブラウザで http://localhost:8501 にアクセス
```

## 🌐 他の人と共有する方法

### 最も簡単：Streamlit Community Cloud（無料）
1. GitHubでリポジトリを作成
2. [share.streamlit.io](https://share.streamlit.io) でアカウント作成
3. リポジトリを選択してデプロイ
4. 自動発行されるURLを共有

### 社内利用：Docker + 社内サーバー
```bash
# サーバーで実行
docker-compose up -d

# アクセスURL
http://[サーバーIP]:8501
```

### その他のオプション
- **Railway**: 月$5のクレジット付き
- **Render**: Dockerファイル対応
- **Heroku**: 月$7〜

詳細は [deployment-options.md](deployment-options.md) を参照

## 📋 使い方

### 1. 基本情報入力（サイドバー）
- クライアント名（必須）
- 担当者名
- 品名（プロジェクト名）
- 見積番号（自動生成）
- 発行日・有効期限
- 税率・値引き

### 2. 見積項目選択
- **新規制作タブ**: 動画・静止画制作の料金表
- **改訂タブ**: 改訂作業の料金表
- **オプションタブ**: 追加サービス選択
- **自由記入タブ**: カスタム明細追加

### 3. 見積書生成
- **確認＆エクスポートタブ**で内容確認
- **Excel見積書を作成**ボタンでExcelダウンロード
- **Google Sheets用CSVを作成**でCSVダウンロード

## 💡 計算仕様

1. 明細はすべて**税抜単価 × 数量**で小計計算
2. **小計合算 − 値引き = 課税対象額**（0未満にならないようガード）
3. **消費税 = 課税対象額 × 税率**（四捨五入）
4. **総合計 = 課税対象額 + 消費税**

## 📁 ファイル構成

```
├── app.py                    # メインアプリケーション
├── Dockerfile               # Docker設定
├── docker-compose.yml       # Docker Compose設定
├── requirements.txt         # Python依存関係
├── README.md               # このファイル
├── deployment-options.md    # デプロイ方法詳細
└── chrome-extension-research.md  # Chrome拡張調査結果
```

## 🔧 カスタマイズ

### 料金表の変更
`app.py`の以下の部分を編集：
```python
PRICE_TABLE = {
    "新規制作": [
        {"category": "動画", "name": "項目名", "base_price": 価格},
        # 項目追加
    ],
    # ...
}

OPTIONS = [
    {"name": "オプション名", "tiers": [{"label": "ラベル", "price": 価格}]},
    # オプション追加
]
```

### 会社情報の変更
Excel生成部分の会社情報を編集：
```python
company_info = [
    "発行元:",
    "あなたの会社名",
    "住所",
    "TEL: 電話番号",
    "Email: メールアドレス"
]
```

## 📞 サポート

質問や不具合報告は以下まで：
- Issues: GitHubのIssue機能をご利用ください
- Email: [your-email@example.com]

## 📄 ライセンス

MIT License - 商用・非商用問わず自由にご利用いただけます。

---

💡 **Tips**:
- 見積番号は日付ごとに自動カウントアップされます
- 値引きが小計を超える場合は自動で0円に調整されます
- Excelファイルは日本の標準的な見積書形式で出力されます