# docx-mcp

Claude Code 用の MCP サーバー。Microsoft Word (.docx) ファイルの読み込みを可能にします。

## 背景

Claude Code の Read ツールは `.pdf`、`.ipynb`、画像ファイルをネイティブサポートしていますが、`.docx` ファイルには非対応です。このMCPサーバーを導入することで、Claude Code から `.docx` ファイルの内容を直接読み取れるようになります。

## 提供ツール

### `read_docx`

`.docx` ファイルのテキスト全文を返します。

- 見出しは `#` マーカー付き
- テーブルは Markdown 形式で出力
- 段落は空行区切り

### `read_docx_structured`

`.docx` ファイルの構造化データを JSON で返します。

- `blocks`: 見出し（レベル付き）、段落（スタイル付き）、テーブル（行配列）
- `images`: 埋め込み画像のファイル名一覧
- `headers_footers`: ヘッダー・フッターのテキスト
- `metadata`: 段落数、テーブル数、画像数

## セットアップ

### 1. 依存ライブラリのインストール

```bash
pip install python-docx mcp
```

### 2. MCP 設定に登録

プロジェクトの `.mcp.json` または `~/.claude/settings.json` に以下を追加:

```json
{
  "mcpServers": {
    "docx": {
      "command": "python3",
      "args": ["run_server.py"],
      "cwd": "/path/to/docx-mcp"
    }
  }
}
```

### 3. Claude Code を再起動

再起動すると `docx` サーバーが自動的に接続されます。

## 使い方

Claude Code で `.docx` ファイルのパスを指定するだけで、自動的に `read_docx` ツールが呼び出されます。

```
「C:/path/to/document.docx を読んでください」
```

## ファイル構成

```
docx-mcp/
├── README.md          # このファイル
├── server.py          # FastMCP サーバー（ツール定義）
├── run_server.py      # エントリーポイント（stdio transport）
└── docx_parser.py     # python-docx を使った解析ロジック
```

## 技術仕様

- **Python**: 3.10+
- **MCP SDK**: `mcp` (FastMCP)
- **docx 解析**: `python-docx`
- **トランスポート**: stdio
