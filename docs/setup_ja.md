# SharePoint設定セットアップ

このガイドでは、MCPサーバーでSharePoint認証を設定するための詳細な手順を説明します。

## 目次

- [環境変数の設定](#環境変数の設定)
- [証明書の作成](#証明書の作成)
- [Azure ADアプリケーションの設定](#azure-adアプリケーションの設定)
- [ツール説明文のカスタマイズ](#ツール説明文のカスタマイズ)
- [リバースプロキシやトンネルの後ろで動かす場合](#リバースプロキシやトンネルの後ろで動かす場合)

## 環境変数の設定

`.env`ファイルを作成し、以下の設定を行います（`.env.example`を参考）：

### 共通設定（両方の認証方式共通）

```bash
# SharePoint設定
SHAREPOINT_BASE_URL=https://yourcompany.sharepoint.com
SHAREPOINT_TENANT_ID=your-tenant-id-here

# 認証モード（"certificate" または "oauth"）
# デフォルト: certificate
SHAREPOINT_AUTH_MODE=certificate

# 検索対象（複数指定可、カンマ区切り）
# オプション:
#   - @onedrive: OneDriveを検索に含める（SHAREPOINT_ONEDRIVE_PATHSが必要）
#   - @all: テナント全体を検索（セキュリティ上推奨されません）
#   - site-name: 特定のSharePointサイト名
# 例:
#   - 単一サイト: SHAREPOINT_SITE_NAME=team-site
#   - 複数サイト: SHAREPOINT_SITE_NAME=team-site,project-alpha,hr-docs
#   - OneDriveのみ: SHAREPOINT_SITE_NAME=@onedrive
#   - 混在: SHAREPOINT_SITE_NAME=@onedrive,team-site,project-alpha
SHAREPOINT_SITE_NAME=yoursite

# OneDrive設定（オプション）
# 形式: user@domain.com[:/folder/path][,user2@domain.com[:/folder/path]]...
# 例:
# SHAREPOINT_ONEDRIVE_PATHS=user@company.com,manager@company.com:/Documents/重要書類
# SHAREPOINT_ONEDRIVE_PATHS=user1@company.com:/Documents/プロジェクト,user2@company.com:/Documents/アーカイブ

# 検索設定（オプション）
SHAREPOINT_DEFAULT_MAX_RESULTS=20
SHAREPOINT_ALLOWED_FILE_EXTENSIONS=pdf,docx,xlsx,pptx,txt,md

# Excel処理制限（オプション）
# SHAREPOINT_EXCEL_MAX_FROZEN_ROWS=100       # 最大固定行数（DoS対策）
# SHAREPOINT_EXCEL_MAX_DATA_ROWS=10000       # 最大データ行数
# SHAREPOINT_EXCEL_MAX_DATA_COLS=2000        # 最大データ列数

# ツール説明文のカスタマイズ（オプション）
# SHAREPOINT_SEARCH_TOOL_DESCRIPTION=社内文書を検索します
# SHAREPOINT_DOWNLOAD_TOOL_DESCRIPTION=検索結果からファイルをダウンロードします
```

### 証明書認証設定（SHAREPOINT_AUTH_MODE=certificate）

```bash
# 証明書認証用クライアントID
SHAREPOINT_CLIENT_ID=your-client-id-here

# 証明書認証設定（ファイルパスまたはテキストのいずれかを指定）
# 優先順位: 1. テキスト、2. ファイルパス

# ファイルパスで指定する場合
SHAREPOINT_CERTIFICATE_PATH=path/to/your/certificate.pem
SHAREPOINT_PRIVATE_KEY_PATH=path/to/your/private_key.pem

# または、テキストで直接指定する場合（Cloud Run等での利用）
# テキストが設定されている場合、ファイルパスより優先されます
# SHAREPOINT_CERTIFICATE_TEXT="-----BEGIN CERTIFICATE-----\n...\n-----END CERTIFICATE-----"
# SHAREPOINT_PRIVATE_KEY_TEXT="-----BEGIN PRIVATE KEY-----\n...\n-----END PRIVATE KEY-----"
```

### OAuth認証設定（SHAREPOINT_AUTH_MODE=oauth）

**注**: OAuth認証はHTTPトランスポート（`--transport http`）が必要です

```bash
# OAuthクライアントID（Azure ADアプリの登録で取得）
# 未設定の場合は SHAREPOINT_CLIENT_ID にフォールバックします
# 通常は SHAREPOINT_CLIENT_ID のみ設定すれば両方の認証モードで使用できます
SHAREPOINT_OAUTH_CLIENT_ID=your-oauth-client-id-here

# OAuthクライアントシークレット（Azure ADアプリの「証明書とシークレット」で作成）
# OAuth認証モードでは必須
SHAREPOINT_OAUTH_CLIENT_SECRET=your-oauth-client-secret-here

# FastMCPサーバーのベースURL（OAuthコールバック用）
# Azure ADのリダイレクトURIは {SERVER_BASE_URL}/auth/callback になります
# デフォルト: http://localhost:8000
SHAREPOINT_OAUTH_SERVER_BASE_URL=http://localhost:8000

# 許可するMCPクライアントのリダイレクトURI（カンマ区切り、ワイルドカード対応）
# 未設定の場合: すべてのリダイレクトURIを許可（開発環境向け、本番環境では非推奨）
# 設定した場合: 指定されたパターンのみ許可（本番環境推奨）
# ローカル開発用:
# SHAREPOINT_OAUTH_ALLOWED_REDIRECT_URIS=http://localhost:*,http://127.0.0.1:*
# 本番環境用（例: Claude.ai統合）:
# SHAREPOINT_OAUTH_ALLOWED_REDIRECT_URIS=https://claude.ai/*,https://*.anthropic.com/*

# Authorizationヘッダーで直接渡されたトークンを受け付ける（「認証フロー」の方法2）
# SharePointが受け付けるトークンだけを受理します。信頼できるクライアントだけがサーバーに届く環境でのみ有効にしてください
# デフォルト: false（FastMCP OAuthフローで発行したトークンだけを受け付ける）
# SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN=true
```

## 証明書の作成

証明書ベース認証用の自己署名証明書を作成します：

```bash
mkdir -p cert
openssl genrsa -out cert/private_key.pem 2048
openssl req -new -key cert/private_key.pem -out cert/certificate.csr -subj "/CN=SharePointAuth"
openssl x509 -req -in cert/certificate.csr -signkey cert/private_key.pem -out cert/certificate.pem -days 365
rm cert/certificate.csr
```

作成されるファイル
- `cert/certificate.pem` - 公開証明書（Azure ADにアップロード）
- `cert/private_key.pem` - 秘密鍵（サーバーで使用）

## Azure ADアプリケーションの設定

認証方式に応じて、適切な設定を選択してください：

### オプションA: 証明書認証の設定（アプリケーション権限）

**1. Azure ADアプリケーションの登録**
1. [Azure Portal](https://portal.azure.com/) → EntraID → アプリの登録
2. 「新規登録」をクリック
3. アプリケーション名を入力（例: SharePoint MCP Server）
4. 登録ボタンをクリック

**2. 証明書のアップロード**
1. 作成したアプリを選択 → 「証明書とシークレット」
2. 「証明書」タブで「証明書のアップロード」をクリック
3. 作成した `cert/certificate.pem` をアップロード

**3. API権限の設定**
1. 「API権限」タブに移動
2. 「権限の追加」→「Microsoft Graph」→「アプリケーションの権限」
3. 以下の権限を追加
   - `Sites.FullControl.All` - SharePointサイトへのフルアクセス
4. 「管理者の同意を与える」をクリック

**4. 必要な情報の取得**
- テナントID: 「概要」ページのディレクトリ（テナント）ID
- クライアントID: 「概要」ページのアプリケーション（クライアント）ID

### オプションB: OAuth認証の設定（ユーザー権限）

**1. Azure ADアプリケーションの登録**
1. [Azure Portal](https://portal.azure.com/) → EntraID → アプリの登録
2. 「新規登録」をクリック
3. 以下を入力：
   - 名前: SharePoint MCP OAuth Client
   - サポートされているアカウントの種類: この組織ディレクトリのみのアカウント
   - リダイレクトURI: Web - `http://localhost:8000/auth/callback`
4. 「登録」をクリック

**2. クライアントシークレットの設定**
1. 作成したアプリを選択 → 「証明書とシークレット」
2. 「新しいクライアントシークレット」をクリック
3. 説明を追加（例: MCP Server Secret）
4. 有効期限を設定（例: 24ヶ月）
5. 「追加」をクリック
6. **重要**: シークレット値をすぐにコピー（再表示されません）
7. この値を `SHAREPOINT_OAUTH_CLIENT_SECRET` 環境変数に保存

**3. 認証の設定**
1. 作成したアプリを選択 → 「認証」
2. 「プラットフォームの構成」で、リダイレクトURIが `http://localhost:8000/auth/callback` に設定されていることを確認
3. 「詳細設定」で：
   - パブリッククライアントフローを許可: いいえ
4. 変更を保存

**4. API権限の設定（委任された権限）**
1. 「API権限」タブに移動
2. 「権限の追加」→「SharePoint」→「委任された権限」
3. 以下の権限を追加：
   - `AllSites.Read` - すべてのサイトコレクション内のアイテムを読み取る
   - `AllSites.Write` - すべてのサイトコレクション内のアイテムを読み書きする（ファイルダウンロードに必要な場合）
   - `User.Read` - ユーザープロファイルを読み取る（自動的に追加）
4. 「管理者の同意を与える」をクリック（管理者の同意が必要）

**5. 必要な情報の取得**
- テナントID: 「概要」ページのディレクトリ（テナント）ID
- OAuthクライアントID: 「概要」ページのアプリケーション（クライアント）ID
- OAuthクライアントシークレット: 手順2で取得したシークレット値

**6. 認証フロー**

このMCPサーバーのOAuth認証は2つのトークン取得方法をサポートします：

**方法1: FastMCP OAuthフロー（推奨）**

**FastMCPのOIDCProxy**によって処理され、安全な2層認証を実装します：

1. **MCPクライアント認証**: MCPクライアントがFastMCPサーバーに接続し、FastMCPがMicrosoft Entra IDでユーザー認証（PKCEを使用）
2. **SharePoint APIアクセス**: 認証されたユーザーのトークンでSharePoint APIにアクセス（委任された権限: AllSites.Read/Write）

特徴：
- 手動でブラウザログイン不要 - MCPクライアントがOAuthフローを自動処理
- PKCEによりトークンの傍受を防止
- トークンはFastMCPによって管理・検証
- `/auth/callback` エンドポイントをOAuthコールバックに使用
- 動的ポート対応（例: http://localhost:6274/oauth/callback）

**サインイン情報の保存先**: FastMCPのOIDCProxyは、登録したMCPクライアントと、サインインごとのトークンを、`$FASTMCP_HOME/oauth-proxy/` 以下の暗号化したファイルに保存します（Linuxのデフォルト: `~/.local/share/fastmcp/oauth-proxy/`）。サーバーがこのファイルを読めないときは、MCPクライアントのサインインし直しが必要です。ファイルが失われたとき（永続ストレージなしでコンテナを作り直した場合など）、ファイルを共有していない別のサーバーインスタンスがリクエストを受けたとき、`SHAREPOINT_OAUTH_CLIENT_SECRET` を変えたとき（暗号化の鍵はこの値から作られます）が該当します。0.5.2以前のバージョンから更新したときも、そのバージョンで接続していたMCPクライアントはサインインし直す必要があります。0.5.2以前は登録情報を別の場所に保存し、クライアントにMicrosoftのトークンを渡していたためです。コンテナを再起動してもサインインを保つには、永続ストレージをマウントし、`FASTMCP_HOME` にそのパスを設定してください。MCPクライアントに「Client Not Registered」と表示されたときは、クライアントがこのサーバー用に保存した認証情報を削除してから、接続し直してください。

**方法2: Authorizationヘッダーで直接トークンを渡す（HTTPトランスポート専用）**

テスト、カスタム統合、既存のトークン管理システム向けの高度なシナリオ：

**重要**: この方法は `--transport http` モードが必要です。stdioモード（Claude Desktopなどの標準MCPクライアントで使用）では利用できません。

- `SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN=true` を設定する（デフォルトでは無効）
- 外部でアクセストークンを取得（Azure CLI、カスタムスクリプトなど）
- HTTP経由でMCPツールを呼び出す際に `Authorization: Bearer <token>` HTTPヘッダーでトークンを渡す
- サーバーはOAuthフローを実行せず、提供されたトークンを直接使用
- 主にテスト、デバッグ、カスタムHTTPベース統合向け

Azure CLIを使用した例：
```bash
# SharePoint用のトークンを取得
az account get-access-token --resource https://yourtenant.sharepoint.com --query accessToken -o tsv

# curlでMCPサーバーを直接テスト
curl -X POST http://localhost:8000/mcp \
  -H "Authorization: Bearer <token>" \
  -H "Content-Type: application/json" \
  -d '{"method": "sharepoint_docs_search", "params": {"query": "test"}}'
```

**注意**: 標準MCPクライアント（Claude Desktopなど）はstdioトランスポートを使用するため、この方法は使用できません。標準MCPクライアントには方法1（FastMCP OAuthフロー）を使用してください。

**セキュリティ上の注意**: トークンが必要なSharePointスコープ（`https://<tenant>.sharepoint.com/.default`）を持つことを確認し、トークンの有効性と更新を自分で管理してください。トークンはSharePoint向けに発行されたもので、Microsoftは自分が持っていないAPI向けのトークンを検証したり読んだりしないよう求めているため、サーバーはトークンの署名やクレームを読みません。代わりに、トークンを受け付ける前に、SharePointのルートサイト（`<SHAREPOINT_BASE_URL>/_api/web`）にトークンを送り、SharePointに判断させます。SharePointが2xxか403（トークンは有効だが、ユーザーがルートサイトを開けない）を返したときは、トークンを受け付け、5分間は確かめ直しません。SharePointが401を返したときは、リクエストを401で拒否します。SharePointがそれ以外を返したときや、SharePointに届かないときも、リクエストを401で拒否し、次のリクエストでトークンを確かめ直します。そのため、新しいトークンでの最初のリクエストは、SharePointへのリクエスト1回分待ちます。SharePointがテナントで受け付けるトークンを持つ相手なら誰でもこのサーバーを使えます。また、SharePointが拒否するトークンでのリクエストのたびに、SharePointへのリクエストが1回発生します。この方法は、信頼できるクライアントだけがサーバーに届く環境でのみ有効にし、サーバーのポートをほかのネットワークに公開している構成では有効にしないでください。たとえば、このリポジトリのDockerfileは `0.0.0.0` で待ち受け、`compose.yaml` はホストの8000番ポートを公開します。

**両方の方法を使う場合**: `SHAREPOINT_OAUTH_ALLOW_DIRECT_TOKEN=true` を設定すると、OIDCProxyが受け付けなかったトークンは、直接渡したトークンとして確かめられます。サインイン情報を失う前にプロキシが発行したトークンはSharePointが拒否するため、サーバーは401を返し、方法1でサインインしたMCPクライアントはサインインし直せます。そのときクライアントに「Client Not Registered」と表示された場合は、上の「サインイン情報の保存先」を参照してください。

## ツール説明文のカスタマイズ

MCPツールの説明文を日本語などにカスタマイズできます

- `SHAREPOINT_SEARCH_TOOL_DESCRIPTION`: 検索ツールの説明文（デフォルト: "Search for documents in SharePoint"）
- `SHAREPOINT_DOWNLOAD_TOOL_DESCRIPTION`: ダウンロードツールの説明文（デフォルト: "Download a file from SharePoint"）

例：
```bash
SHAREPOINT_SEARCH_TOOL_DESCRIPTION=社内文書を検索します
SHAREPOINT_DOWNLOAD_TOOL_DESCRIPTION=検索結果からファイルをダウンロードします
```

## ツールの無効化

特定のツールを無効化して、AIのコンテキスト使用量を削減できます

- `SHAREPOINT_DISABLED_TOOLS`: 無効化するツールのカンマ区切りリスト

利用可能なツール名
- `sharepoint_docs_search`
- `sharepoint_docs_download`
- `sharepoint_excel`

例：
```bash
# Excel操作のみ無効化
SHAREPOINT_DISABLED_TOOLS=sharepoint_excel

# 複数ツールを無効化
SHAREPOINT_DISABLED_TOOLS=sharepoint_excel,sharepoint_docs_download
```

ツールが無効化されると、MCPサーバーに登録されず、ツール一覧に表示されなくなります。すべての機能を必要としないAIクライアントのコンテキストサイズを削減するのに役立ちます。

## リバースプロキシやトンネルの後ろで動かす場合

サーバーがループバックのアドレス（`--host` のデフォルトの `127.0.0.1` や `localhost`）で待ち受けるとき、FastMCPは `/mcp` とOAuthのエンドポイントを含むすべてのリクエストで `Host` ヘッダーを検査します。受け付けるのは `127.0.0.1`・`localhost`・`::1` とサーバーが待ち受けるアドレスだけで、それ以外の `Host` のリクエストは `421 Misdirected Request` で拒否します。どちらの認証方式でも同じです。Dockerイメージの `0.0.0.0` のように、ほかのアドレスで待ち受けるときは検査しません。

サーバーの前に置いたリバースプロキシやトンネルが、公開しているホスト名を `Host` ヘッダーでそのまま渡す場合（Caddyはデフォルトでそうします。nginxは `proxy_set_header Host $host;` を書いた場合にそうなります）は、そのホスト名を `FASTMCP_HTTP_ALLOWED_HOSTS` に追加してください。値はJSONの配列で書きます。ホスト名だけを書くと、サーバーが起動しません。

```bash
FASTMCP_HTTP_ALLOWED_HOSTS='["mcp.example.com"]'
```

FastMCPは `Host` ヘッダーを検査するとき、ブラウザーがPOSTリクエストに付ける `Origin` ヘッダー（OAuthフローの同意画面で承認するときなど）も検査します。プロキシでHTTPSを終端する場合は、プロキシが `X-Forwarded-Proto: https` を送る必要があります。送らないと、サーバーはリクエストをHTTPとして扱い、`403 Forbidden Origin` で拒否します。Caddyはこのヘッダーをデフォルトで送ります。nginxでは `proxy_set_header X-Forwarded-Proto $scheme;` を追加してください。

プロキシが、公開しているホスト名ではなく転送先のアドレスを `Host` ヘッダーで渡す場合は、`Host` の検査は通りますが、OAuthフローの同意画面での承認が `403 Forbidden Origin` で拒否されます。nginxはデフォルトでそうします。`proxy_pass http://127.0.0.1:8000;` だけを書くと、サーバーには `Host: 127.0.0.1:8000` が届きます。FastMCPは、ブラウザーが送る `Origin`（`https://mcp.example.com`）を、リクエストのスキームと `Host` から作ったオリジンと比べ、一致しないため拒否します。`FASTMCP_HTTP_ALLOWED_HOSTS` の設定や `X-Forwarded-Proto` では直りません。次のどちらかを行ってください。

- プロキシが公開しているホスト名を `Host` ヘッダーで渡すようにし（nginxでは `proxy_set_header Host $host;`）、ここまでの手順どおりに設定します。
- 公開しているオリジンを `FASTMCP_HTTP_ALLOWED_ORIGINS` に追加します。値はJSONの配列で書きます。配列でない値を書くと、サーバーが起動しません。

```bash
FASTMCP_HTTP_ALLOWED_ORIGINS='["https://mcp.example.com"]'
```
