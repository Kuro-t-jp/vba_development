# Install Guide: VBA Development Skill

此スキル（`vba_development`）を別のPCで使用するための導入手順です。

## 1. インストール（Github経由）

移行先のPCで以下のコマンドを実行してください（Gitがインストールされている必要があります）。

```powershell
# スキルディレクトリに移動
cd $HOME\.gemini\antigravity\skills

# リポジトリをクローン
git clone https://github.com/YOUR_USERNAME/vba_development.git
```
※ `YOUR_USERNAME` はあなたのGithubユーザー名に置き換えてください。
※ `.gemini` フォルダが見つからない場合は、一度そのPCでAgentを使用すると自動作成されます。または手動で作成してください `mkdir -p $HOME\.gemini\antigravity\skills`。

## 2. 初回セットアップ

移行先のPCで初めて使用する前に、Excelのセキュリティ設定を行う必要があります。

1.  PowerShellを起動します。
2.  以下のコマンドを実行して、Excelのセキュリティ設定を更新します。
    ```powershell
    # 実行ポリシーの変更が必要な場合があります
    powershell -ExecutionPolicy Bypass -File "$HOME\.gemini\antigravity\skills\vba_development\scripts\enable_vba_trust.ps1"
    ```
    ※ エラーが出る場合は、Excelを開き「トラストセンター」→「マクロの設定」→「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」に手動でチェックを入れてください。

## 3. 動作確認

以下のコマンドでテスト実行してみることをお勧めします（Excelが開き、コードが注入されます）。

```powershell
powershell -ExecutionPolicy Bypass -File "$HOME\.gemini\antigravity\skills\vba_development\scripts\inject_vba.ps1" -VbaFilePath "path\to\your_macro.vba" -Live
```
