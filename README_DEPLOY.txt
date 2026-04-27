mail_print_tool 配布手順

1. 配布用ファイルを作る
   - mail_print_tool フォルダで build_package.cmd をダブルクリックします。
   - 初回は .venv の作成と必要ライブラリのインストールを自動で行います。
   - 完了すると、次の 2 つが作成されます。
     - package\MailPrintTool
     - package\MailPrintTool.zip

2. 実際に配るもの
   - 基本は package\MailPrintTool.zip を配ってください。
   - ZIP が使いにくい場合は package\MailPrintTool フォルダをそのまま渡してもかまいません。
   - build フォルダや dist フォルダは配布不要です。

3. 利用者への案内文
   - ZIP を受け取ったら展開してください。
   - 展開したフォルダの中で InstallMailPrintTool.cmd をダブルクリックしてください。
   - セットアップ後はアプリが自動で起動します。
   - 次回からは、デスクトップの「Mail Print Tool」から起動してください。

4. この方法の利点
   - 利用者は Python を入れる必要がありません。
   - 管理者権限なしで使えます。
   - インストーラをダブルクリックするだけでローカル PC に配置されます。
   - デスクトップとスタートメニューに起動用ショートカットが自動作成されます。
   - インストール完了後、そのままアプリが開くので初回案内が簡単です。

5. 配布前の確認
   - package\MailPrintTool の中に、最低でも次があることを確認してください。
     - MailPrintTool.exe
     - _internal
     - InstallMailPrintTool.cmd
     - README_USER.txt
   - sample_addresses.csv が入っていれば、利用者が最初の練習に使えます。

6. 更新版を配るとき
   - 新しい package\MailPrintTool.zip を渡してください。
   - 利用者には、前回と同じように InstallMailPrintTool.cmd をもう一度実行してもらってください。

7. SmartScreen が出る場合
   - ZIP を右クリックし、プロパティの「ブロックの解除」または「許可する」があれば有効にしてから展開してください。
   - 社内配布や USB 配布なら、そのままフォルダで渡す方が簡単な場合があります。

8. 重要
   - ZIP の中から直接 EXE を起動させないでください。
   - 必ず展開後に InstallMailPrintTool.cmd を実行してもらってください。
   - 利用者向け案内には README_USER.txt をそのまま渡してください。
