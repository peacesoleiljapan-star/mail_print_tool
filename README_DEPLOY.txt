mail_print_tool 配布手順

1. 配布用ファイルを作る
   - mail_print_tool フォルダで build_package.cmd を実行します。
   - 初回は .venv の作成、requirements.txt のインストール、PyInstaller の実行を自動で行います。
   - build_package.ps1 は build / dist / package を整理してから、配布用ファイルを作り直します。
   - 完了すると、次の 2 つが作成されます。
     - package\MailPrintTool
     - package\MailPrintTool.zip

2. 実際に配るもの
   - 基本は package\MailPrintTool.zip を配ってください。
   - ZIP が扱いにくい場合は package\MailPrintTool フォルダをそのまま渡してもかまいません。
   - build フォルダと dist フォルダは中間生成物なので配布不要です。

3. package\MailPrintTool に入る主なファイル
   - MailPrintTool.exe
   - _internal
   - InstallMailPrintTool.cmd
   - README.md
   - README_USER.txt
   - README_DEPLOY.txt
   - sample_addresses.csv

4. 配布前の確認
   - package\MailPrintTool の中に上記ファイルがそろっていることを確認してください。
   - 可能なら一度 MailPrintTool.exe を起動し、画面が開くことを確認してください。
   - 長3封筒を使う運用なら、料金後納印、差出人一覧、封筒スタンプの表示も事前確認してください。

5. 利用者への案内文
   - ZIP を受け取ったら展開してください。
   - 展開したフォルダの中で InstallMailPrintTool.cmd を実行してください。
   - セットアップ後はアプリが自動で起動します。
   - 次回からは、デスクトップの Mail Print Tool から起動してください。

6. この方法の利点
   - 利用者は Python を入れる必要がありません。
   - 管理者権限なしで使えます。
   - インストーラを実行するだけでローカル PC に配置されます。
   - デスクトップとスタートメニューにショートカットが自動作成されます。

7. 更新版を配るとき
   - 新しい package\MailPrintTool.zip を渡してください。
   - 利用者には、前回と同じように InstallMailPrintTool.cmd をもう一度実行してもらってください。

8. SmartScreen や ZIP のブロックに注意する
   - ZIP を右クリックし、プロパティの ブロックの解除 または 許可する があれば有効にしてから展開してください。
   - ZIP 作成時にファイルロックで失敗した場合は、package\MailPrintTool フォルダをそのまま配布しても運用できます。

9. 重要
   - ZIP の中から直接 EXE を起動させないでください。
   - 必ず展開後に InstallMailPrintTool.cmd を実行してもらってください。
   - 利用者向けの案内は README_USER.txt をそのまま渡せば足ります。
