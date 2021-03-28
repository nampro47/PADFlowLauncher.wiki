## 1. Download files（ファイルダウンロード）
> Download a zip file from release page.<br/>
> Unzip downloaded file.<br/>
> <br/>
> releaseページからzipファイルをダウンロード<br/>
> ダウンロードしたzipファイルを解凍<br/>
## 2. Import a class file to your VBA project（クラスファイルをインポート）
> Import a class file ("PadFlowLauncher.cls" in the unzipped folder) to your VBA Project.<br/>
> <br/>
> 解凍したzipファイル内の"PadFlowLauncher.cls"をVBAプロジェクトにインポート<br/>
## 3. VBA reference settings（参照設定）
> This class need reference settings.<br/>
> Please set two references.<br/>
> <br/>
> このクラスには参照設定が必要です。<br/>
> 以下2つ参照設定してください。<br/>
> <br/>
> * UIAutomationClient<br/>
> * Windows Script Host Object Model<br/>
## 4. Coding to module（モジュールにコードを記述）
> Coding to module.<br/>
> Example<br/>
> <br/>
> 標準モジュールにコードを記述<br/>
> 以下コード例
<pre>
With New PadFlowLauncher
    .runFlow "Flow_Name_You_Wanna_Execute"
End With
</pre>
> If your environment requires it, set the windowTile, PADexePath, buttonName Properties.<br/>
> The default is the Japanese environment settings.<br/>
> <br/>
> 必要に応じて、windowTile, PADexePath, buttonNameプロパティを設定してください。<br/>
> Power Automate Desktop のバージョンによって設定が必要になる可能性があります。<br/>
