## 1. Download files（ファイルダウンロード）
> Download a zip file from release page.<br/>
> Unzip downloaded file.<br/>
> releaseページからzipファイルをダウンロード<br/>
> ダウンロードしたzipファイルを解凍<br/>
## 2. Import a class file to your VBA project（クラスファイルをインポート）
> Import a class file ("PadFlowLauncher.cls" in the unzipped folder) to your VBA Project.<br/>
> 解凍したzipファイル内の"PadFlowLauncher.cls"をVBAプロジェクトにインポート<br/>
## 3. Coding to module（モジュールにコードを記述）
> Coding to module.<br/>
> Example<br/>
> 標準モジュールにコードを記述<br/>
> 以下コード例
<pre>
With New PadFlowLauncher
    .runFlow "Flow_Name_You_Wanna_Execute"
End With
</pre>
