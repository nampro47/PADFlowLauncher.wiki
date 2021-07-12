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
> Create a sub procedure. Set the scope to public.<br/>
> <br/>
> 標準モジュールにコードを記述<br/>
> スコープをpublicにしてsubプロシージャを作成。<br/>
<p>Example（例）</p>
<pre>
Public Sub scheduleRun()
    With New PadFlowLauncher
        .runFlow "Flow_Name_You_Wanna_Execute"
    End With
End Sub
</pre><br/>
<p>Exaple2（例2）</p>
When setting windowTitle property<br/>
windowTitleを設定する場合
<pre>
Public Sub scheduleRun()
    With New PadFlowLauncher
        .windowTitle = "Power Automate Desktop"
        .runFlow "Flow_Name_You_Wanna_Execute"
    End With
End Sub
</pre>

> If your environment requires it, set the windowTile, PADexePath, buttonName Properties.<br/>
> The default is the Japanese environment settings.<br/>
> Property settings must be set before using the runFlow method.<br/>
> <br/>
> 必要に応じて、windowTile, PADexePath, buttonNameプロパティを設定してください。<br/>
> Power Automate Desktop のバージョンによって設定が必要になる可能性があります。<br/>
> プロパティの設定はrunFlowメソッドを使用する前に設定する必要があります。<br/>

## 5. Create a VBScript file（スクリプトファイルを作成）
> Create a VBscript file that calls the procedure created in 4.<br/>
> <br/>
> 4で作成したプロシージャを呼び出すVBスクリプトファイルを作成<br/>
<p>Example（例）</p>
<pre>
With CreateObject("Excel.Application")
    Dim objWkBook
    Set objWkBook = .Workbooks.Open("MacroFilePath", , True)
    .Run "scheduleRun"
    objWkBook.Close False
End With
</pre>

## 6. Set up task scheduler（タスクスケジューラの設定）
> The detailed setting method of the task scheduler is not explained here.<br/>
> <br/>
> ここではタスクスケジューラの細かい設定方法は説明しません。<br/>
<p>
Operation（操作）<br/>
Program/Script : "C:\Windows\System32\wscript.exe"<br/>
Add Argument : "C:\tmp\schedule.vbs"<br/>
（Specify the file created in 5. 5で作成したファイルを指定）<br/>
</p>
