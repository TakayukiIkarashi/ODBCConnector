# ODBCConnector

ODBC 経由でいろいろなデータベースに接続し、クエリを発行する GUI ツールです。VB6 で開発しています。

<p align="center">
<a href="docs/img/cover.png"><img src="docs/img/cover.png" alt="ODBCConnector の表紙。SQL の入力欄と結果の表がある本体の画面" width="100%"></a>
</p>

## 主な機能

<table>
<tr>
<td width="50%" valign="top">
<a href="docs/img/main.png"><img src="docs/img/main.png" alt="ODBC Connector の本体の画面" width="100%"></a><br>
<b>クエリの実行</b><br>SQL を入力して実行し、結果を表で見ます。ウィンドウを複数開いて並べられます。
</td>
<td width="50%" valign="top">
<a href="docs/img/datasources.png"><img src="docs/img/datasources.png" alt="Windows の ODBC データ ソース アドミニストレーターの画面" width="100%"></a><br>
<b>ODBC で接続</b><br>Windows に登録したデータ ソースを選び、ログイン名とパスワードを指定して接続します。
</td>
</tr>
</table>

ほかに、次のことができます。

- SQL ファイルを開く・保存する
- SQL の整形（区切る語は `KEYWORD_ARRANGE.CSV`）
- キーワードの色分け（`KEYWORD_COLOR.csv`）
- クエリのタイムアウト時間の指定
- 文字列の検索・再検索、フォントの変更
- 結果をエクセルに貼り付け

## 使い方

1. 接続先のデータ ソースを、**32 ビットの** ODBC データ ソース アドミニストレーター（64 ビットの Windows では `C:\Windows\SysWOW64\odbcad32.exe`）で登録します。
2. `ODBCConnector.exe` を起動し、「ファイル」の「データ ソース接続」でデータ ソースを選びます。
3. SQL を入力し、「クエリ」の「実行」を選びます。

<p align="center">
<a href="docs/img/datasources-add.png"><img src="docs/img/datasources-add.png" alt="データ ソースの追加でドライバーを選ぶ画面" width="60%"></a>
</p>

くわしくは[掲載ページ](https://www.ikachi.org/software/odbc_connector.html)をご覧ください。

## 要るもの

- Windows と VB6 のランタイム
- `ODBCConnector.exe` は 32 ビットです。データ ソースと ODBC ドライバーも 32 ビットのものを登録してください。
- 32 ビットの OCX：`mscomctl.ocx`、`msdatgrd.ocx`、`comdlg32.ocx`、`richtx32.ocx`

<sub>画面の画像は、掲載ページで公開しているものです。画像を押すと大きく見られます。</sub>
