# VBA-q

KX Systems が公開している公式 C# クライアント
[`CSharpKDB`](https://github.com/KxSystems/csharpkdb) をラップし、
Excel VBA から kdb+ に接続して q を実行するための COM ライブラリです。

VBA では `CreateObject("VbaQ.Connection")` として利用できます。
接続先の kdb+ は別プロセスまたは別サーバー上で起動しており、q を Excel 内へ
組み込む方式ではありません。

## 主な機能

- q式・q関数の同期実行
- VBAの値、1次元配列、2次元配列をq引数へ変換
- qベクターを1始まりのVBA配列へ変換
- qテーブルを「先頭行が列名」の2次元VBA配列へ変換
- kdb+の `long` をVBAの32bit `Long` へ丸めず、`Variant/Decimal` で返却
- TLS接続と `username:password` 認証
- 32bit / 64bit Office向けCOM登録
- 接続状態を保護したスレッド同期

## 動作要件

### 利用環境

- Windows版Excelの32ビット版または64ビット版。ほかのWindows版VBAホストでも利用できます
- .NET Framework 4.8以降の4.xランタイム
- Windows PowerShell 5.1
- ネットワークから到達可能なkdb+プロセス

### ソースから配布ZIPを作る環境

- Windows
- .NET 8 SDK（8.0.400以降の8.0系）
- .NET Framework 4.8または4.8.1のDeveloper Pack（型ライブラリの生成に `TlbExp.exe` を使用）

## セットアップ

管理者権限は不要です。COM登録は現在のWindowsユーザーの
`HKEY_CURRENT_USER\Software\Classes` に保存されます。

1. [GitHub Releases](https://github.com/math-hiyoko/VBA-q/releases) のAssetsから `VbaQ-<version>-win.zip` をダウンロードします。配布ZIPがない場合は[ソースからビルド](#ソースからビルド)できます。
2. ZIPの入手元を確認し、Windowsの「プロパティ」に「許可する」または「ブロックの解除」が表示される場合は、展開前に適用します。
3. ZIPをユーザーが管理できるローカルフォルダー（例 `%LOCALAPPDATA%\VbaQ`）に展開し、Excelを終了します。
4. Excelを使うWindowsユーザーで通常権限のWindows PowerShellを開き、展開先で次を実行します。

```powershell
Set-ExecutionPolicy -Scope Process RemoteSigned
.\Register-VbaQ.ps1
```

`-Scope Process` の設定は開いているPowerShellセッションにだけ適用されます。
組織のグループポリシーが設定されている場合は、そのポリシーが優先されます。

既定では64ビットWindowsで32ビット版・64ビット版の両方、32ビットWindowsで
32ビット版を登録します。登録対象を絞る場合は、Excelのビット数に合わせて指定できます。

```powershell
.\Register-VbaQ.ps1 -Architecture x86
.\Register-VbaQ.ps1 -Architecture x64
```

登録後は同じユーザーでExcelを通常権限で開き直してください。
遅延バインディングの `CreateObject("VbaQ.Connection")` は参照設定不要です。
VBEのイミディエイトウィンドウで `? CreateObject("VbaQ.Connection").Version` を
実行すると、kdb+に接続する前にCOM登録を確認できます。
早期バインディングでは、VBEの「ツール」→「参照設定」→「参照」から
32ビット版Excelなら `VbaQ.x86.tlb`、64ビット版Excelなら `VbaQ.x64.tlb` を選択します。

登録先は展開したDLLと型ライブラリのパスです。更新やフォルダー移動の際は
Excelを終了し、新しい展開先で登録をやり直してください。早期バインディングの
既存ブックで参照が見つからない場合は、新しい展開先の型ライブラリを選び直します。

## 最短のVBA例

```vba
Option Explicit

Public Sub VbaQSmokeTest()
    Dim qClient As Object
    Dim result As Variant

    Set qClient = CreateObject("VbaQ.Connection")
    qClient.Open "127.0.0.1", 5001

    result = qClient.Execute("2+40")
    Debug.Print result

    qClient.Close
End Sub
```

接続前に、kdb+側で `q -p 5001` などポートを開いてください。
VBEへインポートできる完全な例は [`examples/VbaQDemo.bas`](examples/VbaQDemo.bas)
にあります。

## qテーブルをワークシートへ書き出す

```vba
Public Sub LoadTrade()
    Dim qClient As Object
    Dim values As Variant
    Dim rows As Long
    Dim columns As Long

    Set qClient = CreateObject("VbaQ.Connection")
    qClient.Open "127.0.0.1", 5001

    values = qClient.Execute("select from trade")
    rows = UBound(values, 1) - LBound(values, 1) + 1
    columns = UBound(values, 2) - LBound(values, 2) + 1
    ActiveSheet.Range("A1").Resize(rows, columns).Value = values

    qClient.Close
End Sub
```

配列の先頭行にはqテーブルの列名が入ります。配列の下限は1です。

## 引数付きq関数

qへVBA値を渡す場合、1～3引数は専用メソッドを利用できます。

```vba
result = qClient.Execute2("{[x;y] x+y}", 20, 22)
```

引数をまとめて渡す場合は1次元VBA配列を使います。

```vba
result = qClient.ExecuteWithArgs( _
    "{[x;y;z] x+y+z}", _
    Array(10, 20, 12))
```

`Execute1` へ `Range.Value2` のような2次元配列を渡すと、q側には「行ごとの
リスト」として送信されます。`ExecuteWithArgs` 自体の引数配列は1次元である
必要があります。

## 認証・TLS

```vba
qClient.OpenWithCredentials _
    "kdb.example.com", 5001, "user:password", True
```

第4引数はTLSの有効・無効です。ユーザー名やパスワードは接続時にのみ使用され、
ラッパーのプロパティとして保持しません。

送受信タイムアウトは接続前・接続後のどちらでも設定できます。`0` はタイムアウト
なしです。

```vba
qClient.SendTimeoutMilliseconds = 5000
qClient.ReceiveTimeoutMilliseconds = 30000
qClient.Open "127.0.0.1", 5001
```

## 公開API

| メンバー | 説明 |
| --- | --- |
| `Open(host, port)` | kdb+へ接続。ユーザー名は実行ユーザーを使用 |
| `OpenWithCredentials(host, port, userPassword, useTls)` | `user:password` とTLSを指定して接続 |
| `Close` | 接続を閉じる。再呼び出し可能 |
| `Execute(expression)` | q式を実行 |
| `Execute1(expression, arg1)` | 引数1個のq関数を実行 |
| `Execute2(expression, arg1, arg2)` | 引数2個のq関数を実行 |
| `Execute3(expression, arg1, arg2, arg3)` | 引数3個のq関数を実行 |
| `ExecuteWithArgs(expression, arguments)` | q関数の引数を1次元配列で渡して実行 |
| `IsConnected` | 接続オブジェクトが存在する場合にTrue |
| `Host`, `Port` | 最後に接続した宛先 |
| `Version` | `VbaQ.dll` のバージョン |
| `SendTimeoutMilliseconds` | 送信タイムアウト。単位はミリ秒 |
| `ReceiveTimeoutMilliseconds` | 受信タイムアウト。単位はミリ秒 |

`Close` 後に再度 `Open` できます。実行中の呼び出しとクローズは同時に行わず、
1つの接続から順番に実行されます。

## 型変換

| q / C# KDB値 | VBA側 |
| --- | --- |
| boolean, byte, short, int, real, float, char, symbol | 対応するVariant値または文字列 |
| long (`j`) | `Variant/Decimal` |
| GUID | 文字列 |
| date, timestamp | `Date`相当 |
| month | `YYYY-MM` 文字列 |
| minute, second, timespan, time | OLE日付と同じ1日を1とする実数 |
| null | `Empty` |
| vector | 1始まりの1次元Variant配列 |
| table / keyed table | 1始まりの2次元Variant配列（先頭行は列名） |
| dictionary | `Key` / `Value` の2列配列 |

qの文字列は文字のベクター（C#側では `char[]`）なので、直接の戻り値や一般
リスト内ではVBAの文字列へ結合します。VBAの文字列引数は公式C#クライアントの
型対応に従いqのsymbol値として送信されます。qの文字ベクターが必要な場合は、
q関数側で文字列へ変換してください。

VBAの `Null`、`Empty`、`Nothing` はqのnull型を一意に決められないため、引数
としてはエラーになります。必要な型のnullはq式側で生成してください。

## セキュリティ

q式は接続先kdb+上のコードとして実行されます。`qClient.Execute` へワークシート
入力や外部入力をそのまま文字列連結しないでください。値を渡す場合は
`Execute1`、`Execute2`、`Execute3`、`ExecuteWithArgs` を使い、q関数側へ引数
として渡してください。

また、本ラッパーは資格情報を保存しません。VBAソースやブック内へ平文パスワード
を埋め込まない運用を推奨します。

## COM登録の解除

Excelを終了し、VbaQの展開フォルダーで通常権限のPowerShellから実行します。

```powershell
Set-ExecutionPolicy -Scope Process RemoteSigned
.\Unregister-VbaQ.ps1
```

既定では現在のユーザーの登録をすべて解除します。解除後は必要に応じて展開フォルダーを
削除できます。旧版の `Install-VbaQ.ps1` で行ったマシン全体の登録は、旧版に
付属する `Uninstall-VbaQ.ps1` を管理者が実行して解除します。

## ソースからビルド

ビルド環境の要件を満たすWindowsで、リポジトリ直下から次を実行します。

```powershell
Set-ExecutionPolicy -Scope Process RemoteSigned
.\scripts\Build-Release.ps1 -Version 0.1.0
```

単体テストを実行し、`artifacts\VbaQ-0.1.0-win.zip` を生成します。配布ZIPの作成に
COM登録や管理者権限は不要です。

GitHubで `v0.1.0` のような `v` + `x.y.z` 形式のReleaseを作成すると、
[`.github/workflows/release.yml`](.github/workflows/release.yml) が同じZIPを
Release assetとして追加します。通常のpush / pull requestでは
[`.github/workflows/build.yml`](.github/workflows/build.yml) がテスト、
net48ビルド、型ライブラリ生成、配布ZIP作成を行います。Windowsの標準ユーザーで、
32ビット・64ビット両方のCOM登録、`VbaQ.Connection` の起動、型ライブラリの
読み込み、登録解除を検証します。

## トラブルシューティング

- `ActiveX component can't create object`（VBAエラー429）や `0x80040154`
  - COM登録したWindowsユーザーでExcelを通常権限で開き直す
  - `-Architecture` を省略するかExcelのビット数を指定して、現在の展開先で `Register-VbaQ.ps1` を再実行する
- スクリプトの実行やファイルの読み込みがブロックされる
  - 入手元を確認したうえで、ZIPのブロックを解除してから展開し直す
- `Could not load file or assembly ... kx`
  - `VbaQ.dll` と同じフォルダーに `kx.dll` があるか確認する
- 接続できない
  - qのport、ファイアウォール、`user:password`、TLS設定を確認する
- q側エラー
  - VBAのエラー番号から `Err.Description` を確認し、実行したq式と引数型を確認する

## ライセンス

VbaQ本体はMIT Licenseです。公式C#クライアント `CSharpKDB` は
Apache License 2.0です。依存関係のライセンスは
[`THIRD-PARTY-NOTICES.md`](THIRD-PARTY-NOTICES.md) を参照してください。
