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

利用側:

- Windows版のExcelまたは別のVBAホスト
- .NET Framework 4.8
- ネットワークから到達可能なkdb+プロセス

開発側:

- Windows
- .NET 8 SDK
- .NET Framework 4.8 developer tools（`RegAsm.exe` を使用）

Officeの32bit/64bit判定はインストール時に自動実行します。
macOS版ExcelはCOMを利用できないため、対象外です。

## インストール

1. GitHubのReleasesから `VbaQ-<version>-win.zip` をダウンロードします。
2. ZIPを任意のフォルダーへ展開します。
3. Excelを終了します。
4. PowerShellを「管理者として実行」して展開先へ移動し、次を実行します。

```powershell
Set-ExecutionPolicy -Scope Process Bypass
.\Install-VbaQ.ps1
```

Officeのbit数が自動判定できない場合は、32bit/64bitの両方が登録されます。
明示的に指定する場合は以下を使用します。

```powershell
.\Install-VbaQ.ps1 -Architecture x86
.\Install-VbaQ.ps1 -Architecture x64
.\Install-VbaQ.ps1 -Architecture Both
```

既定の登録先は `C:\Program Files\VbaQ` です。
登録後、Excelを開き直してください。

遅延バインディングで使う場合は参照設定不要です。
早期バインディングでは、VBEの「ツール」→「参照設定」→「参照」から
`C:\Program Files\VbaQ\VbaQ.tlb` を選択します。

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

任意個数の引数は1次元VBA配列で渡します。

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
| `ExecuteWithArgs(expression, arguments)` | 任意個数の引数を1次元配列で実行 |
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

## アンインストール

Excelを終了し、管理者PowerShellで実行します。

```powershell
.\Uninstall-VbaQ.ps1
```

COM登録を32bit/64bitの両方から解除した後、VbaQのインストールファイルを削除します。
フォルダー内に他のファイルが残っている場合、フォルダーとそのファイルは保持されます。

## ソースからビルド

Windowsでリポジトリ直下から次を実行します。

```powershell
dotnet test VbaQ.sln --configuration Release
.\scripts\Build-Release.ps1 -Version 0.1.0
```

`artifacts\VbaQ-0.1.0-win.zip` が生成されます。

GitHubで `v0.1.0` のような `v` + `x.y.z` 形式のReleaseを作成すると、
[`.github/workflows/release.yml`](.github/workflows/release.yml) が同じZIPを
Release assetとして追加します。通常のpush / pull requestでは
[`.github/workflows/build.yml`](.github/workflows/build.yml) がテスト、
net48ビルド、TLB生成、配布ZIP作成を検証します。

## トラブルシューティング

- `ActiveX component can't create object` / `80040154`
  - Excelを再起動する
  - Excelのbit数と一致する `-Architecture` で再インストールする
  - 管理者PowerShellでインストールしたか確認する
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
