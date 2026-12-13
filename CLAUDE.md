# workbench

Windows のサーバー・クライアントを扱う SE・運用担当向けの PowerShell スクリプト集です。1 つのリポジトリに複数のツールを置きます。コンセプトは「Windows 11 の初期状態のまま、インストールも設定変更もせずに使える」です。

企画書は `doc/` にあります（非公開。コミットしない）。

## 開発の流れ

新しいツールの追加や大きな変更は、次の 4 つのフェーズで進めます。各フェーズはスラッシュコマンドで始めます。

| フェーズ | コマンド | ユーザーの確認 |
| --- | --- | --- |
| 1. 要件 | `/tool-spec` | 必須。OK をもらうまで実装しない |
| 2. 開発 | `/tool-dev` | 不要。終わったらレビューに進む |
| 3. 実装のレビュー | `/tool-review` | 報告のみ。重大な指摘があれば相談する |
| 4. テスト | `/tool-test` | 必須。ユーザーの実機確認が終わるまで main にマージしない |

誤字や README の文言だけの修正は、フェーズを省略してかまいません。ただし `.ps1` を変更したら、回帰テストは必ず実行します。

回帰テストは、普段は変えたツールのものだけを流します（`tests/Invoke-Tests.ps1 -Name <名前>`。BOM の確認は、`-Name` を付けてもすべての `.ps1` を見ます）。各ツールは 1 ファイルで完結しているので、ほかのツールの結果は変わりません。main へのマージでも、マージした結果がテストしたブランチと同じ中身なら（`git diff` で差がない）、そのツールのテストだけでかまいません。すべてのツールのテストを流すのは、次のときです。

- `tests/Invoke-Tests.ps1` やフック（`.claude/hooks/`）を変えたとき
- 複数のツールに、同じ直しをコピーして入れたとき
- Windows の機能更新のあと（コードを変えなくても、Windows の動きが変わって壊れることがあるため）
- 複数のツールのリリースをまとめて作る前

## ブランチ

要件から実機確認までの 4 つのフェーズを、すべて Windows で行います（Get-ServerInventory から。それまでのツールは Mac で作り、Windows でテストしていた）。main には、Windows でテストが通ったものだけを入れます。main には直接コミットしません。

| ブランチ | 使う場面 |
| --- | --- |
| `tool/<ツール名>` | 新しいツールの追加と、既存のツールの変更 |
| `chore/<内容>` | 設定・フック・CLAUDE.md・README だけの変更 |

1. ブランチを作って開発する。テストの前でもコミットして push してよい
2. `/tool-test` を行う。直しは同じブランチで行う
3. テストとユーザーの実機確認が通ったら、main に `--no-ff` でマージして push し、ブランチを消す

- `.ps1` を変える変更（フックを含む）は、必ず Windows での確認を通す
- Mac で直すこともできるが、Mac の pwsh で確かめられるのは構文だけ。.NET Framework 4.6.2 にない API や 5.1 の挙動の違いは、Windows のテストで見つける。Mac では「テスト済み」と言わず、Windows でそのブランチを pull してテストする

## 構成

| パス | 内容 |
| --- | --- |
| `tools/<名前>/<名前>.ps1` | 配布するスクリプト（1 ファイルで完結） |
| `tools/<名前>/README.md` | 使い方。要件フェーズで書き、仕様書を兼ねる |
| `tests/<名前>.Tests.ps1` | 回帰テスト |
| `tests/Invoke-Tests.ps1` | テストの入口。5.1 と 7 の両方で実行する |

新しいツールは、`tools/Get-DiskUsage/` と `tests/Get-DiskUsage.Tests.ps1` の構成と書き方に合わせます。

## 開発ルール

- Windows PowerShell 5.1 の文法で書き、.NET Framework 4.6.2 にある API だけを使う。外部モジュールとネット接続は使わない
- 実行中に別のスクリプトを読み込まない（1 ファイルで完結）。共通処理は各スクリプトにコピーして持つ
- 設定ファイルはデータなので読んでよい。書き方は INI 風（`項目 = 値`）にそろえ、`tools/Get-DiskUsage/README.md` の「設定ファイル」の決まりに合わせる。設定ファイルを使わなくても動くようにする
- 名前は承認済みの動詞で始める（`Get-`、`Test-`、`Compare-` など）
- スクリプトの先頭に日本語のコメントベースのヘルプを書く。`.NOTES` には「ツール名 バージョン」「Copyright (c) 2026 結進舎」「Released under the MIT License.」「LICENSE の URL」を入れる
- まず読み取り専用の道具から作る。変更・削除するツールは、確認プロンプトを必須にする
- 権限エラーなどで止めない。スキップして件数を報告し、どこを飛ばしたかを残す
- 出力ファイルは BOM 付き UTF-8 にする。5.1 と 7 で同じ結果になる書き方にする（`Export-Csv -Encoding UTF8` は 7 だと BOM なしになるので使わない）
- CSV の見出しは日本語にする。数値は 3 桁区切りにする（Excel で 12 桁以上の数値が指数表示にならないように）
- 動作確認は `powershell.exe`（5.1）を主、`pwsh`（7）を補助にする。Claude Code の PowerShell ツールは 7 で動いているので、5.1 の確認は必ず `powershell.exe` を起動して行う
- `.ps1` を保存すると、フック（`.claude/hooks/ps1-post-edit.ps1`）が BOM を付け、5.1 の文法を確認する。エラーが返ってきたら直す。ワークスペースが信頼済みになっていないとフック（とスキル）は動かないので、そのときは BOM と 5.1 の文法を自分で確かめる
- パラメーターの最後に、どのパラメーターにも当たらない引数を受け取る `[Parameter(ValueFromRemainingArguments = $true, DontShow = $true)] [string[]]$_UnknownArgument` を置き、`Stop-WithQuoteError` の直後で `Assert-CommandArgument` を呼ぶ（引用符を確かめるパラメーターの名前を渡す。`tools/Get-DiskUsage/Get-DiskUsage.ps1` を参照）。ヘルプには `.PARAMETER _UnknownArgument` で「指定しません」と書く。これがないと、パラメーターの名前を書き間違えたときや、下の `\"` の後ろに空白を含む値が続いたときに、スクリプトが動く前に PowerShell の英語のエラーで止まる

## 5.1 の落とし穴

これまでのツールの開発で実際に踏んだものです。

- 変数名は大文字と小文字を区別しない。パラメーターと同じ名前のローカル変数を使わない（`$Depth` と `$depth` は同じ変数で、検証属性も効く）
- 260 文字を超えるパスは、`\\?\` を付けないと読めない
- 名前に `[` `]` を含むフォルダで起動すると、名前がワイルドカードとして解釈され、PowerShell の現在の場所がずれる。移る先は、一致するフォルダがなければ `$PSHOME`、1 つだけ一致すればそのフォルダ（`[a]` なら隣の `a`）、パターンとして正しくないか 2 つ以上一致するとドライブのルート。プロセスの現在のフォルダ（`[Environment]::CurrentDirectory`）は正しい。ただし対話の PowerShell で `cd` してもプロセスの現在のフォルダは変わらないので、「違っていたら常にそちらを使う」はできない
- Windows の互換用リンク（`All Users`、`Application Data` など）は、5.1 の `LinkType` では判定できない。隠し属性とシステム属性が付いたリパースポイントで判定する。OneDrive のフォルダもリパースポイントなので、リパースポイントをすべて飛ばしてはいけない
- `powershell -File` で起動すると、配列を渡せない。複数の値はカンマ区切りの 1 つの文字列で受ける
- `powershell -File` で起動すると、`-Switch:$false` の書き方は使えない（コマンドプロンプトからでも PowerShell からでもエラーになる）。設定ファイルでスイッチを有効にできる場合、コマンドラインから無効に戻す手段はない
- コマンドプロンプトで `"C:\data\"` と書くと、`\"` が引用符のまま届き、後ろの引数まで巻き込む。`"` はパスに使えない文字なので、値に残っていたら止めてヒントを出す。後ろに空白を含む引用符付きの値が続くと（`-Path "C:\data\" -Since "2026-11-12 09:00"`）、空白の後ろ（`09:00`）がどのパラメーターにも当たらずに余る。位置で受けるパラメーターが空いていれば、余りはそちらに入り、別のエラー（「見つかりません」など）が先に出る。だから引用符の確認は、ほかの引数の確認より先にまとめて行う
- `DontShow` を付けたパラメーターも、スクリプトの `Get-Help`（構文とパラメーターの一覧）には出る（5.1 と 7）。`ValueFromRemainingArguments` のパラメーターがあると、名前の合わない `-Foo` も、エラーにならずに余りとして受け取る（`-File` でも PowerShell から呼んでも）。パラメーターを足すと、それまで通っていた名前の省略形が区別できなくなり、英語のエラーになることがある（`-UnknownArgument` にしたら、Search-EventLog の `-U` が `-Until` と区別できなくなった）。隠しのパラメーターは `_` で始めて、省略形とぶつからないようにする
- 外部コマンドの出力を `Select-Object -First` で途中まで読むと、7 ではそのコマンド自体が止まる
- `Get-WinEvent -ListLog` を `Select-Object -First` で受けると、エラーも出さずにスクリプトごと終わる（`finally` は動く。5.1 と 7 の両方）
- `Get-WinEvent -FilterHashtable` は、権限のないログも壊れた .evtx も、該当なしと同じエラー（`NoMatchingEventsFound`）を返すので区別できない。名前に `&` を含む .evtx は XML のエラーになる。`-LogName` か `-Path` と `-FilterXPath` を使う（権限なしは `UnauthorizedAccessException`、壊れたファイルは `EventLogException` になる）
- `Get-WinEvent` は既定の新しい順だと、最後のほうが壊れた .evtx を 1 件も読めない。`-Oldest` なら壊れた場所の手前まで読める。分析とデバッグのログも `-Oldest` が要る
- `Get-WinEvent -Path` は、260 文字以上のパスに `\\?\` が要る。Path はワイルドカードとして読むので、`?` もエスケープする（しないと 7 では 0 件でエラーも出ない）
- Windows はイベントのメッセージの日時に、見えない文字（U+200E）を入れる。そのままでは日時の文字で探せない。`-ceq` `-eq` はこの文字を無視する（5.1 と 7 の両方）ので、残っていないかは `Contains` で確かめる
- Windows は UDP 137 番（NetBIOS）を、ループバックでも自分の IP アドレス宛てでも通さない。待ち受けはできるのに届かないので、テストではポートを変える
- `Dns.GetHostEntry` の逆引きは、引けない IP アドレスだと 1 回で 30 秒以上かかることがあり、キャンセルできない。残っているとプロセスの終わりも遅れる（1,000 件を積み上げると 5 分近く）。答えの返らない問い合わせを積み上げない
- `-like` は `[ ]` を文字の範囲として解釈する。5.1 の `WildcardPattern.Escape` はバッククォートをエスケープしない。`*` だけを使わせたいときは、`` ` `` `[` `]` `?` を自分でエスケープして `WildcardPattern` を作る（正規表現の `.*` は、`*` が多いと極端に遅くなる）
- `String.Normalize` は、壊れた文字（対になっていないサロゲート）を含む文字列で例外を出す。NTFS はそういうファイル名を許すので、ファイル名を扱う処理は例外に備える
- `-ceq` `-eq` は序数ではなくカルチャの規則で比べ、NUL とソフトハイフンを無視する（`"A"+NUL -ceq NUL+"A"` が真になる。5.1 と 7 の両方）。7 は C1 制御文字（U+0080～U+009F、U+0085 を除く）も無視するが、5.1 は無視しない。バイト列を Latin-1 で文字にして比べるときなど、中身が同じかを確かめるときは `[string]::Equals($a, $b, [StringComparison]::Ordinal)` を使う。`String.EndsWith` `StartsWith` `IndexOf`（文字列を渡す版）も、序数で比べたいときは `[StringComparison]::Ordinal` を渡す（7 では `("A"+NUL).EndsWith("A")` が真になる）
- Excel は CSV の `.1` `.001` のような値を数値に変える。数値として読める文字列は `="..."` の形で出す
- 日付や数値を `-f` で整形すると、OS の地域設定で区切り文字が変わる。出力には `InvariantCulture` を使う
- .NET の例外メッセージは、途中や末尾に改行が入ることがある。表示する前に 1 行にまとめる
- robocopy の画面の表示の言語は、コンソールのコードページで変わる（932 なら日本語の「ログ ファイル:」、65001 なら英語の「Log File :」）。表示の文字で判定せず、`/UNILOG` の記録（UTF-16）を読む
- robocopy は、コピー元を調べた時点の更新日時をコピー先に付ける。コピー中にコピー元が更新されると、コピー先は「新しい内容・古い日時」になる
- robocopy は、コピー元のフォルダの属性（隠し・システムを含む）を、コピー先のフォルダにも付ける。ドライブのルートからコピーすると、コピー先のフォルダが見えなくなる
- 管理者として実行した robocopy は、ACL で拒否したフォルダも読む（バックアップの特権）。PowerShell（.NET）からは読めないので、結果が食い違う
- PowerShell から外部コマンドに、スペースを含み最後が `\` のパスを渡すと、自動で付く引用符と合わさって `\"` になる
- `X509Certificate2.Subject` と `Issuer` は、名前に NUL が入っていると空を返す（5.1 と 7 の両方）。改行やエスケープ文字はそのまま返すので、画面やファイルに出す前に置き換える（`-Target` のように相手が決める値では特に）
- 環境変数 `SystemRoot` を差し替えると、Winsock を初期化できず、`Dns.GetHostAddresses` がすべて失敗する（11003）。hosts の場所を変えて試すときは、ツールのコピーを書き換える
- `Resolve-DnsName` は、DNS が動いていないサーバーにはすぐ 10054 を、答えないサーバーには 1 回 11 秒ほど待って 1460 を返す。登録のない種類（A だけの名前の AAAA など）はエラーにせず、Authority の SOA を返す。DNS サーバーが返す名前の制御文字は、そのまま返す
- `Resolve-DnsName -Server` は OS の DNS のキャッシュを使わない。答えはキャッシュに入り `ipconfig /displaydns` に出るが、アプリの名前解決（`GetHostAddresses`、ping、`-Server` なしの `Resolve-DnsName`）とは別に持つので、アプリには効かない（OS の設定の DNS サーバーに `-Server` で聞いても同じ）
- DNS のキャッシュの一覧（`Get-DnsClientCache`、`ipconfig /displaydns`）は、管理者でないと読めない。`Get-DnsClientCache` はエラーも出さずに 0 件を返す。アプリが使うキャッシュは、管理者でなくても `Resolve-DnsName -CacheOnly` で読める
- `$( )` の中で返した要素 1 つの配列は、配列でなくなる（`$(if ($x) { @('a') })` は文字列になり、`ConvertTo-Json` で `[...]` にならない。5.1 と 7 の両方）。配列のまま返すときは `, @('a')` と書く
- `NtQueryInformationFile` の `FileProcessIdsUsingFileInformation`（情報クラス 47）は、PC 全体のハンドルをたどるため、1 回に 30～40 ミリ秒かかる（ハンドルが 18.8 万個の PC。開くのは 0.1 ミリ秒）。フォルダの中を 1 件ずつ問い合わせると、1 万件で 5～6 分かかる。並べると速くなる（2 本で 1.3 倍、4 本で 3 倍、8 本で 5～6 倍、16 本で 8～10 倍）が、カーネルの中で CPU を使い切る処理なので、1 本につき CPU を 1 個使い、合計の CPU は 1 本のときの 1.5～2 倍になる。並べている間は、ほかのプロセスがファイルを開く処理も 1.3～2 倍遅くなる（Find-FileLock 1.1.0 は C# のスレッドで並べ、既定は論理プロセッサの数の半分（1～8））。問い合わせに使ったハンドル（属性の読み取りだけ）は結果に入らない。自分の PID が出るのは、読み込んでいる DLL や現在のフォルダを調べたとき
- `Add-Type` で読み込んだ型は、同じ PowerShell の中では読み込み直せない（同じ名前の型があると「型名は既に存在します」のエラー）。ツールは読み込み済みかを確かめて飛ばすが、版によって型の中身を変えるときは、名前空間も変える（同じ PowerShell で前の版を実行した後でも動くように。Find-FileLock 1.1.0 は `Workbench.FindFileLock11`）
- 配列でスプラットすると（`& $tool @args` の `$args = @('-Threads', '4')`）、スクリプトには `-Threads` がパラメーターの名前としてではなく値として渡り、どのパラメーターにも当たらない引数になる（5.1 と 7 の両方）。名前付きで渡すときは、ハッシュテーブルでスプラットする
- 大きな件数を受け取るループで、1 件ごとに関数を呼ぶと、5.1 では 29 万件で 30 秒を超える（関数の呼び出しが 1 回 0.1 ミリ秒ほど）。ほとんどが何もしない件（Find-FileLock の「使っているものなし」）なら、呼ぶ前に条件で飛ばす（0.9 秒になった）。ループの中でも進み具合を出す
- `[IO.Directory]::Delete($path, $true)` は、中にジャンクションがあると、ジャンクションを消したうえで「アクセスが拒否されました」の例外を出し、親のフォルダが残る（5.1 と 7 の両方。管理者でない環境で確かめた）。先にリンクだけを `[IO.Directory]::Delete($link)`（再帰なし）で消す
- フォルダの ACL で一覧（RD）だけを拒否しても、親のフォルダを一覧できれば、そのフォルダの属性は読める（属性の読み取りだけで開ける）。読み取り（R）をまとめて拒否すると、開くことも一覧もできない
- ファイアウォールの実際に効いている規則（`-PolicyStore ActiveStore`）は、管理者でないと権限のエラーになる。`-PolicyStore` なしの `Get-NetFirewallRule` は管理者でなくても読める（別の一覧なので、件数は同じとは限らない）
- Windows 11 のサービスは、何もしなくても変わる。`gpsvc`（自動・トリガー）と `sppsvc`（自動・遅延・トリガー）は止まったり動いたりする。`BITS` はスタートアップまで変わることがある（自動（遅延）から手動へ。1 回見ただけで、原因は未確認）。トリガー開始かどうかは `HKLM\SYSTEM\CurrentControlSet\Services\<名前>\TriggerInfo` の有無で分かる
- mDNS の UDP 5353 番は複数のプロセス（ブラウザー、svchost など）が共有するので、番号から調べたプロセス名は毎回変わる
- 16 進数のリテラル `0xFFFFFFFF` は Int32 の -1 になる（5.1 と 7 の両方）。`[uint64]` に変えると例外になる
- ハッシュテーブルのキーは型まで比べる。`[long]` の 1 では `[int]` の 1 のキーに当たらない。CIM の値（`Win32_Share.Type` は UInt32 で、`[long]` になって届く）で引くときは、`switch` を使うか型をそろえる
- `return , $list` のように配列を 1 つの値として返す関数は、そのままパイプに流すと一覧全体が 1 件になる。いったん変数に入れてから流す。`@(その関数)` は配列の配列になる
- `List[object]` に配列を入れたものを `@( )` で囲むと、ArgumentException（配列の型が一致しません）になる（5.1 と 7 の両方）。`.ToArray()` を使う
- 5.1 から外部コマンド（`powershell.exe` を含む）に `"` を含む引数を渡すと、`"` が落ちる。引用符を確かめるときは `.cmd` ファイルに書いて起動する
- `Win32_Service` は、管理者でないと設定を読めないサービス（`LSM`、`NetSetupSvc` など）を、StartMode `Unknown`・表示名はサービス名・StartName 空で返す。管理者でないと一覧に出ないサービスもある（Windows Server 2025 の `ZTHELPER`）。サービスのレジストリ（`HKLM\SYSTEM\CurrentControlSet\Services\<名前>` の Start・DelayedAutoStart・ObjectName・ImagePath）は管理者でなくても読め、読めるサービスでは Win32_Service の値と同じ（ImagePath は展開したもの）。表示名は `Get-Service` で取れる（サービスの一覧から取るので、設定を読む権限は要らない）
- Hyper-V の動的メモリの仮想マシンでは、`Win32_ComputerSystem.TotalPhysicalMemory` はその時点で割り当てられている量で、実行するたびに変わる（起動時メモリ 8 GB の VM で 2.3～2.9 GB）。`Win32_PhysicalMemory` の合計は起動時メモリの量
- `Get-WindowsFeature` と `Win32_QuickFixEngineering` は、Windows の更新の仕組みが忙しいとき（起動の直後など）、数分から 20 分以上かかることがある（FGTEST-FS の管理者で `Get-WindowsFeature` が 84 秒、一般ユーザーで全体が 21 分。同じ条件でも 1 秒未満のこともある）
- `Get-WinEvent` は、使わなくても記録ごとにメッセージを組み立てるので、記録が多いと遅い。`EventLogQuery` と `EventLogReader` で読み、値は `EventLogPropertySelector`（`Event/EventData/Data[@Name='TargetLogonId']` のような XPath）で名前で取ると、数十倍速い（Security ログ 17 MB で 1.6 秒）。260 文字以上のパスは `\\?\` が要る。管理者でないときの Security は `UnauthorizedAccessException`、ないログは `EventLogNotFoundException` になる。値は記録の型のまま届き、ログオン ID は UInt64、ログオンの失敗の状態コード（HexInt32）は負の Int32 になる
- Sort-Object の文字列の比べ方は、5.1（.NET Framework の NLS）と 7（ICU）で違う。ハイフンなどの記号の扱いが変わり、`CORP\admin` と `CORP-FS\admin`、`Security.evtx` と `Security-old.evtx` の順が入れ替わる。出力の順を 5.1 と 7 でそろえるときは、文字の番号の順になるキー（大文字にそろえた文字の番号を 16 進数で並べた文字列など）で並べる
- 5.1 では `New-Object` が遅い（`List` を 2 万回作ると 1.6 秒。`[System.Collections.Generic.List[object]]::new()` なら 0.02 秒）。関数の呼び出しも 1 回 13 マイクロ秒ほどかかり、`Add-Member` をパイプで 4 万回呼ぶと 5.6 秒かかる（プロパティを作るときに用意して代入すれば 0.04 秒）。何万件も回るループの中では避ける
- `Set-StrictMode -Version 2.0` では、ハッシュテーブルにないキーを `$h.Failed` や `$_.Failed` のようにプロパティの形で読むとエラー（PropertyNotFoundException）になる（5.1 と 7 の両方）。後から足すキーも、作るときに入れておく
- `switch` の中の `continue` は、外の `foreach` ではなく `switch` に効く。ループの残りの処理も動く（5.1 と 7 の両方）。ループを飛ばしたいときは `if` で分ける
- `DllImport` で、戻り値が BOOLEAN（1 バイト）の API（`AuditQuerySystemPolicy` など）を `bool` で受けるときは、`[return: MarshalAs(UnmanagedType.U1)]` が要る。付けないと 4 バイトの BOOL として読み、失敗しても成功に見えることがある（その後の `PtrToStructure` が NullReference になる）
- WScript.Shell の `CreateShortcut` は、壊れた .lnk や 0 バイトのファイルでもエラーにせず空の値を返す。ショートカットかどうかは、ファイルの先頭（0x4C と ShellLink の CLSID）で確かめる。260 文字以上のパスは `\\?\` を付けても開けない
- WScript.Shell は、コメントか作業フォルダが 261 文字以上の .lnk を正しく読めない（リンク先が空になり、ほかの項目に別の項目の文字が混ざる）。アイコンの場所は 259 文字、引数は 1,023 文字を超えると、書くときに黙って切る。コメントの `@%SystemRoot%\system32\shell32.dll,-22579` のような値は、訳した文に変えて返す。値を確かめるときは、.lnk の StringData を自分で読む
- WScript.Shell で .lnk を別の場所に写して保存すると、相対パス（RelPath）が写した場所を基準に作り直される。IShellLink を IPersistStream でメモリ上に読み書きすると、LinkInfo や付加情報が落ちる。書き換えはその場で行う
- エクスプローラーで作ったショートカットは、リンク先の表示名やパスの控え（PropertyStoreDataBlock、0xA0000009）を持つ。WScript.Shell で `TargetPath` を変えても控えは古いまま残る。Shell.Application の `ShellLinkObject`（`NameSpace(フォルダ).ParseName(名前).GetLink`）の `Path` で変えると、控えも作り直す
- インターネット ショートカット（.url）は INI の形のファイルで、Windows（WScript.Shell）は日本語を含む URL を、`[InternetShortcut]`（OS の文字コード）・`[InternetShortcut.A]`・`[InternetShortcut.W]`（UTF-7）の 3 か所に書く。共有フォルダのパスは `file://サーバー/共有/…` の形で書く。読むときは、`.A` があって最初の行と同じときだけ `.W` を使い、それ以外は最初の行を使う（メモ帳で最初の行だけを直したものは、最初の行を開く）。最初の行の URL が空かないときは、ほかの行に値があっても何も開かない。値を囲む `"` は外して読む。WScript.Shell で `TargetPath` を変えて保存すると 3 か所とも書き換わり、ほかの行は残るが、`IconFile` は書き換わらない（Update-ShortcutTarget 1.1.0 は行を直接書き換える）
- サーバーそのもの（`\\192.168.1.10`）を指すショートカットは、WScript.Shell の `TargetPath` が空になる。名前は ExtraData の EnvironmentVariableDataBlock（0xA0000001）にあり、Unicode の欄は空で ANSI の欄にだけ入っていることがある
- `[IO.File]::GetAttributes` で共有フォルダを確かめるとき、`\\?\UNC\` を付けると共有のルートはどれも 161（パスが正しくない）になる。付けなければ、つながらないサーバーは 53（初回は 3～20 秒）、届かないアドレスは 1231、共有がないと 67、フォルダやファイルがないと 2・3。サーバーそのものにつながるかは、`\\サーバー\IPC$` が 2（見つからない）を返すかで分かる
- `New-Object 型 (( 'a' + $b )), $c` のように、引数の先頭が `((` だと 5.1 の文法エラー（式に末尾の ')' がありません）になる。`[型]::new(...)` を使う
- `[Array]::Sort($keys, $values, [StringComparer]::Ordinal)` は、PowerShell が型を合わせた写しを作って渡すことがあり、`$values` が並ばない。`[Array]::Sort([Array]$keys, [Array]$values, [Collections.IComparer][StringComparer]::Ordinal)` と書く
- 書き換えた直後のショートカットは、ウイルス対策ソフトなどが削除の権限付きでしばらく開いていることがあり、`ReadAllBytes`（読み取りだけを共有）は「別のプロセスが使用中」になる。読むときは `FileShare` に `ReadWrite, Delete` を渡す
- `EventLogReader` は、条件に合う記録を既定で 64 件ずつまとめて取り出す（`BatchSize`）。途中が壊れた .evtx では、次のまとまりがまるごと例外になり、壊れた場所の手前の記録を最大 63 件失う（条件で絞った記録はまばらなので、何日分にもなる）。`BatchSize = 1` にする（3.6 万件をすべて読んでも 0.4 秒が 1.2 秒になる程度。絞って読むならむしろ速い）。`Get-WinEvent` も中で同じく 64 件ずつ取り出し、件数を指定できないので、壊れた .evtx を読むツールでは使わない（Search-EventLog と Get-LogonHistory は 1.0.2 で直した）
- `EventLogPropertySelector` は `Event/EventData/Data[1]` のような位置の指定を受け付けない（「指定されたクエリは無効です」）。名前のない Data（System ログの 6008 など、古い形のソースの記録）は `Properties` で読む。Binary は byte[] の値として入る
- 古い形のソース（User32・EventLog など）は、`Get-WinEvent -ListProvider` で記録の定義が出ない。値の並びは、メッセージ ファイル（`HKLM\SYSTEM\CurrentControlSet\Services\EventLog\System\<ソース>` の EventMessageFile）を `FormatMessage` で読んで確かめる（User32 の 1076 は %1 理由・%2 コード・%5 コメント・%6 ユーザー）
- System ログの OS の停止（Kernel-General 13）と停止の開始（Kernel-Power 109）は、次の起動のあとにまとめて書かれる。記録の番号の順と時刻の順が一致しないので、時刻で並べる。予期しない停止（EventLog 6008）の説明の文の日付には U+200E が入り、書式は地域の設定で変わる。Binary にローカルと UTC の SYSTEMTIME がある
- 停止の指示（User32 1074）の種類と理由は、記録を書いた OS の言語の文字で入る（「電源を切る」「power off」）。再起動かシャットダウンかは Kernel-Power 109 の ShutdownActionType（4 シャットダウン・5 再起動・6 電源を切る）で判定する。`Restart-Computer` の指示はプロセスが `wmiprvse.exe`（理由のコード 0x80070015、理由の文は「この理由のタイトルが見つかりません」）。期限切れの評価版の Windows Server は、`wlms.exe` が 1 時間ごとにシャットダウンする。`shutdown /a` で取り消すと 1075 が書かれる
- イベントログのサービスだけを再起動すると、OS は再起動していないのに 6006 と 6005 が書かれる
- `$x = if ($c) { @($a) }` のように if 文の出力を代入すると、要素 1 つの配列がほどける（`$a` が「組の配列」1 つなら、`$x` は組の中身になる）。`$x = @(if ($c) { $a })` と書く（5.1 と 7 の両方）
- PowerShell は、.NET の string 型のフィールドやメソッドの引数に渡した `$null` を `""` にする（5.1 と 7 の両方）。C# のクラスに値を持たせて「値がない」を null で判定すると、すべて「ある」になる（Remove-OldFile の開発中に、対象のファイルがすべて対象外になった）。null のまま渡すときは `[NullString]::Value` を使う
- 属性の読み取りだけ（`FILE_READ_ATTRIBUTES`）で開いたハンドルは、共有の制限の対象にならない。ほかのプロセスが共有なしで開いていても開け、開いていても、ほかのプロセスの削除や名前の変更を止めない。押さえておくときは、`DELETE` などの権限を付け、共有に `FILE_SHARE_DELETE` を含めずに開く
- 中のファイルを開いている最中でも、別のプロセスからは親のフォルダの名前を変えられる（同じプロセスからは拒否される）。空のフォルダは、開いたままでも、その場でジャンクションに変えられる（`FSCTL_SET_REPARSE_POINT`）。親のフォルダを開いて押さえても、確かめた後で途中のフォルダを差し替えられるのは防げない。削除・移動は、対象を 1 件ずつ開き、`GetFinalPathNameByHandle` で実際の場所を確かめてから、開いたまま行う（Remove-OldFile を参照）
- `SetFileInformationByHandle` の `FileRenameInfo` で移すときは、移す先のパスを `\\?\` ではなく `\??\` で始める（Windows の内部の書き方。`MoveFileEx` も中でこの形にしている）
- `Read-Host` の入力を Ctrl+C でやめると、改行しない（5.1 と 7 の両方）。止まったときのメッセージが確認の行（「…[N] いいえ:」）に続いて出るので、確認を待っている間だけ印を立て、止まったときは先に改行する（Remove-OldFile 1.0.0、Update-ShortcutTarget・Convert-TextEncoding 1.0.2 で直した）。確認を待っている間の Ctrl+C は `exit` を通らないので、終了コードは 0 になる
- ACL は `GetFileSecurity` ではなく `GetNamedSecurityInfo` で読む。`GetFileSecurity` はディスクの上の形をそのまま返し、継承の印（`ID`）のない古い形の ACL では、親から継承した設定も「このフォルダで設定した」に見える。`GetNamedSecurityInfo` は親と見比べて印を付け直す（エクスプローラーと同じ見え方）。PowerShell 7 には `DirectoryInfo.GetAccessControl` がない（`[IO.FileSystemAclExtensions]` を使う）
- 古い形の ACL はめずらしくない。Windows Server の `C:\` と、フォーマットしたままのドライブのルートには自動継承の印（`AI`）がなく、その下に作ったフォルダは継承の印のない形になる（Windows 11 の `C:\` は `D:PAI` だが、`%TEMP%` の下も古い形）
- 共有のルート（`\\fs01\営業` そのもの）を共有越しに `GetNamedSecurityInfo` で読むと、親をたどれないため、古い形の ACL では継承の印を付け直せず、すべて「このフォルダ」の設定になる。管理共有越し（`\\fs01\D$\share\営業`）なら親をたどれる（Get-FolderPermission の実機確認で見つけた）
- 古い形の ACL で、管理者が作ったフォルダ（所有者が Administrators）は、CREATOR OWNER から作られた「Administrators フル コントロール このフォルダだけ」が、親から継承した Administrators の設定と重なるため、`GetNamedSecurityInfo` でも継承として付け直されない（エクスプローラーでも「継承元: なし」）。ファイルは、作るときに同じ設定を 1 つにまとめるので残らない
- Windows は、継承した ACE を子の側で省いたり（同じ SID に同じ権限が効くとき）、IO（下へ渡すだけ）の ACE に分けたり、汎用のアクセス権（`GA` など）のまま書いたり、0x1F01FF に切りそろえたりする。CREATOR OWNER から作られた分は作った人の SID になり、所有者を後から変えると合わない。親と子の ACE を 1 つずつ比べると、Program Files で 1.2 万件の誤判定になった。子に効く権限と下へ渡す権限を、意味で比べる
- .NET（`Get-Acl`・`GetAccessControl`）は、継承の状態が同じで同じアカウントの設定をまとめ、並べ替えた形で返す。ディスクの上の形を確かめるときは `GetFileSecurity` で読む
- `NetShareGetInfo`（502）は、管理用の共有（`C$` など）では SD が null を返す（Windows の既定の設定が使われる）。この PC の共有の実際の設定は `Get-SmbShareAccess` で読める。ほかのサーバーの 502 と 2（共有のフォルダの場所）は、そのサーバーの管理者でないと拒否される
- 管理共有（`C$`）は、その PC にサインインしているユーザー（INTERACTIVE）にも開ける。一般ユーザーでも、その PC の上からなら `\\自分の PC\C$` を開ける（ほかの PC からは開けない）
- WinNT プロバイダーで読んだグループのメンバーのオブジェクトは、`UserFlags` を持たない。ユーザーの `AdsPath` で開き直して読む
- `LookupAccountSid`（.NET の `Translate` も）は、組み込みのローカルアカウント（Administrator・Guest など）のドメインを小文字のホスト名（`pc01\Administrator`）で返し、自分で作ったアカウントは大文字（`PC01\user1`）で返す
- ローカルのアカウント（`FS01\Administrator`）で実行すると、ドメインに参加している PC でも、ADSI のサーバーレスのバインド（`LDAP://<SID=…>`）が「指定されたドメインがないか、またはアクセスできません。」になる。`[ADSI]` のプロパティを読むだけだと、エラーにならずに空を返す
- 幅のあいまいな文字（`※` `…`、罫線の `│` `├─` など）は、Windows PowerShell のウィンドウ（conhost）では 2 文字分、Windows ターミナル（Windows 11 の既定の画面）では 1 文字分で描かれる。列をそろえる表の途中で使うと、後ろの列が行ごとにずれる。表の中は ASCII と全角の文字（かな・漢字・`（）` など）だけにする（Measure-Performance は目安の印を `*`、切った名前を `...` にした。Get-LogonHistory 1.0.3・Get-RebootHistory 1.0.1 も `...` にした）。行の頭に置いて後ろに列のない `※` `■` はかまわない
- ただし罫線（`├` `─` `│` `└`、U+2500 台）は、Windows 11 の新しいビルド（26300 で確認）の conhost では、コード ページが 932 でも 1 文字分になる（`※` `…` は 2 文字分のまま）。字形は全角の幅のままなので、後ろの文字に重なり、Windows の `tree` コマンドの罫線も重なって崩れる。画面がどちらの幅で描くかは、ウィンドウの種類（`WT_SESSION`、ウィンドウのクラス名の `PseudoConsoleWindow`）でもコード ページでも決められない。行の頭で `[Console]::Write` で 1 文字書き、`[Console]::CursorLeft` が何文字分進んだかを測って、空白で消す（2 ミリ秒ほど。Get-FolderTree 1.0.2 を参照）。出力をリダイレクトしているとき（`[Console]::IsOutputRedirected`）は書かない。`IsOutputRedirected` はプロセスの出力しか見ないので、PowerShell の中の `*>` でファイルに書くときは画面と区別できない
- 環境変数 `WT_SESSION` は、Windows ターミナルの中かどうかの判定に使えない。スタート メニュー・Win+R・.cmd のダブルクリックで開いて、既定の端末として Windows ターミナルに渡ったときは付かず、Windows ターミナルから開いた conhost のウィンドウには引き継がれる
- Windows の関数を呼ぶのに Add-Type を使うと、5.1 は C# のコンパイルに 1 秒ほどかかる（7 は 0.3 秒）。1 つ 2 つの関数なら、`Reflection.Emit` の `DefinePInvokeMethod` でその場で定義すると 0.1 秒で済む（5.1 と 7 の両方で動く）
- 5.1 の `Join-Path` は、`\\?\` 付きのパスで例外（引数 drive が null）を出す。`\\?\` を外してから扱う。ただし `\\?\Volume{…}\` から外すと相対パスになり、現在のフォルダ（タスクスケジューラから起動すると System32）の下を指す。外すのは、後ろがドライブ文字（`\\?\C:`）か `UNC\` のときだけにする
- PowerShell 7.7 は、`ConvertTo-Csv`・`Export-Csv` の `-NoTypeInformation` に「廃止された」と英語の警告を出す（CSV を保存するたびに出る）。7 は既定で型の情報（`#TYPE`）を書かないので、5.1 のときだけスプラットで付ける（Get-DiskUsage など 5 本を 1.0.2 で直した）
- Windows 標準のタスクの作成者・説明は、`$(@%SystemRoot%\system32\accounthealth.dll,-100)` のような DLL の文字列を指す形で登録されていて、タスクスケジューラの API（COM）が読んだ文字に直して返す。指す先の DLL にその文字列がないもの（Autopilot・AppListBackup など）は、Windows も直せずそのまま返す（`SHLoadIndirectString` も失敗する）。トリガーの種類 12 は `WnfStateChangeTrigger`（Windows の内部の状態が変わったときに動く）で、名前（`id`）を持たないものが多い
- 性能カウンターの主なもの（Processor・Memory など）は、日本語の Windows でも英語の名前のまま（日本語の名前は 13,693 個中 238 個）。`PdhAddEnglishCounter` は 5.1・7・32 ビットで使える。ただし新しい形式のカウンター（セットの名前が日本語の `WMIPrvSE の正常性状態` など）は、`PdhAddEnglishCounter` でも表示の言語の名前でしか見つからない（表示の言語が英語の 5.1 では英語、7 では日本語の名前で見つかった）
- 性能カウンターの `Network Interface` には、Hyper-V の vEthernet や VPN（Tailscale）の仮想のアダプターが出ない（Windows 11。`Network Adapter` には出る）。物理のアダプターだけを数えるので、ホストの通信を二重に数えないが、内部の仮想スイッチの中だけの通信は数えない
- 85,000 バイトを超える文字列や配列は、.NET の大きなオブジェクト用の領域（LOH）に置かれ、なかなか片付けられない（5.1 と 7 の両方）。大きなファイルを少しずつ読むときは、1 回に読む大きさを 64 KB ほどにする（Backup-Folder 1.1.0 で 4 MB ずつ読むと、20 万件で 120 MB 多く使った）。メモリの最大には、片付けられるごみも入る（20 万件で 280 MB の最大が、強制的に片付けると 94 MB だった）
- 5.1 では `lp` が `Out-Printer` の別名で、別名は関数より先に呼ばれる。`LP` という名前の関数を定義しても呼ばれず、何も返さない（テストの補助のスクリプトで踏んだ）。関数には動詞-名詞の名前を付ける

## テストの書き方の注意

- コンソールで実行すると、長い行は画面の幅で折り返されて、出力に改行が入る。画面の出力から文字を探すときは、改行を取り除いてから探す。メッセージそのものを確かめたいときは、ツールを `[powershell]::Create()` で動かして、ストリーム（Warning など）から受け取る
- Claude Code の PowerShell ツールにはコンソールがないため、折り返しは起きない。ユーザーの実機で初めて失敗することがある
- Claude Code の PowerShell ツールから起動したプロセスは、標準入力が最初からリダイレクトされている（`[Console]::IsInputRedirected` が True。本物のコンソールでは False）。入力のリダイレクトで動きが変わる項目は、テストで `'' |` を渡して自分でリダイレクトする（Measure-Performance の「入力をリダイレクトして -Duration なし」は渡し忘れていて、Claude Code では合格し、ユーザーの実機では記録が止まらずテストが 50 分終わらなかった）。テストを渡す前に、`Start-Process powershell.exe` で開いた本物のコンソールのウィンドウでも 1 回流す（`Start-Transcript` で記録を残す）
- 数秒の記録の回数に頼る確認は、VM の 5.1 ではたまに 1 回減る（FGTEST-FS で、`-Interval 1` の 3 秒の記録が 2 回になった。ほかのプロセスを多く動かしている最中だけ）。少し長く記録して余裕を持たせる
- テストがバグを見つけられるかは、大事な処理にわざとバグを入れて確かめる（確かめたら必ず元に戻す）
- 直しが 2 か所にわたるときは、わざとバグを 1 か所ずつ入れる。片方を戻しても壊れないことがある（Get-ServerInventory 1.1.0 の `\\?\` 付きの保存先は、Join-Path をやめたうえで、その前で `\\?\` を外す直しだった。Join-Path に戻しても、外していれば壊れず、テストは見逃した。外すほうを戻すと見つかった）
- 5.1 の `Read-Host` は、確認の文を標準出力ではなくコンソールに直接書く。テストでは受け取れず、実機の画面にだけ出る
- 確認を待つツールをテストで動かすときは、必ず標準入力に何か渡す（渡さないと入力を待って止まる）。UTF-8 のコンソールから渡すと先頭に BOM が付き、7 の `Read-Host` はそれを外さないので、BOM なしの UTF-8 にする
- ユーザーの実機確認は管理者で行うので、ACL で作る「権限なし」は robocopy に効かない。管理者のときは飛ばす
- `@( )` の中で `+` を使うときは括弧で囲む（`@("a" + "b", "c")` は、カンマが先に結び付く）
- 配列の配列を `@( )` の中に 1 行ずつ並べるときは、各行を `, @(...)` にする。`@( @('a', 'b') <改行> @('c', 'd') )` は 1 つの配列にほどけ、要素が文字列になる（`$block[0].Trim()` が「[System.Char] に Trim がない」で止まった。5.1 と 7 の両方）
- 結果の一覧を名前の順に並べて比べるときは、期待値も文字の番号の順に並べて書く（`-` は 0x2D、`.` は 0x2E なので、`r-space.lnk` の後ろに `r..dots.lnk`。見た目の順で書いて、VM で 2 件失敗した）
- テストの VM（FGTEST）には git がない。前の版を git のタグから取り出して使うテストは、git がないときに、テストのフォルダに置いた前の版のコピーを使えるようにする（コミットしないので `.gitignore` に足す。`tests/Update-ShortcutTarget.Tests.ps1` を参照）
- テストで文を探すときは、ほかの正しい文に含まれない部分で探す（「を読めません」で探したら、「Excel で上書き保存したものは読めません」にも当たって失敗した。ファイルを読めなかったときの文だけなら「.csv を読めません」で探す）
- 結果の既定の保存先がスクリプトのフォルダのツールは、テストでは一時フォルダにコピーしたスクリプトを動かす
- テストが本物の環境を汚したり、外へ通信したりしないようにする。ネットワークの範囲に ping を送らない（アダプターの情報を差し替えたコピーと、PATH の先頭に置いた偽の外部コマンドを使う）。イベントログに書き込まない（.evtx をテストの中で組み立てる。`tests/Search-EventLog.Tests.ps1` を参照。名前付きの Data や UserData を持つ記録（Security ログ・セッションのログなど）を混ぜるときは、`tests/Get-LogonHistory.Tests.ps1` を参照。名前のない Data・Binary・Boolean を持つ記録（System ログの 6008・41 など）や、次の起動のあとに書かれる記録は、`tests/Get-RebootHistory.Tests.ps1` を参照）
- 証明書のテストで `New-SelfSignedCertificate` を使わない。`CurrentUser\My` に作って `My` から消しても、`CurrentUser\CA`（中間証明機関）に鍵なしのコピーが残る（1 回のテストで本物のストアに 20 件残った）。テスト専用のストアを作る（`tests/Get-CertificateExpiry.Tests.ps1` を参照）
- 本物の環境では起きない条件（保存の失敗、想定外のエラーなど）は、ツールの処理を 1 か所だけ書き換えたコピーを動かして確かめる（`tests/Search-EventLog.Tests.ps1` の `New-PatchedTool` を参照）
- テストの最後の `exit` の直前で `'  END'` を出す。`tests/Invoke-Tests.ps1` は、この行がなければ「最後まで走らなかった」として失敗に数える（テストは例外にならずに黙って終わることがあり、合格の数が減るだけでは気づけない）
- 管理者でないと読めない情報は、エラーにならずに空を返すことがある（DNS のキャッシュなど）。「入っていない」を確かめる項目は、入っているときにその方法で見えることを先に確かめる（Test-NameResolution の「キャッシュに入れない」は、管理者でない環境で何も確かめずに合格し、ユーザーの管理者の実行で初めて失敗した）
- 表の列の幅を値に合わせて広げるツールは、長い値が 1 つあると、見出しとすべての行が画面の幅で折り返される。IP アドレスの多い名前（この PC の名前など）のような長い値で、実機の画面を見て確かめる
- DNS の問い合わせは、ループバック（`127.x.x.x`）の UDP 53 番で答える補助スクリプトで確かめる（`tests/Test-NameResolution.Tests.ps1` を参照）。管理者でなくても待ち受けられ、0.0.0.0:53 を別のプロセスが使っていても待ち受けられる。番地は実行のたびに乱数で選ぶ。`.test` の名前を、本物の OS や DNS サーバーに聞かない
- `Resolve-DnsName` を呼ぶと DnsClient モジュールが自動で読み込まれ、global に定義した同じモジュールの偽の関数（`Get-DnsClient` など）が本物に置き換わる。本物の `Resolve-DnsName` と偽の関数を一緒に使うときは、先に `Import-Module DnsClient` してから偽の関数を定義する
- テストの大きな `try` には `catch` を付けて、途中で止まったら失敗に数える。`catch` がないと、コマンドレットの止まるエラー（`Import-Csv` のファイルがないなど）のあと、何も言わずに `try` の後ろの `END` まで進む（`throw` ならスクリプトごと止まる）。Invoke-Tests でも合格の数が減るだけで、気づけない
- 制約付き言語モードは、環境変数 `__PSLockdownPolicy` では試せない（5.1 はプロセスの環境変数では効かず、コンピューター全体の設定は環境を汚す）。起動した PowerShell の中で `$ExecutionContext.SessionState.LanguageMode = 'ConstrainedLanguage'` にしてから、`&` でツールを呼ぶ（5.1 と 7 の両方で効く）
- わざとバグのテストを `Start-Process` で並べて流すときは、`-WorkingDirectory` に各コピーのフォルダを渡す。渡さないと、保存先を変えるバグが、起動した側の現在のフォルダ（リポジトリ）に結果を作る
- テストが書き出す補助の .ps1（偽の型を読み込むラッパーなど）を BOM なしで書くときは、ASCII だけにする。5.1 は Shift_JIS として読むため、C# のコメントの日本語が化けて次の行まで飲み込み、`Add-Type` がコンパイルエラーになる。偽の型が読み込まれないと、ツールは本物で動き、テストは「偽物の結果が出ない」とだけ失敗する（Find-FileLock 1.1.0 のテストで、5.1 だけ 30 件失敗した）
- ツールの中の C# の一部（並べて問い合わせる `QueryBatch` など）をテストの偽の型と組み合わせるときは、ツールのファイルから切り出して使う（写しを持つと、ツールを直したときにずれる。`tests/Find-FileLock.Tests.ps1` を参照）。並べる処理は、名前で結果を変える偽物で、本数を変えても結果が同じになることと、期待する順番を組み立てて比べる。途中で止めるテストは、偽物で問い合わせた回数を数え、止めた後に増えないことを確かめる
- COM の偽物を `Add-Member -MemberType ScriptMethod` で作ると、例外の包まれ方が本物と違う（本物は `MethodInvocationException` や `GetValueInvocationException` に包まれて届く）。例外の処理を確かめるときは、C# のクラスで作る（`tests/Compare-SystemState.Tests.ps1` を参照）
- `New-Object` を global の関数で差し替えるときは、本物の結果を `,` で包んで返す。包まないと、コレクションが要素に分かれて出てくる
- コマンドプロンプトの `\"` のヒントは、後ろに引数を続けて確かめる。`"C:\data\"` が最後の引数なら、残った `"` を外して普通に動くツールがある（`Remove-Quote`）。後ろに空白を含む引用符付きの値（`-NoSuchName "a b"` など）が続く場合と、パラメーターの名前の書き間違いも確かめる（1.0.0 では、どちらも英語のエラーだった）。書き間違いは、ほかのパラメーターの省略形にならない名前で試す（`-Exclud` は `-Exclude` の省略形として通り、普通に動く）。PowerShell から `cmd /c` に直接書くと引用符が変わるので、`.cmd` ファイルに書いて起動する
- `[powershell]::Create()` の `Stop()` は、動いている最中に呼んでも、取りこぼして最後まで動き続けることがある（5.1 でも 7 でも。Convert-TextEncoding のテストの条件で 10 回に 5 回）。止まることを確かめる項目は、1 回の結果で判定せず、何度か試す
- pwsh から `Start-Process powershell.exe` で 5.1 を起動すると、7 のモジュールの場所（`PSModulePath`）を引き継ぎ、`Get-FileHash` や `Get-Acl` が「モジュールを読み込むことができません」になる。わざとバグのテストを 5.1 で並べて流すときは、`powershell.exe` から起動する
- どの処理に時間がかかっているかは、ツールを `[powershell]::Create()` で動かし、`Streams.Progress` の表示が変わった時刻を記録すると、ツールを変えずに測れる。Ctrl+C の合図にする表示が出るまでの秒数も、これで測る
- 画面（文字を何文字分の幅で描くか）で表示を変えるツールは、テストではツールの出力を受け取る（リダイレクトする）ため、判定が働かない。判定を書き換えたコピーで確かめ、本物の画面は `Start-Process` で開いたウィンドウ（既定の端末で開く Windows ターミナルと、`conhost.exe powershell.exe` で開く conhost）と `Start-Transcript` で確かめる（`tests/Get-FolderTree.Tests.ps1` を参照。`[Console]::Write` で書いた文字は記録に残らない）。ただし、画面にどう見えるか（字形の重なりなど）は記録では分からない。実機確認で、画面のスクリーンショットを見せてもらう（Get-FolderTree 1.0.2 は、conhost は全角の幅で描くという前提で作り、実機の画面で崩れているのを見て直した）
- 本物の状態の結果に、ツールが訳していない英語の値（`Unknown` など）が残っていないかを確かめる。Get-ServerInventory は、管理者でないときにサービスのスタートアップが `Unknown` のまま CSV に出ていたのを、テストの環境（管理者でない）で毎回出ていたのに見逃し、実機確認の一般ユーザーの実行で見つけた
- 共有フォルダを 2 つのサーバーに見立てるときは、この PC の管理共有の `\\127.0.0.1\C$` と `\\localhost\C$`（`\\<PC 名>\C$` も）を使う。管理者でない環境でも開ける。`127.0.0.2` はすぐに 1231（届かない）を返すので、つながらないサーバーに使える（外へは通信しない）
- `icacls /deny ... (W)` の W には同期（SYNCHRONIZE）も含まれ、読むこともできなくなる。書き込みだけを拒否するときは `(WD,AD)` にする
- 共有フォルダ越しのアクセス拒否は、Windows が少し前の結果を覚えている（キャッシュ）ため、設定してもすぐには効かない。置き換え先の「権限なし」などは、ツールを書き換えたコピーで確かめる
- テストの一時フォルダ（`GetTempPath`）と `%TEMP%`・`%TMP%` は、PC によって文字が一致しない（Windows Server の 8.3 形式の名前など）。環境変数の展開を確かめるときは、テストで環境変数を作って子のプロセスに引き継がせる
- Windows Server の PowerShell 7（Windows ターミナル）では、Ctrl+C のキーを送る補助の `AttachConsole` がエラー 5 になることがある。キーを送れなかったときはスキップにする
- 開発に使っている PC（Windows 11 Insider・ウイルスバスター・Acronis）は、Update-ShortcutTarget のテスト（管理共有越しに .lnk を数百個作り・書き換え・消し、プロセスを数十回起動する）の最中に 2 回ブルースクリーンになった（2026-11-13。スタックに Trend Micro の tmeyes.sys と condrv.sys）。このテストとわざとバグは、FGTEST の VM で流す
- 同じ PC では、`icacls` で削除の拒否（`(DE)`・`(DC)`）を付けると、icacls のプロセスが何も出さずに終わり（終了コード 0）、ACL も付かない（ウイルス対策ソフトか Acronis の振る舞いの監視と思われる。`(RD)`・`(R)`・`(WD,AD)` は通る）。削除の拒否は .NET の `SetAccessControl` で付ける。本人の `Delete` と、親のフォルダの `DeleteSubdirectoriesAndFiles` の両方を拒否する（本人だけだと、親の権限で消せる。`tests/Remove-OldFile.Tests.ps1` を参照）
- 確認（`Read-Host`）を待っている間の Ctrl+C は、ツールのコピーで `Read-Host` の行を `throw (New-Object Management.Automation.PipelineStoppedException)` に書き換えると再現できる。この例外は `catch` に捕まらず、`finally` だけが動く（5.1 と 7 の両方。`tests/Remove-OldFile.Tests.ps1` を参照）
- 削除・移動するツールの Ctrl+C（`[Console]::TreatControlCAsInput` で受け取る）は、起動した側の PowerShell と同じコンソールの設定を変える。実機確認では、ツールが終わった後に `Start-Sleep` を Ctrl+C で止められるか（設定を戻せているか）も確かめる
- 管理者として実行すると、テストで作ったフォルダの所有者は自分ではなく Administrators になり、CREATOR OWNER から作られる設定も Administrators の SID になる。所有者や CREATOR OWNER の分を「自分」と決め打ちしない（Get-FolderPermission の実機確認で、管理者の回帰テストが 2 件失敗した）
- 共有のフォルダそのもの（共有のルート）の動きは、テストの環境（管理者でない）では本物の共有を作れないので確かめられない。実機確認で本物の共有（`New-SmbShare`）を作り、ローカルのパス・`\\localhost`・ほかの PC からの共有越しの 3 つで確かめる（Get-FolderPermission の共有のルートの問題は、ここで見つかった）
- ほかの PC から、管理者でないユーザーとして共有越しに確かめるときは、`runas /netonly /user:FGTEST\t-yamada powershell.exe` で開いた PowerShell を使う（ネットワーク越しのときだけそのユーザーになる。同じサーバーに管理者で `net use` していても、別につながる）
- FGTEST-FS で `runas` で開いた PowerShell の画面は、日本語を含む長い行の表示が崩れる（PowerShell の起動メッセージから崩れる）。その画面で動かしたツールの結果は、ファイルに保存して確かめる
- ファイルが多いときのメモリは、本物のファイルを何十万個も作らずに、外部コマンド（robocopy）の代わりに、用意した記録を写すだけの偽物（.ps1）を動かして確かめる。測るのは、ツールを `&` で呼んだ PowerShell の `PeakPagedMemorySize64`。片付けられていないごみも入るので、上限には余裕を持たせ、わざと 1 件ごとにオブジェクトを持たせたときに失敗することを確かめる（Backup-Folder の 30 万件で、正しい版は 167 MB、1 件ごとに持たせると 844 MB。`tests/Backup-Folder.Tests.ps1` を参照）
- データを少しずつ読む処理は、ツールから関数を AST で切り出し、1 回に読む大きさを細かく変えて（4～80 バイト）、まとめて読んだときと同じになるかを比べる。サロゲートペアの途中や CR と LF の間で区切られたことも、区切りの位置から数えて確かめる（`tests/Backup-Folder.Tests.ps1` を参照）

## コミット

- このリポジトリのコミットの作成者は、GitHub の noreply アドレス（git config で設定済み）
- `doc/` と、ツールの実行結果（`DiskUsage_*/`、`Backup_*/` など）はコミットしない。新しいツールを足したら、結果のフォルダの名前を `.gitignore` に足す
- コミットは目的ごとに分ける（ツールの追加、テスト、設定など）。ブランチの中でも分け、直しのコミットはそのまま残す（squash しない）
