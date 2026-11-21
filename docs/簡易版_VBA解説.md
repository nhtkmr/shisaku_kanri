# 試作日程 簡易版 VBA 解説

対象：`simple/試作日程_簡易版.xlsm` の VBA（ソースは `simple/src/modMain.bas`）

この資料は、VBA を読んで直したい人向けの解説です。画面の使い方は `simple/README.md`、考え方の全体像は `docs/簡易版_概要.html` を見てください。

---

## 1. 全体の構成

| ファイル | 役割 | ブックに残るか |
|---|---|---|
| `simple/src/modMain.bas` | 本体。ボタンから呼ばれる処理と、割付・チェック・ガント描画のすべて（約1500行） | 残る |
| `simple/src/frmCalendar.txt` | カレンダーの UserForm `frmCalendar` のコード（ボタンはコードで並べる） | 残る |
| `simple/src/clsCalDay.cls` | カレンダーの日付ボタン1個のクリックを受けるクラス | 残る |
| `simple/src/modSetup.bas` | 新しいブックを作るときだけ使う（シート・見出し・入力規則・ボタン・サンプルデータ） | 作成後に削除 |
| `simple/build.ps1` | 上のものを Excel に読み込ませてブックを作る PowerShell。各シートにダブルクリックのイベントも入れる | ― |

ブックの中の VBA は **modMain（本体）、frmCalendar と clsCalDay（カレンダー）、各シートの3行のイベント**です。

### シートと役割

| シート | 定数 | 中身 |
|---|---|---|
| 予約 | `SH_RSV` | 1行＝熱処理1回。3行目が見出し、4行目からデータ |
| ガント | `SH_GANTT` | 行＝炉と治具。稼働時間は1列＝1時間、夜・休日は1列に詰める |
| 品番ガント | `SH_PGANTT` | 行＝品番 |
| 月間 | `SH_MONTH` | 1列＝1日 |
| 設定 | `SH_SET` | 炉（A:C、色 D）、治具（E:F、色 G）、始業・終業など（H:I）、休日一覧（K） |

### ボタンと呼ばれる処理

| ボタン | マクロ | 中でやること |
|---|---|---|
| 自動割付 | `AutoScheduleButton` → `AutoSchedule` | 割付 → `CheckAll` → `DrawGantt` |
| チェック | `CheckButton` | `CheckAll` → `DrawGantt` → 件数を表示 |
| ガント更新 | `DrawGanttButton` → `DrawGantt` | 3枚のガントを描き直す |
| ← 前週 / 次週 → | `PrevWeek` / `NextWeek` | 表示中のガント系シートの B1 を ±7日 → `DrawGantt` |
| 今日 | `GoToday` | B1 を空欄に戻す → `DrawGantt` |
| （日付のセルをダブルクリック） | 各シートの `Worksheet_BeforeDoubleClick` → `OnDateDoubleClick` | カレンダーを出して値を書く（4-4） |

---

## 2. いちばん大事な考え方：時間を「スロット」で扱う

日時をそのまま比べると、日付の計算や小数の誤差で間違いやすくなります。そこで、**基準日 `gBase` の 0:00 から何時間目か** という整数（スロット）に直して計算します。

```
スロット 0  = 基準日 0:00
スロット 8  = 基準日 8:00
スロット 32 = 翌日 8:00
```

| 関数 | 役割 |
|---|---|
| `SlotFloor(日時)` | 日時 → スロット（切り捨て）。開始や納期の変換に使う |
| `SlotCeil(日時)` | 日時 → スロット（切り上げ）。「今」の変換に使う |
| `SlotDate(t)` | スロット → 日時。シートに書き戻すときに使う |
| `IsWorkTime(t)` | その1時間が稼働時間か（`gWork(t)` を見るだけ） |

基準日 `gBase` は、予約シートに出てくる一番早い日付（開始・納期）と今日のうち早いほうです。期間 `gSlots` は一番遅い日付の180日先まで取っています（`LoadSettings` の中）。

### 1件の予約が占める時間

```
開始 s ──処理時間 h──▶ 終了 e = s + h ──取出し待ち──▶ 取出し rel
        炉と治具は s 〜 rel の間ふさがる
```

取出し `rel` は `CalcRel` で求めます。終了 `e` から1時間ずつ進めて、最初に人がいる時刻を探します。

```vb
Private Function CalcRel(ByVal s As Long, ByVal h As Long) As Long
    t = s + h
    Do While t < gSlots
        If IsWorkTime(t) Or IsWorkTime(t - 1) Then Exit Do   ' 稼働中、または終業時刻ちょうど
        t = t + 1
    Loop
    CalcRel = t
End Function
```

`IsWorkTime(t - 1)` があるので、17:00 ちょうどに終わった処理はその場で取り出せます。20:00 に終わると夜は誰もいないので、翌朝 8:00（週末なら月曜 8:00）が取出しになります。

---

## 3. データの持ち方（モジュール変数）

すべての処理は、最初に `LoadSettings` でシートを読み、配列に入れてから計算します。シートのセルを1つずつ読み書きすると遅いためです。

### 設定から読むもの

| 変数 | 中身 |
|---|---|
| `gNF`, `gFName()`, `gFOK()` | 炉の数・名前・使用可否（×なら False） |
| `gFColor()` | 炉の色（D 列のセルの塗り。塗りなし＝-1） |
| `gNJ`, `gJName()`, `gJStock()` | 治具の数・名前・保有数 |
| `gJColor()` | 治具の色（G 列のセルの塗り。塗りなし＝-1） |
| `gWork(t)` | スロット t が稼働時間か（始業・終業・土日・休日一覧から作る） |

### 予約から読むもの（i = 予約シートの何行目か。1 = 4行目）

| 変数 | 中身 |
|---|---|
| `gN` | 予約の行数（最後に何か書いてある行まで） |
| `gV(i, 列)` | 予約シートの値そのまま（列は `C_PART` などの定数） |
| `gF(i)` / `gJ(i)` | 炉・治具の番号。0＝空欄、-1＝設定に無い名前 |
| `gQ(i)` | 治具の個数（空欄は1） |
| `gH(i)` | 処理時間（1時間単位に切り上げ） |
| `gS(i)` / `gRel(i)` | 開始と取出しのスロット（未定は -1） |

### 使用状況（割付・チェック・ガントで共通）

| 変数 | 中身 |
|---|---|
| `gFBusy(炉, t)` | 0＝空き、>0＝使っている予約の番号 i |
| `gJUse(治具, t)` | その時間に使っている個数の合計 |

`Mark i, s, rel` を呼ぶと、予約 i の s〜rel を `gFBusy` と `gJUse` に書き込み、`gS(i)` と `gRel(i)` を入れます。

---

## 4. 処理の流れ

### 4-1. 自動割付 `AutoSchedule`

```
LoadSettings                       ' ① 設定と予約を読む
RegisterStarts True                ' ② ロック○の行を先に「使用中」にする
ord() ← ロックしていない行          ' ③ 優先 → 納期 → 行番号 で並べる（SortRows / RowLess）
For 各行 i（並べた順）
    If CanTry(i) Then              '    炉・処理時間がそろい、炉が使用可、個数 ≦ 保有数
        For s = 今 To 最後
            If CanPlace(i, s, rel) Then Mark i, s, rel : Exit For   ' ④ 一番早く置ける時間
        Next
    End If
Next
開始を書き戻す（置けなかった行は 開始・終了・取出し を消す）
CheckAll True                      ' 終了・取出し・チェック列を書く
DrawGantt False                    ' ガント3枚を描き直す
```

`CanPlace` の中身は次のとおりです。

```vb
If Not IsWorkTime(s) Then Exit Function          ' 投入は人がいる時間だけ
rel = CalcRel(s, gH(i))
For t = s To rel - 1
    If gFBusy(f, t) <> 0 Then Exit Function      ' 炉が使用中
    If gJUse(j, t) + gQ(i) > gJStock(j) Then Exit Function   ' 治具が足りない
Next
CanPlace = True
```

**ポイント**
- 炉は予約シートで選んだものに固定です。別の炉には移しません。
- 一番早い空きに順番に入れる方法（貪欲法）です。全体の最適は狙いません。そのぶん、結果が読みやすくなります。
- 「今」より前には入れません（`nowS = SlotCeil(Now)`）。

### 4-2. チェック `CheckAll`

`RegisterStarts False` で、開始が入っている行を**全部**登録してから、1行ずつ判定します。手で開始を書き換えた行もここで反映されます。

| 判定 | コードの条件 | チェック列の表示 |
|---|---|---|
| 入力不足 | 炉・処理時間のどちらかが空 | 入力不足 |
| 未登録 | `gF(i) = -1` / `gJ(i) = -1` | 炉が未登録 / 治具が未登録 |
| 使用不可 | `gFOK(炉) = False` | 炉が使用不可 |
| 個数オーバー | `gQ(i) > gJStock(治具)` | 個数が保有数より多い |
| 未割付 | 開始が空 | 未割付 |
| 時間外 | `Not IsWorkTime(gS(i))` | 時間外 |
| 炉の重なり | 同じ炉の別の行 k と `gS(k) < gRel(i) And gS(i) < gRel(k)` | 炉重複(No.k) |
| 治具不足 | s〜rel のどこかで `gJUse > 保有数` | 治具不足(治具名) |
| 納期遅れ | `gRel(i) > DueSlot(i)`（納期日の翌日 0:00） | 納期遅れ |

複数あるときは「・」でつなぎます（`AddMsg`）。あわせて 終了・取出し を計算して書き、色を付けます。ロック行は水色、未割付は黄色、問題ありは赤です。戻り値は問題のある行の数です。

### 4-3. ガント `DrawGantt`

`DrawSheet(ガント)`、`DrawSheet(品番ガント)`、`DrawMonth()` の順に呼びます。どれも先頭で `LoadSettings` → `RegisterStarts False` を行うので、シートの今の内容がそのまま描かれます。

#### 夜・休日を詰める：`BuildColumns`

スロット（1時間）とシートの列は1対1ではありません。`BuildColumns` で対応表を作ります。

```
gSCol(x)  … 表示開始から x 時間目が何列目か
gCHour(c) … 列 c の時刻（-1 ＝ 夜や休日をまとめた列）
gNCol     … 列の数
```

1時間ずつ見ていき、次のどれかに当たったら新しい列にします。

- 稼働時間（1時間＝1列）
- 日の始まり（0:00）
- 稼働時間外に入った最初の1時間

それ以外の稼働時間外は、前の列にまとめます。その結果、平日は「夜明け前1列＋稼働9列＋夜1列」、休日は1列になります。設定シート I7 が × のときは、毎時間が新しい列になります（従来の1時間1列）。

描画の各所では、スロットを `ColOf(x)` で列に直してから塗ります。重なりの判定（`fc`）や治具の割り当ては、スロットのまま計算します。

#### バーの描き方：`PaintBar`

1件の予約を1行に描きます。

- s〜e：塗りつぶし（呼ぶ側が渡す色。炉の行・品番の行は `FurnColor(i)`、治具の行は `JigColor(i)`）
- e〜rel：同じ色を薄くした斜線（取出し待ち）
- 先頭のセルにラベル（ロック行は太字、納期遅れは赤字）

炉の行、治具の行、品番の行のどれも、この1つの関数で描いています。

#### 治具の行：`AssignJigLanes`

治具は保有数の分だけ行（レーン）を作ります。どの予約がどのレーンを使うかは次のように決めます。

1. 表示期間にかかる予約を、開始の早い順に並べる
2. 1件ずつ、空いているレーン（前の予約の取出しが済んでいるもの）に、個数の分だけ入れる
3. 保有数の分では足りないと、レーンが増える。増えた分は「治具 不足」の行として赤で描く

結果は `jN(治具)` ＝ 行数、`lanes(i)` ＝ 予約 i が使うレーン番号（"1,2" の形）で返します。

#### 月間：`DrawMonth`

1列＝1日です。日ごとに、その日 [ds, ds+24) にかかる予約を集めます。

- 炉の行：処理（s〜e）がかかる予約の品番を「/」でつないで書く。取出し待ちだけの日は斜線。その日の予約どうしで時間が重なれば赤。
- 品番の行：その日の処理名。納期日のセルに赤い右罫線。納期遅れは赤字。

#### 表示開始日：`StartDate`

B1 に日付があればそれを使います。空欄なら、ガントと品番ガントは前日、月間は今週の月曜から表示します。`PrevWeek`、`NextWeek`、`GoToday` は、今開いているガント系シートの B1 を書き換えてから `DrawGantt` を呼びます（`GanttSheetOrDefault`）。

### 4-4. カレンダー入力 `OnDateDoubleClick` / `PickDate`

```
シートでダブルクリック
  → Worksheet_BeforeDoubleClick（各シート。build.ps1 が入れる）
  → OnDateDoubleClick(シート, セル)     ' 対象のセルでなければ False を返して普通の編集に任せる
      → PickDate(今の値, 時刻も?, 結果)  ' 設定シートから始業・終業・休日を読み、frmCalendar を出す
      → セルに書く（クリアなら消す）
      → 開始なら CheckAll + DrawGantt、ガントの B1 なら DrawGantt True
```

| 対象のセル | 時刻 | 書いたあと |
|---|---|---|
| 予約の納期（`C_DUE`） | なし | なにもしない |
| 予約の開始（`C_START`） | 始業〜終業の1時間刻み | `CheckAll` → `DrawGantt` |
| 設定の休日一覧（K4:K203） | なし | なにもしない |
| ガント・品番ガント・月間の B1 | なし | `DrawGantt True` |

frmCalendar は .frx（バイナリ）を持たないように、`Setup` の中でボタン・ラベル・コンボボックスを `Me.Controls.Add` で並べます。
日付ボタン42個のクリックは `clsCalDay`（`WithEvents`）が受けて、フォームの `DayClicked` を呼びます。
結果は `GetState()`（0＝キャンセル、1＝日付、2＝クリア）と `GetResult()` で取り、最後に `Cleanup`（フォームとボタンの相互参照を切る）→ `Unload` します。

---

## 5. 関数一覧（modMain）

### ボタン・入口

| 関数 | 説明 |
|---|---|
| `AutoScheduleButton` / `CheckButton` / `DrawGanttButton` | ボタン用の入口。`gSpeed` を0に戻してから本体を呼ぶ |
| `PrevWeek` / `NextWeek` / `GoToday` | 表示期間を動かす |
| `OnDateDoubleClick` / `PickDate` | 日付のセルのダブルクリック → カレンダー（4-4） |
| `SetQuiet(True)` / `LastMessage()` | テストやビルドのとき、メッセージボックスを出さずに結果の文だけ取る |

### 割付・チェック

| 関数 | 説明 |
|---|---|
| `AutoSchedule` | 自動割付の本体（4-1） |
| `CanTry(i)` | 自動で置く条件がそろっているか |
| `CanPlace(i, s, rel)` | s に置けるか。置けるなら取出し rel を返す |
| `Mark(i, s, rel)` | 炉と治具を使用中にする |
| `RegisterStarts(lockedOnly)` | 開始が入っている行を登録（True ならロック行だけ） |
| `SortRows` / `RowLess` | 優先 → 納期 → 行番号 で並べる（挿入ソート） |
| `CheckAll(silent)` | チェックの本体（4-2） |
| `AddMsg` / `RowLabel` | チェック文をつなぐ／「No.3」のような名前 |

### ガント

| 関数 | 説明 |
|---|---|
| `DrawGantt(show)` | 3枚を描き直す。show=True なら描いたシートを表示 |
| `DrawSheet(シート名, parts)` | 時間ガント。parts=False ならガント、True なら品番ガント |
| `DrawMonth` | 月間ガント |
| `BuildColumns` / `ColOf` / `FirstSlotOfCol` | スロットと列の対応表（夜・休日を詰める） |
| `AssignJigLanes` | 治具のレーン割り当て |
| `PaintBar` | 1件分のバーを描く |
| `PartNote` | 品番の行の B 列（「2件 納期11/26」） |
| `DueSlot(i)` | 納期日の終わり（翌日 0:00）のスロット |
| `DayHasWork` | その日に稼働時間があるか（休日判定） |
| `FurnColor` / `JigColor` | 予約の色。設定シートで炉（治具）に塗った色、塗りなしなら `RowColor` |
| `CellFill` | セルの塗りの色（塗りなし＝-1） |
| `RowColor` / `Lighten` | 予約ごとの自動の色／薄い色 |
| `StartDate` / `ShiftStart` / `GanttSheetOrDefault` | 表示開始日と移動 |

### 読み込み・時間・小物

| 関数 | 説明 |
|---|---|
| `LoadSettings(extra)` | 設定と予約を読んで配列を作る。extra は表示開始日（期間をそこまで広げる） |
| `LastDataRow` / `RowBlank` / `IsLocked` | 予約の最終行／空行か／ロックか |
| `IsWorkTime` / `CalcRel` | 稼働時間か／取出し時刻 |
| `SlotFloor` / `SlotCeil` / `SlotDate` / `HourOf` | 日時とスロットの変換、「8:00」から時を取り出す |
| `NzStr` / `NzNum` / `IsDateV` / `MaxL` / `MinL` | 空欄やエラー値でも落ちないための小物 |
| `SpeedOn` / `SpeedOff` | 画面更新を止める／戻す（呼び出しが入れ子でも大丈夫なように回数で管理） |
| `Notify` | メッセージ（SetQuiet 中は出さない） |

---

## 6. よくある直し方

| やりたいこと | 直す場所 |
|---|---|
| 予約シートに列を足す | `C_*` 定数と `N_COLS`（modMain）、`SetupReserve` の見出しと幅（modSetup）。今あるブックでは、列を挿入したあと定数を合わせる |
| 優先の付け方を変える | `RowLess` |
| 取出しのルールを変える（夜間も取り出せる、など） | `CalcRel` |
| 炉が空いていれば別の炉に移したい | `AutoSchedule` の枠探しで、`gF(i)` の代わりに候補の炉を順に試す（`CanPlace` に炉の番号を渡すように変える） |
| 治具の使用後に待ち時間を入れる | `Mark` と `CanPlace` の治具の範囲を `rel + 待ち時間` まで延ばす |
| チェックの項目を足す | `CheckAll` の中で `AddMsg msg, "…"` を足す |
| ガントの色を変える | 炉・治具ごとなら設定シート D・G 列を塗る。自動の色は `RowColor` のパレット、`PaintBar`、灰色は `RGB(230, 230, 230)` |
| 月間の最大日数を変える | `M_MAXDAYS` |

---

## 7. 作り直しとソースの取り込み

### ブックを作り直す（サンプルデータに戻る）

```
cd simple
powershell -ExecutionPolicy Bypass -File build.ps1 -Force
```

- Excel の「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にしておく必要があります。
- ブックを Excel で開いたままだと上書きできません。

### 使っているブックの VBA だけ差し替える（データを残す）

1. `modMain.bas` を **Shift_JIS（cp932）・改行 CRLF** で保存し直す（ソースは UTF-8 なので、そのままでは文字化けする）
2. VBA エディタ（Alt+F11）で modMain を右クリック →［解放］（エクスポートはしない）
3. ［ファイル］→［ファイルのインポート］で、保存し直した modMain.bas を読み込む
4. シートやボタンを足した変更（例：月間シート）のときは、modSetup の該当部分を手で行うか、作り直したブックに予約・設定の行をコピーする
5. 列の位置が変わった変更（例：着手可能日の列の削除）のときは、予約シートの列も同じように削除する。カレンダーを足すときは frmCalendar・clsCalDay・シートのイベントも要るので、作り直したブックにデータをコピーするほうが簡単

---

## 8. 書くときの注意

- **Shift_JIS にない文字は使わない。** ◀ ▶ などはボタンで「?」に化けます。← → や ○ × は大丈夫です。
- **1行の If に Else や複数の文を詰めない。** `If a Then b Else c` 程度にとどめ、それ以上はブロックの If にします。
- **配列のインデックスを連ねない。** `a(i)(j)` の形は避け、一度変数に入れてから使います。
- **`And` は両辺を必ず評価する。** `If gF(i) > 0 And gFOK(gF(i))` は、gF(i)=0 のとき配列の範囲外でエラーになるので、If を2段に分けます。
- **画面更新は `SpeedOn` / `SpeedOff` で囲む。** エラー処理（`EH:`）では `gSpeed = 1 : SpeedOff` で必ず戻します。
- **UserForm の Public 変数を Object 経由で触らない。** `Dim f As Object` から `f.変数 = 値` とするとエラー 40036 になる。受け渡しは Sub / Function で行う（frmCalendar の `Setup` / `GetState`）。
- **フォームに `Release` などの名前を付けない。** フォームが元から持っているメンバー名と重なり「このメンバー識別子は既に…」のコンパイルエラーになる。
- **メッセージは `Notify` で出す。** 自動テストでは `SetQuiet True` にすると止まらずに流せます。
