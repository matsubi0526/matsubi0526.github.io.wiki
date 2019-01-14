## PowerPoint VBA の個人メモ
### 日付の操作
#### 現在日時の取得（2019-01-14）
- `Now()` 関数で取得。加減操作は`DateAdd` 関数。返り値は`Date`。
- コード表記にするには```で囲む。
```
Sub Macro2(mn As Long)
    Dim nowDateUTC As Date, TmpDate As Date
    Const JST2UTC As Long = -9
    nowDateUTC = DateAdd("h", JST2UTC, Now())
    TmpDate = DateAdd("n", mn, nowDateUTC)
    Debug.Print TmpDate
    Debug.Print Format(TmpDate, "yyyymmddhhnnss")
End Sub
Sub Macro3()
    Call Macro2(-150) ' 150分前を取得
End Sub
```
- `Marco3` を実行して、イミディエイトに以下のように表示されればOK。
- 現在時刻を取得し、2時間半前の時刻をUTC表示させるというシンプルなサブプロシージャ。
```
2019/01/14 11:04:53  # => Date
20190114110453       # => String
```