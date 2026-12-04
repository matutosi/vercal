# vercal

vercal is Python code to create weekly verical calendar.  
You can use web version developed with streamlit and on your PC.  

vercalは，週間の縦型カレンダーを作成するPythonのコードです．
streamlitを使ったweb版もあります．
もちろん，コードをダウンロードすれば，自分のパソコンでも実行可能です．

## How to use on the web, web版の使い方

https://vercal.streamlit.app/

### basig settings 基本設定

set basic settings on the left sidebar.  

左側の項目を設定する．  

<img src="img/vercal_setting.png" width="80%"/>

- Year，年  
- Starts with April: Start with April (checked), with January (unchecked)，4月始まり(チェック)，1月始まり(チェックなし)  
- Range in a day: Start and end hour of a day，1日の開始・終了時刻  
- Starts with Monday: Start with Monday (checked), with Sunday (unchecked)，月曜始まり(チェック)，日曜始まり(チェックなし)   
- Adujst left: Adjust left (checked), adjust right (unchecked)，1週間の左寄せ(checked), 右寄せ (unchecked)

To include repeated schedules in your calendar, upload excel file (see next section) with "Browse files".   
繰り返しの予定を入力するときは，次の項目のエクセルのファイルを用意して，「Browse files」からアップロードする．  

List of Schedules will be shown on the right.   
ファイルをアップロードすると，右側に予定の一覧が表示される. 

<img src="img/vercal_schedule.png" width="80%"/>

### Format of repeated schedule 繰り返しの予定の書式

Forma of Excel file  
エクセルファイルの書式  

| period_start | period_end | event_start | event_end | event             | except                 |
| ------------ | ---------- | ----------- | --------- | ----------------- | ---------------------- |
| 2025-04-09   | 2025-07-10 | 10:30       |     12:00 | math              | 2025-05-07;2025-05-14  |
| 2025-04-14   | 2025-07-10 | 12:30       |     12:30 | only start        |                        |
| 2025-04-01   | 2025-04-01 |             |           | entrance ceremony |                        |

- period_start: start date of an event
  The event repeats every week on the day of the week of `period_start`
- period_end  : end date of an event
  Leave it empty (or the same as `period_start`) for a single day event
- event_start : start time of an event
- event_end   : end time of an event
  No ending time, set the same as event_start
  No start and end time, the event is drawn as an all day event next to the circles under the date
- event       : event name
- except      : date for exception
  Separate with ";" for multiple date

- period_start: 予定の開始年月日
  period_start の曜日で，毎週くり返す (曜日の入力は不要)
- period_end  : 予定の終了年月日
  空 (または period_start と同じ日) にすると，period_start の1日だけの予定になる
- event_start : 予定の開始時刻
- event_end   : 予定の終了時刻
  終了時刻がない場合は，event_startと同じ時刻を入力
  開始・終了の時刻がどちらもない場合は終日の予定として，日付の下の丸の横に書く
- event       : 予定の内容
- except      : 除外年月日
  複数のときは，";"(半角のセミコロン)で区切る

A `week_of_day` column in older files is still accepted.  
Write one of `mon`, `tue`, `wed`, `thu`, `fri`, `sat`, `sun` (case-insensitive); the event starts on the first such day on or after `period_start`.  
Note: in older files, an empty `week_of_day` meant a single day event. It now repeats every week until `period_end`, so set `period_end` to the same date as `period_start` (or leave it empty) for a single day event.  

以前の書式の `week_of_day` 列があれば，その曜日を使う．  
書ける値は `mon`・`tue`・`wed`・`thu`・`fri`・`sat`・`sun` のいずれかで，大文字・小文字は問わない．period_start 以降で最初のその曜日から始まる．  
注意: 以前の書式では，`week_of_day` が空の行は単発の予定だった．今は period_end まで毎週くり返すので，単発にするときは period_end を period_start と同じ日にする (または空にする)．  

### Create calendar カレンダーの作成

左上の「Create calendar」をクリックすると，カレンダーの生成がはじまるので，暫く待つ．   
Click "Create calendar" to create calendar and wait for finish.  

<img src="img/vercal_download.png" width="80%"/>

カレンダーが生成されると，「DOWNLOAD CALENDER」と表示されるので，クリックする．   
After creating calendar, click "DOWNLOAD CALENDER".   

Created PDF file is as below.   
生成したPDFファイルは次のとおり．  

<img src="img/vercal_pdf.png" width="80%"/>


### Output example 出力例

Below is a page of the generated PDF (A5, 4 days per page, Monday start, 6:00-22:00), created from the sample `schedule.xlsx`.  
下は，同梱の `schedule.xlsx` から生成した PDF の1ページ (A5，1ページ4日，月曜始まり，6:00-22:00)．

<img src="img/vercal_output_example.png" width="60%"/>

Each day has three memo circles at the top, hour lines, and 10-minute dots. Events are drawn as boxes; an event without an end time is drawn as a single line, and a long event name is wrapped inside the box.  
1日ごとに，上部のメモ欄 (丸3つ)，時間線，10分ごとの点がある．予定は枠で描かれ，終了時刻のないものは線1本で描かれる．予定名が長いときは枠の中で折り返す．

## Run with Phthon on your PC Pythonでの実行

### Command line コマンドライン

```
python vercal.py --year 2026 --schedule schedule.xlsx --out 2026_calendar.pdf
```

Options: `--font`, `--hour-start`, `--hour-end`, `--january-start`, `--starts-with-sun`, `--adjust-right`, `--open` (`--help` for all).  
主な引数: `--font` (フォント)，`--hour-start`/`--hour-end` (1日の開始・終了時刻)，`--january-start` (1月始まり)，`--starts-with-sun` (日曜始まり)，`--adjust-right` (右寄せ)，`--open` (できた PDF を開く．Windows のみ)．`--help` で一覧が出る．

The bundled font is used when `--font` is omitted.  
`--font` を省くと，同梱のフォントを使う．

### As a module モジュールとして

```{python}
import os
import calendar
from datetime import datetime, timedelta
import pandas as pd

from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A5
from reportlab.lib.units import mm

import event
import vercal

# base settings
year            = 2025
hour_start      = 6     # start hour in a day
hour_end        = 22    # end hour in a day
starts_with_mon = True  # True: starts with Monday, False: with Sunday
adjust_left     = True  # True: adjust left, False: adjust right
font_path = './HackGen35Console-Regular.ttf' # not work in font directory

# event data
path = 'event.xlsx'
df_input = pd.read_excel(path)
df_date = event.generate_schedule(df_input)
df_event = event.format_events(df_date)

path_calendar = calendar_weekly_vertical(year, 
    font_path       = font_path, 
    hour_start      = hour_start, 
    hour_end        = hour_end,
    starts_with_mon = starts_with_mon, 
    adjust_left     = adjust_left, 
    df_event        = df_event)
```


## Test テスト

```
pip install -r requirements.txt -r requirements-dev.txt
pytest
```

`tests/` に `event.py` (予定の展開) と `vercal.py` (日付の割り付け・PDF 生成) のテストがある．  
`tests/` holds tests for `event.py` (schedule expansion) and `vercal.py` (date layout and PDF creation).

## License ライセンス

This repository is licensed under the MIT License (see `LICENSE.md`).  
このリポジトリのコードは MIT License です (`LICENSE.md` を参照)．

The bundled font `HackGen35Console-Regular.ttf` (白源/HackGen) is **not** covered by the MIT License.  
同梱しているフォント `HackGen35Console-Regular.ttf` (白源/HackGen) は MIT License の対象外です．

- Font: 白源 (HackGen) <https://github.com/yuru7/HackGen>
- Copyright (c) 2019, Yuko OTAWARA. with Reserved Font Name "白源", "HackGen"
- License: SIL Open Font License, Version 1.1 (see `LICENSE_HackGen.txt`)  
  ライセンス: SIL Open Font License Version 1.1 (全文は `LICENSE_HackGen.txt`)

The font is redistributed unmodified. When you redistribute this repository, keep `LICENSE_HackGen.txt` together with the font file.  
フォントは無改変で再配布している．このリポジトリを再配布するときは，フォントと `LICENSE_HackGen.txt` を必ず一緒にする．

## Citation 引用

松村 俊和 (2025) varcal: 縦型週間カレンダー作成ツール．<https://github.com/matutosi/vercal> .

Toshikazu Matsumura (2025) vercal: Tool for creating weekly vertical calender. <https://github.com/matutosi/vercal> .
