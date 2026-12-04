import argparse
import os
import calendar
from datetime import datetime
import pandas as pd

from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A5
from reportlab.lib.units import mm

# 同梱のフォント (このファイルと同じディレクトリに置く)
DEFAULT_FONT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'HackGen35Console-Regular.ttf')

# 描画の比率 (1日の欄の幅に対する割合)
TEN_MINUTE_X_RATIO = 0.12      # 10分丸の x 位置
EVENT_BOX_LEFT_RATIO = 0.12    # 予定の枠の左端
EVENT_BOX_WIDTH_RATIO = 0.83   # 予定の枠の幅
EVENT_TEXT_LEFT_RATIO = 0.13   # 予定名の左端
EVENT_TEXT_WIDTH_RATIO = 0.80  # 予定名の折り返し幅
ALL_DAY_TEXT_LEFT_RATIO = 1.1  # 終日の予定の左端 (メモ欄の丸の間隔に対する割合)
ALL_DAY_TEXT_BASELINE_RATIO = 0.35  # 丸の中心から終日の予定の文字のベースラインまで (字の大きさに対する割合)

# --- データ作成系関数 ---
def create_year_df(year, 
                   start_april=True, starts_with_mon=True, adjust_left=True):
    df_year = create_year(year, start_april=start_april)
    df_year = add_position(df_year, starts_with_mon=starts_with_mon, adjust_left=adjust_left)
    df_year = add_page(df_year)
    df_year = add_draw_year_month(df_year)
    return df_year

def create_year(year, start_april=True):
    if not start_april:
        return generate_dates(year)
    cal_this_yr = generate_dates(year).query('month > 3')
    cal_next_yr = generate_dates(year + 1).query('month < 4')
    return pd.concat([cal_this_yr, cal_next_yr])

def generate_dates(year):
    data = []
    for month in range(1, 13):
        for day in range(1, calendar.monthrange(year, month)[1] + 1):
            weekday_num = calendar.weekday(year, month, day)
            weekday_abbr = calendar.day_abbr[weekday_num].lower()
            data.append([year, month, day, weekday_abbr])
    return pd.DataFrame(data, columns=['year', 'month', 'day', 'weekday'])

def add_page(df, base_col='position', page_col='page'):
    # 位置が前の行より戻ったところが次のページの先頭
    new_page = df[base_col] < df[base_col].shift()
    df[page_col] = new_page.cumsum() + 1
    return df

def add_position(df, starts_with_mon=True, adjust_left=True):
    wday_order = ['mon', 'tue', 'wed', 'thu', 'fri', 'sat', 'sun'] if starts_with_mon else ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat']
    pos_map = [0, 1, 2, 3, 0, 1, 2] if adjust_left else [1, 2, 3, 0, 1, 2, 3]
    wday = pd.DataFrame({'weekday': wday_order, 'position': pos_map})
    return df.merge(wday, how='left')

def add_draw_year_month(df):
    # 月の初日と，各ページの先頭に年月を書く
    first_of_month = df['day'] == 1
    first_of_page = df['position'] < df['position'].shift()
    df['draw_year_month'] = first_of_month | first_of_page
    return df

# --- 描画系補助関数 ---
def string2float(time_str):
    hours, minutes = map(int, time_str.split(':'))
    return hours + minutes / 60.0

def use_font(font_path):
    return os.path.splitext(os.path.basename(font_path))[0]

def wrap_text(text, font_name, font_size, max_width, max_lines=None):
    """
    枠の幅に収まるように，1文字ずつ詰めて折り返す (和文は単語で切れないため)
    max_lines を超える分は最終行を '...' で打ち切る
    """
    text = str(text)
    lines = []
    line = ''
    for char in text:
        if line and pdfmetrics.stringWidth(line + char, font_name, font_size) > max_width:
            lines.append(line)
            line = char
        else:
            line += char
    if line:
        lines.append(line)
    if not lines:
        return ['']
    if max_lines is not None and len(lines) > max_lines:
        lines = lines[:max_lines]
        last = lines[-1]
        while last and pdfmetrics.stringWidth(last + '...', font_name, font_size) > max_width:
            last = last[:-1]
        lines[-1] = last + '...'
    return lines

# --- セクション描画関数 ---
def date_section(c, left, top, year, month, day, wday, 
                 h_year_month, h_wday_day, draw_year_month=True):
    if draw_year_month:
        c.drawString(left, top - c._fontsize, f'{year}-{month.zfill(2)}')
    c.drawString(left, top - h_wday_day - c._fontsize, f'{day.zfill(2)} {wday}')

def memo_section(c, left, right, top, h_year_month, h_wday_day, h_memo, circle_no=3):
    circle_distance = h_memo / circle_no
    top_memo = top - (h_year_month + h_wday_day) - circle_distance * 0.5 
    c.setDash([1, 0])
    c.setLineWidth(0.8)
    top_line = top - (h_year_month + h_wday_day)
    bottom_line = top - (h_year_month + h_wday_day + h_memo)
    c.line(left, top_line, right, top_line)
    c.line(left, bottom_line, right, bottom_line)
    for i in range(circle_no):
        c.circle(left + circle_distance * 0.5, top_memo - circle_distance * i, circle_distance / 3)

def ten_minute(c, left, right, top, h_hour, hour_start, hour_end):
    hours = hour_end - hour_start
    one_hour = h_hour / hours
    ten_minutes = one_hour / 6
    x = left - (left - right) * TEN_MINUTE_X_RATIO
    c.setDash([1, 0])
    c.setLineWidth(1)
    c.setStrokeColorRGB(0, 0.7, 0.3)
    for i in range((hours) * 6):
        y = top - ten_minutes * i
        circle_size = ((i % 2) + 1) * 0.5
        c.circle(x, y, circle_size)
    c.setStrokeColorRGB(0, 0, 0)

def hour_section(c, left, right, top_hour, h_hour, 
                 hour_start, hour_end, font_size_hour, draw_numbers=True):
    c.setDash([3, 2])
    c.setLineWidth(0.5)
    hours = hour_end - hour_start
    one_hour = h_hour / hours
    if draw_numbers:
        c.setFont(c._fontname, font_size_hour)
        for i in range(hours):
            c.drawString(left, top_hour - one_hour * i - font_size_hour, str(hour_start + i).zfill(2))
    for i in range(1, hours + 1):
        c.line(left, top_hour - one_hour * i, right, top_hour - one_hour * i)

def draw_schedule(c, schedule, event_start, event_end, 
                  hour_start, hour_end, top_hour, 
                  left, width, h_hour, font_size_hour):
    hours = hour_end - hour_start
    one_hour = h_hour / hours
    x = left
    y = top_hour - (string2float(event_start) - hour_start) * one_hour
    duration = - (string2float(event_end) - string2float(event_start)) * one_hour
    c.setDash([1, 0])
    c.setLineWidth(0.5)
    c.rect(x + width * EVENT_BOX_LEFT_RATIO, y, width * EVENT_BOX_WIDTH_RATIO, duration)
    c.setFont(c._fontname, font_size_hour)
    # 枠からはみ出さないように折り返す (枠の高さに収まる行数まで)
    max_lines = max(1, int(abs(duration) // font_size_hour))
    lines = wrap_text(schedule, c._fontname, font_size_hour, width * EVENT_TEXT_WIDTH_RATIO, max_lines)
    for i, line in enumerate(lines):
        c.drawString(x + width * EVENT_TEXT_LEFT_RATIO, y - font_size_hour * (i + 1), line)

def draw_all_day_event(c, schedule, left, right, top, h_year_month, h_wday_day, h_memo,
                       font_size_hour, line_no=0, circle_no=3):
    """時刻のない終日の予定を，メモ欄に描く"""
    circle_distance = h_memo / circle_no
    x = left + circle_distance * ALL_DAY_TEXT_LEFT_RATIO
    top_memo = top - (h_year_month + h_wday_day)
    c.setFont(c._fontname, font_size_hour)
    max_lines = max(1, circle_no - line_no)
    lines = wrap_text(schedule, c._fontname, font_size_hour, right - x, max_lines)
    for i, line in enumerate(lines):
        # 丸の中心の高さに文字の中央をそろえる (字面の高さを字の大きさの約 0.7 とみる)
        circle_y = top_memo - circle_distance * (line_no + i + 0.5)
        c.drawString(x, circle_y - font_size_hour * ALL_DAY_TEXT_BASELINE_RATIO, line)
    return line_no + len(lines)

# --- ブロック描画の統合 ---
def draw_common_skeleton(c, left, right, top, height, 
                         hour_start, hour_end, h_year_month, h_wday_day, h_memo):
    """日付あり・なし共通の骨組み（メモ欄の線と時間線）を描画"""
    top_hour = top - (h_year_month + h_wday_day + h_memo)
    h_hour = top_hour - (top - height)
    # メモセクションの描画（共通）
    memo_section(c, left, right, top, h_year_month, h_wday_day, h_memo)
    return top_hour, h_hour

def create_day(c, left, top, width, height, 
               font_name, font_size, year, month, day, wday, 
               hour_start=6, hour_end=24, h_year_month=5*mm, h_wday_day=5*mm, h_memo=15*mm,
               draw_year_month=True, df_event=pd.DataFrame()):
    """通常の日付ブロック（日付・10分丸・時間数字あり）"""
    offset = 1 * mm
    right = left + width - offset
    c.setFont(font_name, font_size)
    font_size_hour = font_size * 0.7
    # 共通の骨組み
    top_hour, h_hour = draw_common_skeleton(c, left, right, top, height, hour_start, hour_end, h_year_month, h_wday_day, h_memo)
    # 日付あり特有：10分間隔の丸を描画
    ten_minute(c, left, right, top_hour, h_hour, hour_start, hour_end)
    # 日付セクションと時間数字の描画
    date_section(c, left, top, year, month, day, wday, h_year_month, h_wday_day, draw_year_month)
    hour_section(c, left, right, top_hour, h_hour, hour_start, hour_end, font_size_hour, draw_numbers=True)
    # イベントの描画
    date_today = f"{int(year)}-{int(month):02d}-{int(day):02d}"
    events = df_event[df_event['date'] == date_today]
    if not events.empty:
        for _, event_row in events.iterrows():
            if isinstance(event_row['event'], list):
                line_no = 0
                for event in event_row['event']:
                    if event['event_start'] is None:
                        # 時刻のない予定はメモ欄へ
                        line_no = draw_all_day_event(c, event['event'], left, right, top,
                                                     h_year_month, h_wday_day, h_memo,
                                                     font_size_hour, line_no)
                    else:
                        draw_schedule(c, event['event'], event['event_start'], event['event_end'],
                                      hour_start, hour_end, top_hour, left, width, h_hour, font_size_hour)

def draw_empty_block(c, left, top, width, height, 
                     hour_start, hour_end, h_year_month=5*mm, h_wday_day=5*mm, h_memo=15*mm):
    """日付のない空ブロック（メモ欄の線と時間線のみ）"""
    offset = 1 * mm
    right = left + width - offset
    # 共通の骨組み
    top_hour, h_hour = draw_common_skeleton(c, left, right, top, height, hour_start, hour_end, h_year_month, h_wday_day, h_memo)
    # 10分丸は描かず、時間線のみ描画（数字なし）
    hour_section(c, left, right, top_hour, h_hour, hour_start, hour_end, font_size_hour=0, draw_numbers=False)

# --- メイン関数 ---
def calendar_weekly_vertical(year, start_april=True, starts_with_mon=True, adjust_left=True,
                             calendar_path=None, pagesize=A5, margin=5*mm, font_path=None, font_size=12,
                             hour_start=6, hour_end=24, df_event=None):
    if not calendar_path:
        calendar_path = f'{year}_calendar.pdf'
    if hour_end <= hour_start:
        raise ValueError(f'hour_end ({hour_end}) は hour_start ({hour_start}) より大きくする')
    if df_event is None or df_event.empty:
        # 予定がないときも 'date' 列を持たせる (create_day が参照するため)
        df_event = pd.DataFrame(columns=['date', 'event'])
    df_year = create_year_df(year, start_april=start_april, starts_with_mon=starts_with_mon, adjust_left=adjust_left)
    c = canvas.Canvas(calendar_path, pagesize=pagesize)
    width, height = pagesize
    w_day = (width - 2 * margin) / 4
    h_day = height - 2 * margin
    if font_path is None:
        font_path = DEFAULT_FONT_PATH
    font_name = use_font(font_path)
    pdfmetrics.registerFont(TTFont(font_name, font_path))
    pages = df_year['page'].unique()
    for p in pages:
        df_page = df_year[df_year['page'] == p]
        # 1. 予定がある日の描画
        for i in range(len(df_page)):
            row = df_page.iloc[i]
            left = margin + w_day * row['position']
            top = margin + h_day
            create_day(c, left, top, w_day, h_day, font_name, font_size,
                       year=str(row['year']), month=str(row['month']), day=str(row['day']), wday=row['weekday'],
                       hour_start=hour_start, hour_end=hour_end, draw_year_month=row['draw_year_month'],
                       df_event=df_event)
        # 2. 右端の空きブロック（メモ欄）の描画
        days_per_page = 4
        existing_positions = df_page['position'].tolist()
        for pos in range(days_per_page):
            if pos not in existing_positions:
                left = margin + w_day * pos
                top = margin + h_day
                draw_empty_block(c, left, top, w_day, h_day, hour_start, hour_end)
                
        c.showPage()
    c.save()
    return calendar_path

def main(argv=None):
    parser = argparse.ArgumentParser(description='週間の縦型カレンダーの PDF を作る')
    parser.add_argument('--year', type=int, default=datetime.now().year, help='年 (既定: 今年)')
    parser.add_argument('--schedule', default=None, help='繰り返しの予定のエクセル (省略すると予定なし)')
    parser.add_argument('--font', default=DEFAULT_FONT_PATH, help='フォントのパス')
    parser.add_argument('--hour-start', type=int, default=6, help='1日の開始時刻')
    parser.add_argument('--hour-end', type=int, default=22, help='1日の終了時刻')
    parser.add_argument('--out', default=None, help='出力する PDF のパス')
    parser.add_argument('--january-start', action='store_true', help='1月始まりにする (既定は4月始まり)')
    parser.add_argument('--starts-with-sun', action='store_true', help='日曜始まりにする (既定は月曜始まり)')
    parser.add_argument('--adjust-right', action='store_true', help='右寄せにする (既定は左寄せ)')
    parser.add_argument('--open', action='store_true', help='できた PDF を開く (Windows のみ)')
    args = parser.parse_args(argv)

    df_event = None
    if args.schedule:
        import event
        df_event = event.format_events(event.generate_schedule(pd.read_excel(args.schedule)))

    calendar_path = calendar_weekly_vertical(
        args.year,
        start_april     = not args.january_start,
        starts_with_mon = not args.starts_with_sun,
        adjust_left     = not args.adjust_right,
        calendar_path   = args.out,
        font_path       = args.font,
        hour_start      = args.hour_start,
        hour_end        = args.hour_end,
        df_event        = df_event)
    print(calendar_path)
    if args.open:
        os.startfile(calendar_path)  # Windows のみ
    return calendar_path

if __name__ == '__main__':
    main()
