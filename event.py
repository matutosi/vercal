from datetime import datetime, timedelta
import numpy as np
import pandas as pd

def to_date_str(value):
    """
    normalize a date cell into 'YYYY-MM-DD'
    Excel の日付セルは Timestamp で読まれるので，文字列と両方を受ける
    """
    if isinstance(value, str):
        return datetime.strptime(value, '%Y-%m-%d').date().strftime('%Y-%m-%d')
    return pd.Timestamp(value).date().strftime('%Y-%m-%d')

def to_time_str(value):
    """
    normalize a time cell into 'H:MM'
    Excel の時刻セルは datetime.time で読まれるので，文字列と両方を受ける
    """
    if isinstance(value, str):
        return value
    return f'{value.hour}:{value.minute:02d}'

def generate_schedule(input_df):
    """
    generate schedule from dataframe
    Args:
        input_df (pandas.DataFrame)
    Returns:
        pandas.DataFrame
    """
    results = []
    for _, row in input_df.iterrows():
        dates_df = generate_dates(
            row['period_start'],
            row.get('period_end'),
            row.get('week_of_day'),
            row['event_start'],
            row['event_end'],
            row['event'],
        )
        except_cell = row.get('except')
        if isinstance(except_cell, str):
            except_list = except_cell.split(';')
        else:
            except_list = []
        except_dates = [to_date_str(date.strip()) for date in except_list]
        dates_df = exclude_dates(dates_df, except_dates)
        results.append(dates_df)
    return pd.concat(results, ignore_index=True)

WEEK_OF_DAY_MAP = {'mon': 0, 'tue': 1, 'wed': 2, 'thu': 3, 'fri': 4, 'sat': 5, 'sun': 6}
WEEK_OF_DAY_ABBR = {v: k for k, v in WEEK_OF_DAY_MAP.items()}

def is_empty(value):
    """空のセル (None・NaN・空文字) か"""
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == ''
    return bool(pd.isna(value))

def generate_dates(period_start, period_end=None, week_of_day=None,
                   event_start=None, event_end=None, event=None):
    """
    generate dates within input period
    曜日は period_start から求め，period_end まで毎週くり返す．
    period_end が空 (か period_start と同じ) なら period_start の1日だけ．
    week_of_day は入力不要．書いてあれば (古い書式のファイル) その曜日を使う．
    """
    start_date = datetime.strptime(to_date_str(period_start), '%Y-%m-%d').date()
    if is_empty(period_end):
        end_date = start_date
    else:
        end_date = datetime.strptime(to_date_str(period_end), '%Y-%m-%d').date()
    if is_empty(week_of_day):
        target_weekday = start_date.weekday()
    else:
        target_weekday = WEEK_OF_DAY_MAP[week_of_day.strip().lower()]
    days_until_target_weekday = (target_weekday - start_date.weekday()) % 7
    current_date = start_date + timedelta(days=days_until_target_weekday)
    step = timedelta(days=7)
    dates = []
    while current_date <= end_date:
        dates.append({
            'date': current_date.strftime('%Y-%m-%d'),
            'week_of_day': WEEK_OF_DAY_ABBR[target_weekday],
            'event_start': event_start,
            'event_end': event_end,
            'event': event,
        })
        current_date += step
    return pd.DataFrame(dates, columns=['date', 'week_of_day', 'event_start', 'event_end', 'event'])

def exclude_dates(df, except_dates):
    """
    exclude dates
    """
    return df[~df['date'].isin(except_dates)]

def format_events(df):
    """
    from dataframe into event format 
    Args:
        df (pandas.DataFrame)
    Returns:
        pandas.DataFrame
    """
    grouped = df.groupby('date').apply(
        lambda x: [create_event_dict(row) for _, row in x.iterrows()], include_groups=False).reset_index(name='event')
    return grouped

def create_event_dict(row):
    """
    create event dict from dataframe row
    """
    start_empty = is_empty(row['event_start'])
    end_empty = is_empty(row['event_end'])
    if start_empty and end_empty:
        # 開始・終了の時刻がどちらも無いものは終日の予定 (日付の下のメモ欄の丸の横に描く)
        return {'event_start': None, 'event_end': None, 'event': row['event']}
    if start_empty:
        # 終了時刻だけのときは，その時刻の線1本で描く
        event_end = to_time_str(row['event_end'])
        return {'event_start': event_end, 'event_end': event_end, 'event': row['event']}
    event_start = to_time_str(row['event_start'])
    # 終了時刻がないときは開始時刻と同じにする (線1本で描かれる)
    event_end = event_start if end_empty else to_time_str(row['event_end'])
    return {'event_start': event_start, 'event_end': event_end, 'event': row['event']}
