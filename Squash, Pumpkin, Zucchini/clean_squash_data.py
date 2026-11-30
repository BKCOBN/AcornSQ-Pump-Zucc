# cleans the temp + soil data + organizes chart data
import statistics
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

PROJECT_ROOT = Path(__file__).resolve().parent.parent  # folder w/ the YYYY-MM logger folders + German-Solar

START_DATE = date(2026, 6, 15)  # planting
END_DATE = date(2026, 11, 6)    # final harvest, also the last MET day
MIN_DAY_HOURS = 22  # a day needs readings in 22 of its 24 hrs to get averaged
TEMP_MIN_C = -10.0  # anything outside -10 to 55 gets blanked
TEMP_MAX_C = 55.0   # this is what gets rid of CH7 after it died 9/25
PEAK_HOURS = [11, 12, 13, 14, 15]  # 11:00-16:00
CROPS = ['zucchini', 'pumpkin', 'acorn']

# key -> (name, field index after the timestamp)
TEMP_CHANNELS = {
    'control': ("Control", 3),
    'zucchini': ("Zucchini AV", 6),
    'pumpkin': ("Pumpkin AV", 7),
    'acorn': ("Acorn Squash AV", 9),
}
# key -> (name, VWC index), 
# AN3 sits between acorn squash + pumpkin so it covers both
SOIL_PROBES = {
    'control': ("Control (AN0)", 13),
    'zucchini': ("Zucchini AV (AN2)", 21),
    'acorn': ("Acorn Squash / Pumpkin AV (AN3)", 25),
}

# average of a list
def avg(values):
    # mean of whatever isn't none, none = nothing left
    good_values = []
    for v in values:
        if v is not None:
            good_values.append(v)
    if len(good_values) == 0:
        return None
    return sum(good_values) / len(good_values)

# standard deviation of a list
def stdev(values):
    # sample SD (ddof=1), needs at least 2 readings
    good_values = []
    for v in values:
        if v is not None:
            good_values.append(v)
    if len(good_values) < 2:
        return None
    return statistics.stdev(good_values)

# text to number
def to_number(text):
    # logger field -> float, 'nan' or junk -> None
    if text.lower() == 'nan':
        return None
    try:
        return float(text)
    except ValueError:
        return None


# text to a temp reading
def clean_temp(text):
    # same as to_number but also blanks temps out of range
    value = to_number(text)
    if value is None:
        return None
    if value < TEMP_MIN_C or value > TEMP_MAX_C:
        return None
    return value

# reads one logger line
def parse_line(line):
    # turns one logger line into a dict, or None for header/banner/short lines
    parts = line.split()
    if len(parts) < 29:  # 2 for the timestamp + 27 data fields
        return None
    if parts[2] == 'Date':  # the column header line
        return None
    try:
        timestamp = datetime.strptime(parts[0] + " " + parts[1], '%Y-%m-%d %H:%M:%S')
    except ValueError:
        return None
    fields = parts[2:]  # everything after the timestamp
    row = {'ts': timestamp, 'temps': {}, 'vwc': {}}
    for key in TEMP_CHANNELS:
        row['temps'][key] = clean_temp(fields[TEMP_CHANNELS[key][1]])
    for key in SOIL_PROBES:
        row['vwc'][key] = to_number(fields[SOIL_PROBES[key][1]])
    return row


# loads all the logger data
def load_rows():
    # reads every logger file month by month, keeps the rows inside the season
    month_folders = []
    for path in PROJECT_ROOT.iterdir():
        if path.is_dir() and path.name.startswith('2026-'):
            month_folders.append(path)
    month_folders.sort()

    rows = []
    for folder in month_folders:
        for file_path in sorted(folder.glob('RDL_*_USB0.txt')):
            with open(file_path, encoding='utf-8', errors='replace') as f:
                for line in f:
                    row = parse_line(line)
                    if row is None:
                        continue
                    if row['ts'].date() < START_DATE or row['ts'].date() > END_DATE:
                        continue
                    rows.append(row)
    return rows  # don't sort these, 11/01 DST repeats the 1am hour


# loads all the MET data
def load_met():
    # (time, air temp) pairs from the MET csvs, sorted by time
    month_folders = []
    for path in (PROJECT_ROOT / "German-Solar").iterdir():
        if path.is_dir() and path.name.endswith('-German-Solar'):
            month_folders.append(path)
    month_folders.sort()

    readings = {}
    for folder in month_folders:
        for file_path in sorted(folder.glob('*.csv')):
            with open(file_path, encoding='utf-8-sig', errors='replace') as f:
                for line in f:
                    parts = line.strip().split(';')  # lines look like 2026/07/01 00:00:00;23.4
                    if len(parts) != 2:
                        continue
                    try:
                        timestamp = datetime.strptime(parts[0], '%Y/%m/%d %H:%M:%S')
                        temp = float(parts[1].replace(',', '.'))  # comma decimal
                    except ValueError:
                        continue
                    if timestamp.date() < START_DATE or timestamp.date() > END_DATE:
                        continue
                    if timestamp not in readings:  # repeat time keeps the first one, only the 11/01 DST hour
                        readings[timestamp] = temp
    return sorted(readings.items())


# mean + SD for each day
def daily_stats(timestamps, values, peak_only=False):
    # {date: (mean, sd)} for each day that has enough hours of data
    # normal days need 22 of 24 hrs, peak_only uses just 11-16 and needs all 5
    values_by_day = {}
    hours_by_day = {}
    for i in range(len(timestamps)):
        t = timestamps[i]
        v = values[i]
        if v is None:
            continue
        if peak_only and t.hour not in PEAK_HOURS:
            continue
        day = t.date()
        if day not in values_by_day:
            values_by_day[day] = []
            hours_by_day[day] = []
        values_by_day[day].append(v)
        if t.hour not in hours_by_day[day]:
            hours_by_day[day].append(t.hour)

    if peak_only:
        hours_needed = len(PEAK_HOURS)
    else:
        hours_needed = MIN_DAY_HOURS

    stats = {}
    for day in values_by_day:
        if len(hours_by_day[day]) >= hours_needed:
            stats[day] = (avg(values_by_day[day]), stdev(values_by_day[day]))
    return stats

# looks up one day's mean or SD
def get_stat(stats, day, which):
    # which=0 mean, which=1 SD, none if the day got dropped
    if day in stats:
        return stats[day][which]
    return None

# makes the cleaned 1-min data sheet
def write_cleaned_sheet(wb, rows, met):
    ws = wb.create_sheet("Cleaned 1-min Data")

    # each logger row gets the MET reading from the same minute
    met_by_time = {}
    for t, v in met:
        met_by_time[t] = v

    headers = ["Date/Time"]
    for key in TEMP_CHANNELS:
        headers.append(TEMP_CHANNELS[key][0] + " °C")
    headers.append("MET Ambient °C")
    for key in SOIL_PROBES:
        headers.append(SOIL_PROBES[key][0] + " VWC")
    ws.append(headers)

    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.freeze_panes = "B2"
    ws.column_dimensions['A'].width = 18

    for row in rows:
        line = [row['ts']]
        for key in TEMP_CHANNELS:
            line.append(row['temps'][key])
        line.append(met_by_time.get(row['ts'].replace(second=0)))
        for key in SOIL_PROBES:
            line.append(row['vwc'][key])
        ws.append(line)

    # show the full date + time in column A
    for row_number in range(2, ws.max_row + 1):
        ws.cell(row=row_number, column=1).number_format = 'mm-dd-yy hh:mm:ss'


# avg temp for each hour of the day
def hourly_profile(timestamps, values, days):
    # avg for each hour 0-23, only on the given days
    values_by_hour = {}
    for hour in range(24):
        values_by_hour[hour] = []
    for i in range(len(timestamps)):
        if values[i] is not None and timestamps[i].date() in days:
            values_by_hour[timestamps[i].hour].append(values[i])

    profile = {}
    for hour in range(24):
        profile[hour] = avg(values_by_hour[hour])
    return profile


# puts one table on a sheet
def write_table(ws, start_row, title, headers, rows, date_col=False):
    # writes a titled table, returns (header_row, first_row, last_row, next_free_row)
    ws.cell(start_row, 1, title).font = Font(bold=True, size=12)

    header_row = start_row + 1
    for col in range(len(headers)):
        ws.cell(header_row, col + 1, headers[col]).font = Font(bold=True)

    row_number = header_row + 1
    for row in rows:
        for col in range(len(row)):
            ws.cell(row_number, col + 1, row[col])
        if date_col:
            ws.cell(row_number, 1).number_format = 'mm-dd-yy'
        row_number += 1

    first_row = header_row + 1
    last_row = header_row + len(rows)
    next_free_row = last_row + 3  # leave two blank rows between tables
    return header_row, first_row, last_row, next_free_row


# makes the temp data sheet
def write_chart_data_sheet(wb, rows, met):
    # pull each column out of the rows
    timestamps = []
    for row in rows:
        timestamps.append(row['ts'])

    temps = {}
    for key in TEMP_CHANNELS:
        temps[key] = []
        for row in rows:
            temps[key].append(row['temps'][key])

    met_times = []
    met_values = []
    for t, v in met:
        met_times.append(t)
        met_values.append(v)

    # daily stats, full 24h days + the 11-16 peak window
    temp_daily = {}
    temp_peak = {}
    for key in TEMP_CHANNELS:
        temp_daily[key] = daily_stats(timestamps, temps[key])
        temp_peak[key] = daily_stats(timestamps, temps[key], peak_only=True)

    vwc_daily = {}
    for key in SOIL_PROBES:
        vwc_values = []
        for row in rows:
            vwc_values.append(row['vwc'][key])
        vwc_daily[key] = daily_stats(timestamps, vwc_values)

    met_peak = daily_stats(met_times, met_values, peak_only=True)

    # last full day for each crop sensor (acorn squash stops 9/24)
    crop_last_day = {}
    for key in CROPS:
        crop_last_day[key] = max(temp_daily[key])

    all_days = []
    day = START_DATE
    while day <= END_DATE:
        all_days.append(day)
        day = day + timedelta(days=1)

    ws = wb.create_sheet("Temp Chart Data")
    ws.column_dimensions['A'].width = 18
    tables = {}  # where each table landed, so the charts can find it
    next_row = 1

    # peak-hour season avg, control vs each crop, only days where both are complete
    pair_rows = []
    for key in CROPS:
        both_days = []
        for day in temp_peak[key]:
            if day in temp_peak['control']:
                both_days.append(day)
        control_values = []
        crop_values = []
        for i in range(len(timestamps)):
            t = timestamps[i]
            if t.date() not in both_days or t.hour not in PEAK_HOURS:
                continue
            if temps['control'][i] is not None:
                control_values.append(temps['control'][i])
            if temps[key][i] is not None:
                crop_values.append(temps[key][i])
        crop_name = TEMP_CHANNELS[key][0].replace(" AV", "")
        pair_rows.append([crop_name, avg(control_values), avg(crop_values), stdev(control_values), stdev(crop_values), len(both_days)])

    header_row, first_row, last_row, next_row = write_table(
        ws, next_row, "SEASON AVERAGE TEMPERATURE, PEAK HOURS 11:00-16:00 (paired days)",
        ["Crop", "Control", "AV", "Control Std", "AV Std", "Days"], pair_rows)
    tables['pair'] = (header_row, first_row, last_row)

    # hour by hour avg profile, only days where all 4 temp channels are complete
    common_days = []
    for day in temp_daily['control']:
        complete = True
        for key in TEMP_CHANNELS:
            if day not in temp_daily[key]:
                complete = False
        if complete:
            common_days.append(day)

    profiles = []
    for key in TEMP_CHANNELS:
        profiles.append(hourly_profile(timestamps, temps[key], common_days))
    profiles.append(hourly_profile(met_times, met_values, common_days))

    headers = ["Hour"]
    for key in TEMP_CHANNELS:
        headers.append(TEMP_CHANNELS[key][0])
    headers.append("MET Ambient")

    profile_rows = []
    for hour in range(24):
        line = [str(hour).zfill(2) + ":00"]
        for profile in profiles:
            line.append(profile[hour])
        profile_rows.append(line)

    first_day = min(common_days)
    last_day = max(common_days)
    title = "AVERAGE DIURNAL PROFILE (" + str(len(common_days)) + " days, " + first_day.strftime('%m/%d') + "-" + last_day.strftime('%m/%d') + ")"
    header_row, first_row, last_row, next_row = write_table(ws, next_row, title, headers, profile_rows)
    tables['profile'] = (header_row, first_row, last_row, first_day, last_day, len(common_days))

    # peak-hour daily mean + SD for every day, plus MET
    headers = ["Date"]
    for key in TEMP_CHANNELS:
        headers.append(TEMP_CHANNELS[key][0])
    for key in TEMP_CHANNELS:
        headers.append(TEMP_CHANNELS[key][0] + " Std")
    headers.append("MET Ambient")

    season_rows = []
    for day in all_days:
        line = [day]
        for key in TEMP_CHANNELS:
            line.append(get_stat(temp_peak[key], day, 0))
        for key in TEMP_CHANNELS:
            line.append(get_stat(temp_peak[key], day, 1))
        line.append(get_stat(met_peak, day, 0))
        season_rows.append(line)

    header_row, first_row, last_row, next_row = write_table(
        ws, next_row, "FULL-SEASON DAILY MEAN TEMPERATURE, PEAK HOURS 11:00-16:00",
        headers, season_rows, date_col=True)
    tables['full_season'] = (header_row, first_row, last_row)

    # control minus each crop, positive = AV cooler. one table for 24h, one for peak
    for table_key, stats, label in [['delta', temp_daily, "DAILY MEAN 24 h"],
                                    ['delta_peak', temp_peak, "PEAK HOURS 11:00-16:00"]]:
        headers = ["Date"]
        for key in CROPS:
            headers.append(TEMP_CHANNELS[key][0])
        headers.append("Zero")

        diff_rows = []
        for day in all_days:
            line = [day]
            for key in CROPS:
                if day in stats['control'] and day in stats[key]:
                    line.append(stats['control'][day][0] - stats[key][day][0])
                else:
                    line.append(None)
            line.append(0)  # flat zero line for the charts
            diff_rows.append(line)

        header_row, first_row, last_row, next_row = write_table(
            ws, next_row, "TEMPERATURE DIFFERENCE (Control - AV), " + label,
            headers, diff_rows, date_col=True)
        tables[table_key] = (header_row, first_row, last_row)

    # soil VWC, daily mean and SD
    headers = ["Date"]
    for key in SOIL_PROBES:
        headers.append(SOIL_PROBES[key][0])
    for key in SOIL_PROBES:
        headers.append(SOIL_PROBES[key][0] + " Std")

    soil_rows = []
    for day in all_days:
        line = [day]
        for key in SOIL_PROBES:
            line.append(get_stat(vwc_daily[key], day, 0))
        for key in SOIL_PROBES:
            line.append(get_stat(vwc_daily[key], day, 1))
        soil_rows.append(line)

    header_row, first_row, last_row, next_row = write_table(
        ws, next_row, "SOIL MOISTURE (VWC) DAILY MEAN", headers, soil_rows, date_col=True)
    tables['vwc'] = (header_row, first_row, last_row)

    return ws, tables, crop_last_day


# saves the cleaned data excel
def main():
    wb = Workbook()
    wb.remove(wb.active)  # drop the empty default sheet
    rows = load_rows()
    met = load_met()
    write_chart_data_sheet(wb, rows, met)
    write_cleaned_sheet(wb, rows, met)
    out_path = Path(__file__).resolve().parent / "Acorn Squash, Pumpkin, Zucchini - Cleaned Data.xlsx"
    wb.save(out_path)
    print("Saved " + str(out_path))


if __name__ == "__main__":
    main()
