import os
import re
import requests
from bs4 import BeautifulSoup
import openpyxl
from icalendar import Calendar, Event
from datetime import datetime, timedelta, date, time
import pytz

URL = "https://www.ur.edu.pl/pl/collegium-medicum-2/collegium-medicum/jednostki/wydzial-medyczny/student/lekarski/rozklady-zajec"
TZ = pytz.timezone("Europe/Warsaw")

def parse_date_or_day(text, base_date):
    """Wyciąga datę z tekstu (np. 02.12.2026 lub nazwa dnia tygodnia)."""
    m = re.search(r'(\d{1,2})\.(\d{1,2})(?:\.(\d{2,4}))?', text)
    if m:
        day, month = int(m.group(1)), int(m.group(2))
        year = int(m.group(3)) if m.group(3) else base_date.year
        if year < 100:
            year += 2000
        return date(year, month, day)
    
    days = ["poniedziałek", "wtorek", "środa", "czwartek", "piątek", "sobota", "niedziela"]
    text_lower = text.lower()
    for idx, d in enumerate(days):
        if d in text_lower:
            monday = base_date - timedelta(days=base_date.weekday())
            return monday + timedelta(days=idx)
    return None

def parse_time_range(text):
    """Wyciąga przedział godzinowy (np. 09:00 - 10:30)."""
    m = re.search(r'(\d{1,2})[:\.](\d{2})\s*[-–—]\s*(\d{1,2})[:\.](\d{2})', text)
    if m:
        sh, sm, eh, em = map(int, m.groups())
        return time(sh, sm), time(eh, em)
    return None, None

def fetch_and_parse():
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'}
    print("Łączenie ze stroną UR...")
    res = requests.get(URL, headers=headers, timeout=15)
    if res.status_code != 200:
        print(f"Błąd połączenia: {res.status_code}")
        return

    soup = BeautifulSoup(res.text, 'html.parser')
    file_url = None
    for link in soup.find_all('a', href=True):
        text = link.get_text()
        href = link['href']
        if "II rok" in text or "II_rok" in href or "2 rok" in text:
            file_url = href if href.startswith("http") else f"https://www.ur.edu.pl{href}"
            break

    if not file_url:
        print("Nie odnaleziono pliku planu na stronie UR.")
        return

    file_res = requests.get(file_url, headers=headers, timeout=30)
    filename = "plan_ii_rok.xlsx" if ".xlsx" in file_url.lower() else "plan_ii_rok.pdf"
    with open(filename, "wb") as f:
        f.write(file_res.content)

    cal = Calendar()
    cal.add('prodid', '-//Plan Zajec UR C6//ur.edu.pl//')
    cal.add('version', '2.0')
    cal.add('x-wr-calname', 'Studia')
    cal.add('x-wr-timezone', 'Europe/Warsaw')

    if filename.endswith(".xlsx"):
        wb = openpyxl.load_workbook(filename, data_only=True)
        sheet = wb.active

        # Rozwijanie scalonych komórek (Unmerge)
        merged_ranges = list(sheet.merged_cells.ranges)
        for merged_range in merged_ranges:
            min_col, min_row, max_col, max_row = merged_range.bounds
            top_left = sheet.cell(row=min_row, column=min_col).value
            sheet.unmerge_cells(start_row=min_row, start_column=min_col, end_row=max_row, end_column=max_col)
            for r in range(min_row, max_row + 1):
                for c in range(min_col, max_col + 1):
                    sheet.cell(row=r, column=c).value = top_left

        today = date.today()
        current_date = today

        for row_idx in range(1, sheet.max_row + 1):
            row_vals = [sheet.cell(row=row_idx, column=c).value for c in range(1, sheet.max_column + 1)]
            row_str = " ".join([str(v) for v in row_vals if v is not None])

            parsed_d = parse_date_or_day(row_str, today)
            if parsed_d:
                current_date = parsed_d

            is_c6 = "C6" in row_str or "gr 6" in row_str or "gr. 6" in row_str
            is_s3 = "S3" in row_str or "gr 3" in row_str
            is_w1 = "W1" in row_str
            is_wielokulturowosc = "wielokulturowość" in row_str.lower()
            is_lasers = "lasers" in row_str.lower()

            if is_c6 or is_s3 or is_w1 or is_wielokulturowosc or is_lasers:
                start_t, end_t = parse_time_range(row_str)
                if not start_t:
                    start_t, end_t = time(8, 0), time(9, 30)

                subject = ""
                location = ""
                instructor = ""
                event_type = "Ćwiczenia" if is_c6 else ("Seminarium" if is_s3 else ("Wykład" if is_w1 else "Fakultet"))

                for v in row_vals:
                    if not v:
                        continue
                    v_str = str(v).strip()
                    v_lower = v_str.lower()

                    # Odrzucamy dni tygodnia i proste znaczniki grup jako nazwy przedmiotu
                    if not subject and not parse_time_range(v_str):
                        if not any(k in v_lower for k in ["c6", "s3", "w1", "poniedziałek", "wtorek", "środa", "czwartek", "piątek", "sobota", "niedziela"]):
                            subject = v_str

                    if any(loc_k in v_lower for loc_k in ["budynek", "aula", "sala", "s."]):
                        location = v_str

                    if any(title in v_lower for title in ["prof.", "dr ", "mgr "]):
                        instructor = v_str

                if is_wielokulturowosc:
                    subject = "Wielokulturowość w medycynie i prawa człowieka"
                    event_type = "Fakultet [A]"
                elif is_lasers:
                    subject = "Lasers in Medicine"
                    event_type = "Fakultet [A+W]"

                if subject:
                    event = Event()
                    event.add('summary', subject) # Tytuł: sama nazwa przedmiotu

                    if location:
                        event.add('location', location) # Pole Lokalizacja

                    # Budowanie opisu: Typ | Sala | Prowadzący
                    desc_parts = []
                    if event_type:
                        desc_parts.append(event_type)
                    if location:
                        desc_parts.append(location)
                    if instructor:
                        desc_parts.append(instructor)

                    event.add('description', " | ".join(desc_parts))

                    dt_start = TZ.localize(datetime.combine(current_date, start_t))
                    dt_end = TZ.localize(datetime.combine(current_date, end_t))

                    event.add('dtstart', dt_start)
                    event.add('dtend', dt_end)
                    cal.add_component(event)

    with open('plan_c6.ics', 'wb') as f:
        f.write(cal.to_ical())
    print("Wygenerowano odświeżony plik plan_c6.ics")

if __name__ == "__main__":
    fetch_and_parse()
