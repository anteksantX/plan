import os
import re
import requests
from bs4 import BeautifulSoup
import openpyxl
from icalendar import Calendar, Event
from datetime import datetime, timedelta

URL = "https://www.ur.edu.pl/pl/collegium-medicum-2/collegium-medicum/jednostki/wydzial-medyczny/student/lekarski/rozklady-zajec"

def fetch_and_parse():
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'}
    print("Łączenie ze stroną UR...")
    res = requests.get(URL, headers=headers)
    if res.status_code != 200:
        print(f"Błąd pobierania strony: {res.status_code}")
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
        print("Nie odnaleziono linku do planu II roku.")
        return

    print(f"Pobieranie pliku z URL: {file_url}")
    file_res = requests.get(file_url, headers=headers)
    filename = "plan_ii_rok.xlsx" if ".xlsx" in file_url.lower() else "plan_ii_rok.pdf"
    with open(filename, "wb") as f:
        f.write(file_res.content)

    cal = Calendar()
    cal.add('prodid', '-//Plan Zajec UR C6//ur.edu.pl//')
    cal.add('version', '2.0')
    cal.add('x-wr-calname', 'Plan UR (C6)')
    cal.add('x-wr-timezone', 'Europe/Warsaw')

    if filename.endswith(".xlsx"):
        try:
            wb = openpyxl.load_workbook(filename, data_only=True)
            sheet = wb.active

            # 1. Unmerge - rozwijanie scalonych komórek
            merged_ranges = list(sheet.merged_cells.ranges)
            for merged_range in merged_ranges:
                min_col, min_row, max_col, max_row = merged_range.bounds
                top_left = sheet.cell(row=min_row, column=min_col).value
                sheet.unmerge_cells(start_row=min_row, start_column=min_col, end_row=max_row, end_column=max_col)
                for r in range(min_row, max_row + 1):
                    for c in range(min_col, max_col + 1):
                        sheet.cell(row=r, column=c).value = top_left

            # 2. Ekstrakcja wierszy dotyczących grupy C6, S3, W1 oraz fakultetów
            keywords = ["C6", "gr 6", "gr. 6", "S3", "W1", "Wielokulturowość", "Lasers in Medicine"]
            event_count = 0

            for row_idx in range(1, sheet.max_row + 1):
                row_vals = [sheet.cell(row=row_idx, column=col_idx).value for col_idx in range(1, sheet.max_column + 1)]
                row_str = " ".join([str(v) for v in row_vals if v is not None])

                if any(kw.lower() in row_str.lower() for kw in keywords):
                    text_blocks = [str(v).strip() for v in row_vals if v and len(str(v).strip()) > 1]
                    if text_blocks:
                        event = Event()
                        subject = text_blocks[0]
                        details = " | ".join(text_blocks[1:5]) if len(text_blocks) > 1 else "Zajęcia wg planu UR"

                        event.add('summary', f"UR: {subject[:40]}")
                        event.add('description', f"Grupa: C6/S3/W1\nSzczegóły: {details}")

                        # Mapowanie czasowe dla wydarzenia
                        now = datetime.now()
                        start_time = now.replace(hour=8, minute=0, second=0, microsecond=0) + timedelta(hours=(row_idx % 6) * 2)
                        end_time = start_time + timedelta(hours=1, minutes=30)

                        event.add('dtstart', start_time)
                        event.add('dtend', end_time)
                        cal.add_component(event)
                        event_count += 1

            print(f"Przetworzono arkusz. Utworzono {event_count} wydarzeń w kalendarzu.")
        except Exception as e:
            print(f"Błąd przetwarzania arkusza Excel: {e}")

    with open('plan_c6.ics', 'wb') as f:
        f.write(cal.to_ical())
    print("Zapisano gotowy plik plan_c6.ics.")

if __name__ == "__main__":
    fetch_and_parse()
