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

def find_dates_in_text(text, default_year):
    """Wyszukuje wszystkie daty w tekście (np. 24.11, 01.12.2026, 24.11-28.11)."""
    found_dates = []
    # Dopasowanie dat DD.MM lub DD.MM.YYYY
    matches = re.finditer(r'(\d{1,2})[\.\/](\d{1,2})(?:[\.\/](\d{2,4}))?', str(text))
    for m in matches:
        day, month = int(m.group(1)), int(m.group(2))
        year = int(m.group(3)) if m.group(3) else default_year
        if year < 100:
            year += 2000
        try:
            found_dates.append(date(year, month, day))
        except ValueError:
            continue
    return found_dates

def parse_time_from_cell_or_col(text, col_idx, start_hour=7):
    """Wyciąga przedział czasowy z tekstu lub przelicza na podstawie 15-minutowych kolumn."""
    m = re.search(r'(\d{1,2})[:\.](\d{2})\s*[-–—]\s*(\d{1,2})[:\.](\d{2})', str(text))
    if m:
        sh, sm, eh, em = map(int, m.groups())
        return time(sh, sm), time(eh, em)
    
    # Przelicznik kolumnowy (zakładając 15-minutowe bloki w siatce)
    base_minutes = (col_idx - 3) * 15
    if base_minutes >= 0:
        start_m = (start_hour * 60) + base_minutes
        end_m = start_m + 90 # Domyślnie 1.5h
        return time(start_m // 60, start_m % 60), time(end_m // 60, end_m % 60)
    
    return time(8, 0), time(9, 30)

def fetch_and_parse_thorough():
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'}
    print("Łączenie ze stroną UR (bez limitu czasowego)...")
    
    # Bez agresywnych timeoutów - dajemy serwerowi czas na odpowiedź
    res = requests.get(URL, headers=headers, timeout=120)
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
        print("Nie odnaleziono pliku planu II roku.")
        return

    print(f"Pobieranie pełnego pliku: {file_url}")
    file_res = requests.get(file_url, headers=headers, timeout=300)
    filename = "plan_ii_rok.xlsx" if ".xlsx" in file_url.lower() else "plan_ii_rok.pdf"
    with open(filename, "wb") as f:
        f.write(file_res.content)

    cal = Calendar()
    cal.add('prodid', '-//Plan Zajec UR C6 Full//ur.edu.pl//')
    cal.add('version', '2.0')
    cal.add('x-wr-calname', 'Studia')
    cal.add('x-wr-timezone', 'Europe/Warsaw')

    if filename.endswith(".xlsx"):
        wb = openpyxl.load_workbook(filename, data_only=True)
        current_year = datetime.now().year

        # Skanowanie wszystkich arkuszy w pliku
        for sheetname in wb.sheetnames:
            sheet = wb[sheetname]
            print(f"Przetwarzanie arkusza: {sheetname}")

            # 1. Pełne i bezkompromisowe rozwijanie scalonych komórek
            merged_ranges = list(sheet.merged_cells.ranges)
            for merged_range in merged_ranges:
                min_col, min_row, max_col, max_row = merged_range.bounds
                top_left_value = sheet.cell(row=min_row, column=min_col).value
                sheet.unmerge_cells(start_row=min_row, start_column=min_col, end_row=max_row, end_column=max_col)
                for r in range(min_row, max_row + 1):
                    for c in range(min_col, max_col + 1):
                        sheet.cell(row=r, column=c).value = top_left_value

            # 2. Dogłębny skan macierzy
            active_dates = [date.today()]
            
            for row_idx in range(1, sheet.max_row + 1):
                row_cells = [sheet.cell(row=row_idx, column=c).value for c in range(1, sheet.max_column + 1)]
                row_str = " ".join([str(v) for v in row_cells if v is not None])

                # Wykrywanie nowej sekcji dat w nagłówkach
                found_d = find_dates_in_text(row_str, current_year)
                if found_d:
                    active_dates = found_d

                # Sprawdzanie przynależności do C6 / S3 / W1 lub Fakultetów
                is_c6 = "C6" in row_str or "gr 6" in row_str or "gr. 6" in row_str
                is_s3 = "S3" in row_str or "gr 3" in row_str
                is_w1 = "W1" in row_str
                is_wielokulturowosc = "wielokulturowość" in row_str.lower()
                is_lasers = "lasers" in row_str.lower()

                if is_c6 or is_s3 or is_w1 or is_wielokulturowosc or is_lasers:
                    # Analiza poszczególnych bloków komórek w wierszu
                    for col_idx, cell_val in enumerate(row_cells, start=1):
                        if not cell_val:
                            continue
                        
                        val_str = str(cell_val).strip()
                        val_lower = val_str.lower()

                        # Pomijanie czystych oznaczników grup i dni tygodnia
                        if val_lower in ["c6", "s3", "w1", "poniedziałek", "wtorek", "środa", "czwartek", "piątek"]:
                            continue

                        # Wyciąganie nazwy przedmiotu, sali, prowadzącego
                        subject = ""
                        location = ""
                        instructor = ""
                        
                        if is_wielokulturowosc:
                            subject = "Wielokulturowość w medycynie i prawa człowieka"
                            event_type = "Fakultet [A]"
                        elif is_lasers:
                            subject = "Lasers in Medicine"
                            event_type = "Fakultet [A+W]"
                        else:
                            subject = val_str.split("\n")[0]
                            event_type = "Ćwiczenia (C6)" if is_c6 else ("Seminarium (S3)" if is_s3 else "Wykład (W1)")

                        # Szukanie informacji o sali i prowadzącym w tekście
                        lines = val_str.split("\n")
                        for line in lines:
                            if any(k in line.lower() for k in ["budynek", "aula", "sala", "s."]):
                                location = line.strip()
                            if any(k in line.lower() for k in ["prof.", "dr ", "mgr "]):
                                instructor = line.strip()

                        start_t, end_t = parse_time_from_cell_or_col(val_str, col_idx)

                        # Generowanie osobnika dla KAŻDEJ wykrytej daty wielotygodniowej
                        for event_date in active_dates:
                            event = Event()
                            event.add('summary', subject)

                            if location:
                                event.add('location', location)

                            # Budowa czystego opisu: Typ | Sala | Prowadzący
                            desc_components = [event_type]
                            if location:
                                desc_components.append(location)
                            if instructor:
                                desc_components.append(instructor)
                            
                            event.add('description', " | ".join(desc_components))

                            dt_start = TZ.localize(datetime.combine(event_date, start_t))
                            dt_end = TZ.localize(datetime.combine(event_date, end_t))
                            event.add('dtstart', dt_start)
                            event.add('dtend', dt_end)

                            cal.add_component(event)

    with open('plan_c6.ics', 'wb') as f:
        f.write(cal.to_ical())
    print("Zakończono dogłębną analizę. Plik plan_c6.ics jest gotowy.")

if __name__ == "__main__":
    fetch_and_parse_thorough()
