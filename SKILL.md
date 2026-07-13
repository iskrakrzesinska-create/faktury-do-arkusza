---
name: faktury-do-arkusza
description: Zamienia folder z fakturami i paragonami (PDF, skany, zdjęcia) w jeden czytelny arkusz XLSX — sprzedawca, NIP (z walidacją sumy kontrolnej), numer faktury, data, kwota netto/brutto, plus zakładka z podsumowaniem miesięcznym. Użyj gdy ktoś ma stertę dokumentów do wysłania księgowej i chce najpierw mieć z nich listę/kontrolę, albo pyta o "zestawienie faktur", "wyciąg z paragonów", "sprawdzenie NIP-ów na fakturach".
---

# Faktury → arkusz

Darmowy, działający skill. Problem: polskie JDG i małe agencje przed wysyłką
dokumentów do księgowej ręcznie przepisują dane z faktur do Excela. To robi to
za nich w minutę, z automatyczną walidacją NIP-u (suma kontrolna, nie tylko
"czy 10 cyfr").

**Kontekst KSeF (2026):** krajowe faktury B2B stopniowo idą do centralnego
systemu KSeF i mają tam już strukturę. Ten skill jest najbardziej trafny
tam, gdzie KSeF nie sięga: paragony/faktury uproszczone do 450 zł, **faktury
od zagranicznych dostawców bez SMPD** (typowo subskrypcje SaaS), backlog
zaległych skanów i mikrofirmy z wyjątkiem do 1.01.2027. Warto to od razu
nazwać rozmawiając z klientem, żeby nie sprzedawać rozwiązania na problem,
który za chwilę zniknie.

## Kiedy używać

- Użytkownik ma folder PDF-ów/skanów/zdjęć faktur i chce jeden arkusz podsumowujący.
- Użytkownik pyta o weryfikację poprawności numerów NIP na dokumentach.
- Użytkownik chce miesięczne zestawienie sum netto/brutto z faktur kosztowych.

## Jak działać

1. Poproś o (lub znajdź) folder z fakturami — obsługiwane: `.pdf`, `.png`, `.jpg`,
   `.jpeg`, `.tif`, `.tiff`.
2. Uruchom skrypt:

   ```
   python3 extract_invoices.py <folder_z_fakturami> [plik_wyjsciowy.xlsx]
   ```

   Wymagane pakiety (jeśli brak): `pip install --break-system-packages pdfplumber openpyxl pytesseract pdf2image`
   oraz systemowo `tesseract-ocr` (dla skanów/zdjęć — jeśli PDF ma warstwę
   tekstową, OCR nie jest potrzebny).

3. Wynik: plik XLSX z dwiema zakładkami:
   - **Faktury** — wiersz na dokument: plik, sprzedawca (heurystyka — do
     ręcznej weryfikacji), NIP, NIP OK? (TAK/NIE/? kolorowane), numer faktury,
     data, kwota netto, kwota brutto.
   - **Podsumowanie miesięczne** — suma faktur, sum netto/brutto i liczby
     niepoprawnych NIP-ów pogrupowana po miesiącu.

4. Zawsze powiedz użytkownikowi wprost: ekstrakcja jest **heurystyczna**
   (regex + OCR), nie księgowa. Pole "sprzedawca" i przypadki nietypowych
   szablonów faktur mogą wymagać ręcznej poprawki w arkuszu. NIP OK? = "?"
   oznacza, że NIP-u w ogóle nie znaleziono w tekście.

## Ograniczenia (mów o nich otwarcie)

- Rozpoznawanie sprzedawcy to heurystyka (pierwsza sensowna linia tekstu) —
  nie parsuje layoutu faktury.
- OCR (skany/zdjęcia) jest wolniejszy i mniej dokładny niż PDF z warstwą
  tekstową — sprawdź wynik przy większych partiach.
- Waliduje tylko NIP (10 cyfr, suma kontrolna mod 11) — nie weryfikuje NIP-u
  w bazie VAT (to wymagałoby zapytania do zewnętrznego API, np. Ministerstwa
  Finansów — można dodać jako rozszerzenie na życzenie).
