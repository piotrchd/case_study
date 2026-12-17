<style>
  /* Rozmiar i wysokość linii głównego tekstu */
  body {
    font-size: 9.5pt;
    line-height: 1.35;
  }

  /* Zmniejszenie marginesów nagłówków */
  h1 {
    font-size: 16pt;
    margin-top: 0;
    margin-bottom: 4px;
  }

  h2 {
    font-size: 12pt;
    margin-top: 16px;
    margin-bottom: 4px;
  }

  h3 {
    font-size: 10.5pt;
    margin-top: 4px;
    margin-bottom: 4px;
  }

  h4 {
    font-size: 10.5pt;
    margin-top: 4px;
    margin-bottom: 4px;
  }

  /* Zmniejszenie odstępów w paragrafach i listach */
  p {
    margin-top: 0;
    margin-bottom: 4px;
  }

  ul, ol {
    margin-top: 0;
    margin-bottom: 4px;
    padding-left: 18px;
  }

  li {
    margin-bottom: 6px;
  }

  /* Kompaktowe odstępy i styl identyczny jak pod H1 w VS Code */
  hr {
    border: 0;
    border-top: 1px solid #000000;
    height: 0;
    margin-top: 4px;
    margin-bottom: 4px;
  }

  code {
    font-family: inherit !important;
    color: #1e3a8a !important;
    background-color: #f8fafc;
    font-weight: 500;
  }

  /* Bloki kodu (wielolinijkowe) */
  pre {
    font-size: 8pt;
    line-height: 1.25;
    margin-top: 4px;
    margin-bottom: 6px;
    padding: 3px 8px;
    background-color: #f8fafc;
    border: 1px solid #cbd5e1;
    border-radius: 3px;
    white-space: pre-wrap;
    word-break: break-word;
    overflow-x: hidden;
  }

  /* Nadpisanie font-family: inherit z reguły `code` dla bloków `pre` */
  pre code {
    font-family: Consolas, "Courier New", monospace !important;
    font-size: 8pt;
    line-height: 1.25;
    color: #0f172a !important;
    background-color: transparent !important;
    font-weight: 400;
  }

  blockquote {
    font-family: inherit;
    margin: 0 0 3px 0;
    padding: 0 0 0 6px;
    border-left: 2px solid #1e3a8a;
    background-color: #f8fafc;
    color: #1e3a8a;
    font-weight: 500;
  }

  blockquote p {
    margin: 0;
  }

  .rodo {
    font-size: 8pt;
    color: #4b5563;      /* Ciemnoszary, stonowany kolor */
    line-height: 1.25;
    margin-top: 8px;    /* Odstęp oddzielający klauzulę od reszty CV */
    margin-bottom: 0;
  }

</style>

<div style="text-align: center;">
  <h1>Piotr Chodań</h1>
  <h3>Case Study</h3>
  <p><em>Analytics &amp; Automation Engineer | Data Analyst</em></p>
</div>

<p style='text-align: justify'>
Dokument prezentuje skrócony przegląd wybranych narzędzi analityczno-automatyzacyjnych wdrożonych w&nbsp;latach 2024–2026 w&nbsp;warunkach ograniczonej infrastruktury IT (wszystkie fragmenty kodu i&nbsp;formuł zostały zanonimizowane). Przykłady pokazują przekładanie wymagań biznesowych i&nbsp;finansowych na działające rozwiązania w&nbsp;Excelu, Power Query, VBA, Pythonie, integracjach REST API oraz modelach LLM (Gemini).
</p>

### Spis treści
* **1. Projekty ujęte w CV**
  * [Automatyzacja MSSF 16](#automatyzacja-mssf-16)
  * [AI do analizy MPZP](#ai-do-analizy-mpzp)
  * [Ekstrakcja ograniczeń treści reklamowych](#ekstrakcja-ograniczeń-treści-reklamowych)
  * [System zarządzania projektem](#system-zarządzania-projektem)
* **2. [Dodatkowe projekty i wybrane rozwiązania z repozytorium](#2-dodatkowe-projekty-i-wybrane-rozwiązania-z-repozytorium)**


## 1. Projekty ujęte w CV

### Automatyzacja MSSF 16
- **Kontekst i cel:** Przed przejęciem przez spółkę dominującą Braughman Group Media Outdoor (BGM) nie raportowała według MSSF 16. Portfel obejmował ok. 500 złożonych umów (zmienne gwarancje czynszu w nieregularnych okresach, stawki postojowe, opłaty zależne od sprzedaży oraz relacje wiele-do-wielu między umowami a nośnikami). Wycena zewnętrznego systemu wynosiła ok. 150 tys. zł. Celem było zbudowanie wewnętrznego narzędzia obsługującego pełen proces wyceny i raportowania.
- **Technologie:** `Python` (`requests`, `pandas`, `numpy`, `pyxirr` – ekstrakcja danych z Bitrix24 REST API przy pierwszym wdrożeniu, mapowanie słowników, równoległy model weryfikacyjny), `Power Query` (parsowanie JSON, `Table.UnpivotOtherColumns`, stawki WIBOR z&nbsp;CSV, końcowe scalanie raportów), `Excel` (`LET`, `SCAN`, `LAMBDA`, `SEQUENCE`, `XNPV`), `VBA` (generator plików jednostkowych i archiwizacja).
- **Wybrane mechanizmy techniczne:**
  - **Wycena zobowiązania w jednej komórce (`XNPV`):** `LET` buduje w pamięci oś czasu (`SEQUENCE`, `EOMONTH`), pobiera stawki czynszu przez `XLOOKUP` i wylicza zdyskontowane przepływy bez arkuszy pomocniczych.
    ```excel
    =LET(
      start, Dane[[#This Row],[Data startu]],
      koniec, Dane[[#This Row],[Data końca]],
      dni, SEQUENCE(koniec - start + 1, 1, start, 1),
      koniec_msc, EOMONTH(dni, 0),
      koniec_msc_f, FILTER(koniec_msc, koniec_msc < koniec),
      harmonogram, FILTER(
        Czynsze[], Czynsze[ID Nośnika] = Dane[[#This Row],[ID nośnika]]
      ),
      h_daty, CHOOSECOLS(harmonogram, 3),
      h_czynsze, CHOOSECOLS(harmonogram, 4),
      daty, UNIQUE(VSTACK(start, koniec_msc_f, koniec)),
      kwoty, IF(daty = start, 0, XLOOKUP(daty, h_daty, h_czynsze, , -1)),
      XNPV(Dane[[#This Row],[Stopa dyskontowa]], kwoty, daty)
    )
    ```
  - **Równoległy model weryfikacyjny w Pythonie (`pyxirr`):** niezależne odtworzenie harmonogramu (wiersz otwarcia `0` z płatnością `0` jako baza dyskontowania) oraz iteracyjne wyliczenie odsetek i spłaty kapitału w celu weryfikacji spójności modelu arkuszowego.
    ```python
    from pyxirr import xnpv

    df['Wzorzec'] = df['Data'].dt.month.apply(lambda m: sales_pattern[m - 1])
    df['Szacowane'] = np.where(df['Wzorzec'] == 1, czynsz, postoj)
    df['Płatność'] = df['Szacowane']
    df.loc[0, 'Płatność'] = 0
    df['Zobowiązanie'] = np.where(
        df.index != 1, 0, xnpv(rate, df['Data'], df['Płatność'])
    )

    for r in range(len(df)):
        p_BZ_Zob = df.loc[r - 1, 'BZ Zobowiązania'] if r > 0 else 0.0
        if df.loc[r, 'Zobowiązanie'] > 0:
            df.loc[r, 'Zwiększenie'] = df.loc[r, 'Zobowiązanie'] - p_BZ_Zob
        else:
            df.loc[r, 'Zwiększenie'] = 0.0
        df.loc[r, 'BO Zobowiązania'] = p_BZ_Zob + df.loc[r, 'Zwiększenie']
        if r > 0:
            days = (df.loc[r, 'Data'] - df.loc[r - 1, 'Data']).days
            df.loc[r, 'Odsetki'] = (
                df.loc[r, 'BO Zobowiązania'] * ((1 + rate) ** (days / 365) - 1)
            )
        else:
            df.loc[r, 'Odsetki'] = 0.0
        df.loc[r, 'Kapitał'] = df.loc[r, 'Płatność'] - df.loc[r, 'Odsetki']
        df.loc[r, 'BZ Zobowiązania'] = (
            df.loc[r, 'BO Zobowiązania'] - df.loc[r, 'Kapitał']
        )
    ```
  - **Wyrównanie gwarancji i eksport jednostkowy:** formuła `SCAN` + `LAMBDA` uzupełnia brakujące miesiące gwarancji od końca roku, a skrypt `VBA` kopiuje wzorzec do pamięci, usuwa kolumny robocze i zapisuje osobne pliki w podziale na waluty i umowy niskiej wartości.
- **Rezultat i status:** Narzędzie wdrożono w BGM, a następnie dostosowano dla spółki dominującej. Zrezygnowano z zewnętrznego systemu (oszczędność ok. 150 tys. zł), raporty przeszły badanie zewnętrznych biegłych rewidentów bez uwag, a czas kwartalnego raportowania skrócono z szacowanych 2–3 tygodni (raporty w BGM nigdy nie były robione ręcznie) do ok. 2 godzin. System jest używany i utrzymywany.

---

### AI do analizy MPZP
- **Kontekst i cel:** Weryfikacja dopuszczalności montażu nośników w Warszawie wymagała sprawdzania zapisów Miejscowych Planów Zagospodarowania Przestrzennego (ok. 400 uchwał). Narzędzie powstało jako doraźne MVP zastępujące ręczne przeszukiwanie dokumentów i wstępne zlecenia dla prawników.
- **Technologie:** `Python` (`requests`, `BeautifulSoup`, `urllib.request` – scraper stron 18 dzielnic, odfiltrowanie planów obowiązujących, czyszczenie nazw plików; `google-genai` – analiza PDF przez Gemini 2.5), `Power Query` (zestawienie plików JSON w tabelę porównawczą).
- **Mechanizm techniczny:** Przekazanie surowego strumienia bajtów uchwały PDF bezpośrednio do modelu `gemini-2.5-flash` z niską temperaturą (`0.1`), aby ograniczyć interpretację poza treścią dokumentu.
  ```python
  response = client.models.generate_content(
      model="gemini-2.5-flash",
      config=types.GenerateContentConfig(temperature=0.1),
      contents=[
          types.Part.from_bytes(
              data=plan_path.read_bytes(),
              mime_type='application/pdf'
          ),
          prompt
      ]
  )
  ```
- **Rezultat i status:** Pobrano wszystkie ok. 400 uchwał dla Warszawy, jednak przeanalizowano te dotyczące lokalizacji uzasadnionych biznesowo (głównie dzielnice centralne). Skróciło to wstępną ocenę lokalizacji z kilku dni do kilku minut i ograniczyło koszty prawne. Po zebraniu potrzebnych danych projekt zamknięto i narzędzia nie utrzymywano.

---

### Ekstrakcja ograniczeń treści reklamowych
- **Kontekst i cel:** Zakazy tematyczne reklam (np. alkohol, polityka, konkurencja) były rozproszone w ok. 400 historycznych umowach PDF bez centralnej ewidencji. Prace podzielono na Etap 1 (jesień 2024, bez AI – w Google Colab) oraz Etap 2 (grudzień 2025 – standaryzacja wyników dla nowej spółki dominującej).
- **Technologie:** Etap 1: `Power Query` (skanowanie ścieżek aktywnych umów), `Python` (`pdf2image`, `pytesseract`, `re` – OCR skanów i&nbsp;wyszukiwanie klauzul na podstawie wyrażeń regularnych oraz gęstości fraz wyszukiwawczych), `Excel` (`SharePoint`, `REGEXTEST`, `REGEXEXTRACT`, odtwarzanie skrótów „j.w.” / „j.n.”). Etap 2: `Python` (`google-genai`, Gemini 2.5, `JSON Schema`), `Power Query`.
- **Mechanizm techniczny:** Klasyfikacja wybranych klauzul umownych do zamkniętej listy tagów z wymuszonym schematem `JSON Schema` oraz obsługą limitów zapytań przez `Exponential Backoff`.
  ```python
  response_schema = {
      "type": "OBJECT",
      "properties": {
          "tagi": {"type": "ARRAY", "items": {"type": "STRING"}},
          "czy_brak_danych": {"type": "BOOLEAN"}
      },
      "required": ["tagi", "czy_brak_danych"]
  }

  for attempt in range(MAX_RETRIES):
      try:
          response = client.models.generate_content(
              model='gemini-2.5-flash',
              contents=[prompt_użytkownika],
              config={
                  'system_instruction': prompt_systemowy,
                  'response_mime_type': 'application/json',
                  'response_schema': response_schema
              }
          )
          result = response.parsed
          final_text = (
              "Brak danych" if result['czy_brak_danych']
              else f"| {' | '.join(result.get('tagi', []))} |"
          )
          break
      except errors.ClientError as e:
          if 'RESOURCE_EXHAUSTED' in str(e):
              time.sleep(min(BASE_DELAY * (2 ** attempt), 60))
  ```
- **Rezultat i status:** Skatalogowano zakazy z całego archiwum umów do jednoznacznych tagów, ułatwiając weryfikację kampanii handlowcom i ograniczając ryzyko kar umownych. Obecnie baza jest uzupełniana ręcznie przez stosunkowo niewielką liczbę nowych umów i ustandaryzowany wzorzec umowy, a narzędzia nie utrzymywano.

---

### System zarządzania projektem
- **Kontekst i cel:** Rozbudowa sieci cyfrowych nośników w Warszawie wymagała koordynacji prac działu rozwoju (uniknięcie dublowania rozmów), śledzenia statusów (Kanban) oraz prezentacji postępów zarządowi na interaktywnej mapie. Z uwagi na brak możliwości uruchomienia w Bitrix24 zbudowano dedykowane rozwiązanie: podstawową tabelę lokalizacji i statusów uruchomiono szybko na SharePoint, natomiast automatyzacja mapy trwała dłużej.
- **Technologie:** `Excel` (`SharePoint`, relacyjny model tabel 1:N i N:M, `LET`, `FILTER`, `XLOOKUP`, `HSTACK`), `Python` (`lxml.etree` – generowanie plików KML z warstwami, stylami ikon i galerią zdjęć; `selenium` – czyszczenie starych warstw z wykrywaniem domyślnej warstwy bez nazwy i import KML w Google My Maps jako obejście braku API).
- **Wybrane mechanizmy techniczne:**
  - **Eksport relacyjnych danych pod generator mapy (`Excel`):** dynamiczne filtrowanie rekordów z priorytetem, wybór kolumn konfiguracyjnych i dołączenie współrzędnych oraz linków do zdjęć.
    ```excel
    =LET(
      tabela, SORT(Lokalizacje[], XMATCH("sort", Lokalizacje[#Headers]), -1),
      kryteria, CHOOSECOLS(tabela, XMATCH("sort", Lokalizacje[#Headers])) > 0,
      kolumny, FILTER(2:2, 2:2 > 0),
      DaneLokalizacje, CHOOSECOLS(FILTER(tabela, kryteria), kolumny),
      ids, CHOOSECOLS(DaneLokalizacje, 1),
      wsp, XLOOKUP(ids, Współrzędne[id lokalizacji], Współrzędne[współrzędne], ""),
      media, XLOOKUP(ids, Współrzędne[id lokalizacji], Współrzędne[gx_media_links], ""),
      HSTACK(DaneLokalizacje, wsp, media)
    )
    ```
  - **Budowa węzłów `Placemark` w KML (`Python`):** składanie galerii HTML w sekcji `CDATA`, mapowanie atrybutów do `ExtendedData` oraz konwersja współrzędnych z `lat, lon` na wymagany przez OGC KML format `lon, lat, 0`.
    ```python
    media_links = details.get('gx_media_links', '')
    html_desc = ''

    if media_links:
        for link in media_links.split(' '):
            link = link.strip()
            if link.startswith('http'):
                html_desc += f'<img src="{link}" height="200" width="auto" />'

    if html_desc:
        desc_node = etree.SubElement(pm, "{http://www.opengis.net/kml/2.2}description")
        desc_node.text = etree.CDATA(html_desc)

    ed = etree.SubElement(pm, "{http://www.opengis.net/kml/2.2}ExtendedData")
    for key, value in details.items():
        if key not in ['Współrzędne', 'gx_media_links'] and value is not None:
            data_node = etree.SubElement(
                ed, "{http://www.opengis.net/kml/2.2}Data", name=key
            )
            etree.SubElement(
                data_node, "{http://www.opengis.net/kml/2.2}value"
            ).text = str(value)

    try:
        raw_coords = details.get('Współrzędne', '0,0')
        lat, lon = raw_coords.replace(' ', '').split(',')
        point = etree.SubElement(pm, "{http://www.opengis.net/kml/2.2}Point")
        etree.SubElement(
            point, "{http://www.opengis.net/kml/2.2}coordinates"
        ).text = f'{lon},{lat},0'
    except ValueError:
        print(f"Błąd współrzędnych dla: {name}")
    ```
- **Rezultat i status:** Ustandaryzowano pracę działu rozwoju i wyeliminowano ręczne aktualizacje mapy dla zarządu. Narzędzie jest w&nbsp;stałym użyciu i jest na bieżąco utrzymywane.

---

## 2. Dodatkowe projekty i wybrane rozwiązania z repozytorium

### Moduł integracyjny Bitrix24 REST API
Wewnętrzna biblioteka w Pythonie wspierająca masowe operacje na danych CRM (odczyt metadanych pól, aktualizacje, synchronizacja powiązań N:M w procesach SPA) z automatycznym stronicowaniem zapytań po 50 rekordów.
```python
def read_table(tabela: str, pola=None):
    if pola is None: pola = ["*", "UF_*"]
    dane_tabeli, start = [], 0
    while True:
        payload = {'entityTypeId': ETId(tabela), 'select': pola, 'start': start}
        response = get_response(Method('lista_SPA'), payload)
        dane_czesciowe = response['result']['items']
        dane_tabeli.extend(dane_czesciowe)
        if len(dane_czesciowe) == 0:
            return dane_tabeli
        start += 50
```

### Ekstraktor i przekształcanie danych z komentarzy oraz wartości komórek (`VBA`)
Narzędzie dla kontrolingu przekształcające szerokie kalendarze sprzedaży (z adnotacjami transakcyjnymi zapisanymi w komentarzach i&nbsp;wielowierszowych komórkach) do płaskiej tabeli analitycznej. System źródłowy rejestruje wyłącznie aktualny (ostatni) status danego deala, dzięki czemu ekstrakcja ujawniła także anomalie przypisania dwóch deali do jednego nośnika w tym samym miesiącu.
```vba
Function ComNorm(rng As Range) As String
    Dim CellCom As String
    Dim ComArr As Variant
    Dim StatArr As Variant

    If Not rng.Comment Is Nothing Then
        CellCom = rng.Comment.text
    Else
        ComNorm = ";;;;;"
        Exit Function
    End If

    CellCom = Replace(CellCom, vbCrLf, vbLf)
    ComArr = Split(CellCom, vbLf)
    CellCom = Replace(ComArr(0), " - ", ";")

    StatArr = Array("Sprzedaż;", "Wyłączony;", "Wolny;")
    For i = 0 To UBound(StatArr)
        If InStr(CellCom, StatArr(i)) Then
            CellCom = Replace(CellCom, StatArr(i), StatArr(i) & ";")
            Exit For
        End If
    Next i
    ComNorm = CellCom
End Function
```

### Baza potencjalnych lokalizacji – komunikacja z poziomu arkusza i powiadomienia techniczne
Rozszerzenie rejestru pozyskiwania lokalizacji o skrót `Ctrl + Q` (`VBA` + `Outlook`), który z kontekstu wybranego wiersza generuje dla zarządu wiadomość z pytaniem do prowadzącego (z użyciem tymczasowych widoków arkusza `NamedSheetViews`), oraz moduł alertów dla działu technicznego składający treść powiadomień HTML w Excelu z deduplikacją po `Alert ID` (`ID|Status`).
```excel
=TEXTJOIN("<br>" & CHAR(10), TRUE,
  $L$4,
  $J$5 & Alert[[#This Row],[Typ alertu]],
  $D$5 & Alert[[#This Row],[ID DR]],
  $E$5 & Alert[[#This Row],[Typ]],
  $F$5 & Alert[[#This Row],[Adres]],
  $G$5 & Alert[[#This Row],[Prowadzący]],
  $H$5 & Alert[[#This Row],[Status]],
  "<b>" & $I$5 & TEXT(Alert[[#This Row],[Data startu]], "d mmmm rrrr") & "</b>",
  $L$5
)
```