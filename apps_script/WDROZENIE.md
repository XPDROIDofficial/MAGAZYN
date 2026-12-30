# Wdrożenie Google Apps Script — jednolity punkt zapisu

Plik `Code.gs` zawiera kompletny skrypt: `doPost`, `LockService`, klucz dostępu,
trwały `op_id` w arkuszu, walidację wszystkich dotkniętych stanów, dokument oraz historię.

## 1. Utworzenie projektu
1. Otwórz arkusz Google, w którym prowadzony jest magazyn (ten sam, do którego podpięty jest `SHEET_ID` w aplikacji).
2. Wybierz **Rozszerzenia → Apps Script**.
3. Usuń przykładowy kod i wklej całą zawartość **`Code.gs`**.
4. Zapisz projekt.

## 2. Script properties
W edytorze: **Ustawienia projektu → Script properties** dodaj:

| Klucz | Wartość |
|---|---|
| `SECRET_KEY` | długi losowy ciąg; nie zapisuj go w repozytorium ani w `config.json` w wersji współdzielonej |
| `ARKUSZ1_NAME` | `Arkusz1` |
| `HISTORIA_NAME` | `HISTORIA_OPERACJI` |
| `OP_LOG_NAME` | `USTAWIENIA` |

Ostatnie trzy wartości są domyślne, więc można je pominąć, jeśli arkusze mają te nazwy.
Skrypt nie zmienia nagłówków istniejących arkuszy. Jeśli `USTAWIENIA` nie istnieje,
utworzy go z istniejącym schematem `KLUCZ / WARTOŚĆ / OPIS`.

## 3. Wdrożenie jako aplikacja internetowa
1. **Wdróż → Nowe wdrożenie → Aplikacja internetowa**.
2. **Wykonaj jako: Ja**.
3. **Kto ma dostęp: Wszyscy z linkiem** albo dostęp ograniczony do organizacji.
4. Zatwierdź uprawnienia do arkuszy, ScriptProperties i ContentService.
5. Skopiuj adres kończący się na `/exec`.

Po każdej zmianie kodu wykonaj nowe wdrożenie lub zaktualizuj istniejące wdrożenie.

## 4. Konfiguracja aplikacji desktopowej
W `config.json` obok aplikacji:

```json
{
  "APPS_SCRIPT_URL": "https://script.google.com/macros/s/.../exec",
  "APPS_SCRIPT_KEY": "ten_sam_secret_key_co_w_script_properties"
}
```

Puste wartości wyłączają Apps Script i pozostawiają dotychczasowy fallback gspread.

## 5. Jak działa idempotencja
- Każda operacja ma niepusty `op_id`.
- Pod `LockService` skrypt szuka w `USTAWIENIA` wpisu `OP_ID_<op_id>`.
- Pierwsza próba zapisuje stan `IN_PROGRESS`, stan bazowy i stan docelowy.
- Po zapisie stanu, dokumentu i historii wpis przechodzi w `DONE`.
- Powtórne wysłanie `DONE` zwraca `already: true` bez kolejnego zapisu.
- Po awarii między krokami ponowienie wykorzystuje zapisany stan bazowy/docelowy;
  istniejący dokument i identyczny wpis historii nie są dopisywane ponownie.
- `STAN_ZMIENIONY` oznacza niebezpieczną, nieznaną zmianę stanu między próbami;
  operacja pozostaje w kolejce zamiast nadpisywać cudzego ruchu.

## 6. Test po wdrożeniu
Podmień `URL_EXEC` i `SECRET` oraz użyj części testowej:

```bash
curl -X POST "URL_EXEC" -H "Content-Type: application/json" \
  -d '{"action":"find","key":"SECRET","code":"PRT 123"}'

curl -X POST "URL_EXEC" -H "Content-Type: application/json" \
  -d '{"action":"nextDoc","key":"SECRET","prefix":"WYD","sheet":"WYDANIA"}'

curl -X POST "URL_EXEC" -H "Content-Type: application/json" \
  -d '{"action":"apply","key":"SECRET","op_id":"TEST-001","type":"WYDANIE",
       "code":"PRT123","changes":[{"col":3,"delta":-1}],
       "doc_sheet":"WYDANIA",
       "doc_row":["TEST-001","2026-01-01 10:00","PRT123","Test","T","T",1,"ILOŚĆ_STOK"],
       "history_row":["2026-01-01 10:00","WYDANIE","TEST-001","PRT123","Test","ILOŚĆ_STOK","-1","-","test"],
       "history_col":3}'
```

Powtórne wysłanie tego samego żądania powinno zwrócić `{"ok":true,"already":true}`.
W `USTAWIENIA` powinien pozostać wpis `OP_ID_TEST-001` ze statusem `DONE`.

Oczekiwane odpowiedzi:
- `NIEPRAWIDLOWY_KLUCZ` lub `SECRET_KEY_NIEUSTAWIONY` — błąd konfiguracji, operacja zostaje w kolejce;
- `BRAK_CZESCI` — konflikt, brak części;
- `ZA_MALY_STAN` — konflikt, zbyt mały stan przed zapisem;
- `STAN_ZMIENIONY` — błąd ochronny, operacja zostaje w kolejce do analizy.

## 7. Historia i dokumenty
- Wydanie, przyjęcie i zwrot zapisują dokument we własnym arkuszu oraz jeden wpis w `HISTORIA_OPERACJI`.
- Przesunięcie zapisuje dwie delty przed jednym zapisem wiersza i jeden wpis historii.
- KOREKTA zapisuje jeden wpis z powodem; nie tworzy drugiego wpisu w Pythonie.
- `NIEWPISANE` wysyła `niewpisane: true` i pustą listę `changes`; skrypt nie wymaga
  wówczas części w `Arkusz1` i nie zmienia żadnego stanu. Dokument i historia nadal są zapisywane.
  Dla takiej operacji wysyłany jest `history_col: null`.

## 8. Zgodność pól `history_row` i `history_col`
`AppsScriptClient` wysyła w akcji `apply` również:
- `history_row` — dokładnie 9 wartości zgodnych z `HISTORIA_OPERACJI`;
- `history_col` — numer kolumny stanu w `Arkusz1`; skrypt wpisuje wynik do komórki 8 (`Stan po operacji`) wiersza historii.

Przykład fragmentu żądania:

```json
{
  "history_row": ["2026-01-01 10:00", "WYDANIE", "WYD-1", "PRT123", "Test", "ILOŚĆ_STOK", "-1", "-", "operator"],
  "history_col": 3
}
```

Nieprawidłowy `history_col` zwraca `BADNA_KOLUMNA`, a nieprawidłowy `history_row` zwraca `BADNA_HISTORIA`. Walidacja odbywa się przed zapisem stanu. `STAN_ZMIENIONY` chroni przed nadpisaniem zmiany wykonanej między próbami.
