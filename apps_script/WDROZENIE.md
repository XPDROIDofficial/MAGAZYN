# Wdrożenie Google Apps Script — jednolity punkt zapisu (ETAP 2)

## 1. Utworzenie projektu
1. Otwórz arkusz Google, w którym prowadzony jest magazyn (ten sam, do którego podpięty jest `SHEET_ID` w aplikacji).
2. Menu **Rozszerzenia → Apps Script** — otworzy edytor powiązany z arkuszem (dzięki temu `SpreadsheetApp.getActiveSpreadsheet()` wskazuje właściwy arkusz).
3. Usuń przykładowy kod i wklej zawartość pliku **`Code.gs`**.

## 2. Tajny klucz i nazwy arkuszy
W edytorze Apps Script: **Ustawienia projektu → Script properties** dodaj:

| Klucz | Wartość |
|---|---|
| `SECRET_KEY` | długi losowy ciąg, np. wygenerowany w 1Password/KeePass (nie w repozytorium!) |
| `ARKUSZ1_NAME` | `Arkusz1` (jeśli arkusz nazywa się inaczej — wpisz jego dokładną nazwę) |

## 3. Wdrożenie jako aplikacja webowa
1. **Wdróż → Nowe wdrożenie**.
2. Typ: **Aplikacja internetowa**.
3. **Wykonaj jako: Ja** (twoje konto).
4. **Kto ma dostęp: Wszyscy z linkiem** (klucz `SECRET_KEY` i tak chroni zapis; przy ścisłej kontroli można ograniczyć dostęp do domeny organizacji).
5. Zatwierdź uprawnienia (odczyt/zapis arkuszy, ScriptProperties, ContentService).
6. Skopiuj **adres URL wdrożenia** (kończy się na `/exec`).

## 4. Konfiguracja aplikacji desktopowej
W pliku `config.json` obok aplikacji dopisz:

```json
{
  "APPS_SCRIPT_URL": "https://script.google.com/macros/s/.../exec",
  "APPS_SCRIPT_KEY": "ten_sam_secret_key_co_w_script_properties"
}
```

Po restarcie aplikacji zapisy wydań, przyjęć, zwrotów, przesunięć i korekt idą przez Apps Script (delta + `op_id` + LockService). Bez wpisania tych dwóch kluczy aplikacja działa jak dotychczas (fallback przez gspread).

## 5. Test po wdrożeniu
```bash
# 5a) szukanie części po kodzie
curl -X POST "URL_EXEC" -H "Content-Type: application/json" \
  -d '{"action":"find","key":"SECRET","code":"PRT 123"}'

# 5b) numeracja dokumentu
curl -X POST "URL_EXEC" -H "Content-Type: application/json" \
  -d '{"action":"nextDoc","key":"SECRET","prefix":"WYD","sheet":"WYDANIA"}'

# 5c) delta stanu + dokument (test na części testowej!)
curl -X POST "URL_EXEC" -H "Content-Type: application/json" \
  -d '{"action":"apply","key":"SECRET","op_id":"TEST-001","code":"PRT123",
       "changes":[{"col":3,"delta":-1}],"doc_sheet":"WYDANIA",
       "doc_row":["TEST-001","2026-01-01 10:00","PRT123","Test","T","T",1,"ILOŚĆ_STOK"]}'
# powtórne wysłanie tego samego op_id -> {"ok":true,"already":true} (bez podwójnego zapisu)
```
Oczekiwane odpowiedzi: `{"ok":true,...}`; przy błędnym kluczu `NIEPRAWIDLOWY_KLUCZ`; przy braku części `BRAK_CZESCI`; przy zbyt małym stanie `ZA_MALY_STAN`.

## 6. Ważne
- `op_id` są przechowywane w Script Properties (ostatnie 5000) — przy wyczyszczeniu properties idempotencja zostanie zresetowana.
- Skrypt działa na arkuszu, do którego jest **powiązany** (Rozszerzenia → Apps Script z tego arkusza).
- Nie zmieniano układu ani nazw kolumn w arkuszach — dokument KOREKTA trafia do istniejącego `HISTORIA_OPERACJI`.
