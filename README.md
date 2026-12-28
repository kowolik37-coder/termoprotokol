# TermoProtokół — Web / PWA (GitHub Pages)

Aplikacja webowa (bez pliku `.exe`, bez fałszywych alarmów programów antywirusowych) do obróbki zdjęć z kamery termowizyjnej (np. Bosch GTC) i generowania protokołów Word (`.docx`).

Działa w 100% lokalnie w przeglądarce (**Google Chrome** lub **Microsoft Edge**) z bezpośrednim zapisem w wybranym folderze na dysku — żadne zdjęcia nie są wysyłane na serwer.

## Funkcje
1. **Numeracja ujęć (`1..N`) z zachowaniem `X` i `Y`** — rozpoznaje pliki z kamery niezależnie od numeru startowego i luk w numeracji (np. `R800057X.JPG`, `R800057Y.JPG`, `R800060X.JPG`, `R800060Y.JPG`) i bezpiecznie dwuetapowo przemianowuje je na `1X.jpg`, `1Y.jpg`, `2X.jpg`, `2Y.jpg`, itd.
2. **Skalowanie zdjęć** — automatyczne wykrywanie rozdzielczości zdjęcia termowizyjnego (`X`), sugestia rozmiaru dla zdjęć zwykłych (`Y`), opcjonalne zachowanie proporcji oraz tryby: tylko `Y`, tylko zaznaczone lub wszystkie.
3. **Generowanie protokołu Word (`.docx`)** — tworzy gotowy plik `.docx` bezpośrednio w folderze roboczym (jedno ujęcie na stronę: zdjęcie zwykłe `Y`, pod nim termowizyjne `X`, poniżej podpis `.................................................. - brak uwag.`).
4. **Instalacja jako aplikacja (PWA)** — ikona na pulpicie i w menu Start, uruchamiana w osobnym oknie bez paska przeglądarki, z automatycznymi aktualizacjami po wgraniu zmian na GitHub.

## Zawartość repozytorium
- `index.html` — interfejs aplikacji
- `styles.css` — ciemny motyw graficzny
- `app.js` — logika aplikacji (File System Access API, numeracja, skalowanie, PWA)
- `docx-generator.js` — wbudowany generator plików Word `.docx` (bez zewnętrznych zależności CDN)
- `manifest.json`, `sw.js`, `ikona.ico`, `icon-192.png`, `icon-512.png`, `icon-maskable-512.png` — konfiguracja PWA i ikony

## Publikacja na GitHub Pages
1. Utwórz repozytorium na GitHubie (np. `termoprotokol`) i wypchnij gałąź `main`.
2. Wejdź w **Settings → Pages → Build and deployment**:
   - Source: **Deploy from a branch**
   - Branch: **main** / folder **`/ (root)`** → **Save**.
3. Po chwili aplikacja będzie dostępna pod adresem `https://<twoj-login>.github.io/<nazwa-repo>/`.

## Instalacja z ikoną na pulpicie (Chrome / Edge)
1. Otwórz adres aplikacji na GitHub Pages w **Google Chrome** lub **Microsoft Edge**.
2. Kliknij przycisk **„Zainstaluj aplikację”** w prawym górnym rogu aplikacji (lub ikonę instalacji w pasku adresu przeglądarki).
3. Zatwierdź instalację — pojawi się skrót z ikoną na pulpicie oraz w menu Start.
4. Po każdym wypchnięciu aktualizacji na GitHub (`git push`) zainstalowana aplikacja pobierze nową wersję automatycznie przy kolejnym uruchomieniu.
