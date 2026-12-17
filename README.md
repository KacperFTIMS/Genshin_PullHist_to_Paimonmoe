# Genshin_PullHist_to_Paimonmoe (GenToPaimon)

Konwerter historii losowań Genshin Impact z formatu Excel od HoYoverse (`.xlsx`) do formatu Paimon.moe (`.xlsx`) oraz narzędzie do scalania dwóch plików historii.

## Funkcje
- **HoYo -> Paimon**: konwersja pliku `Wish Log` od HoYoverse (`.xlsx`) na 7-zakładkowy plik Paimon.moe (`.xlsx`). Uzupełnia `Type`, `⭐`, `Pity`, `#Roll`, `Group`, `Banner`, `Part`, `Guaranteed`, `Banner List` i `Information`.
- **Merge**: scalanie dwóch plików `.xlsx` (HoYoverse i/lub Paimon.moe w dowolnej kolejności). Usuwa duplikaty i przelicza wszystko od nowa.
- **Baza gry offline**: wbudowana w [metadata.json](src/gentopaimon/data/metadata.json) z możliwością aktualizacji przyciskiem `Aktualizuj` w GUI.

## Uruchomienie

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe run_gui.py
```

CLI:

```powershell
.\.venv\Scripts\python.exe -m gentopaimon hoyo-to-paimon wish_log.xlsx
.\.venv\Scripts\python.exe -m gentopaimon merge plik1.xlsx plik2.xlsx
.\.venv\Scripts\python.exe -m gentopaimon update-metadata
```

## Testy

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-dev.txt
.\.venv\Scripts\pytest.exe -v
```

## Gotowe .exe

- [dist/GenToPaimon_Heart.exe](dist/GenToPaimon_Heart.exe): GUI PySide6, okno w kształcie serca.
- [dist/GenToPaimon.exe](dist/GenToPaimon.exe): GUI klasyczne (Tkinter).

## Build .exe (PyInstaller)

```powershell
.\.venv\Scripts\pyinstaller.exe --noconfirm --clean --onefile --windowed --name GenToPaimon_Heart --paths src --add-data "src\gentopaimon\data\metadata.json;gentopaimon\data" --exclude-module PySide6.QtWebEngineWidgets --exclude-module PySide6.QtWebEngineCore --exclude-module PySide6.QtQml --exclude-module PySide6.QtQuick --exclude-module PySide6.QtPdf --exclude-module PySide6.QtMultimedia --exclude-module PySide6.QtNetwork --exclude-module PySide6.QtSql --exclude-module PySide6.Qt3DCore --exclude-module PySide6.QtCharts --exclude-module tkinter run_gui.py
```

Dane postaci, broni i bannerów pochodzą z [MadeBaruna/paimon-moe](https://github.com/MadeBaruna/paimon-moe).
