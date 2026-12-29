# Word Search Workbook Pro — Flutter Web

Flutter web port of the local `WordSearchPro.app`. It preserves the original
word cleaning, grid generation, direction options, puzzle batching, TXT/CSV/XLSX
imports, and printable PDF workbook with optional answer keys.

## Run locally

```bash
flutter pub get
flutter run -d chrome
```

## Build for Azure Static Website

```bash
flutter build web --release --no-web-resources-cdn
```

Upload the contents of `build/web` to the `$web` container of an Azure Storage
Static Website. Set both the index document and error document to `index.html`.
The app is entirely client-side; no backend or Azure Function is required.

The browser downloads generated workbooks directly as PDF files. TXT, CSV, and
XLSX files are read locally in the browser and are not uploaded anywhere.
