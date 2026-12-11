## Building

The exe is built automatically by GitHub Actions on every push to `main` and on pull requests.

- **Latest build:** open the repo's **Actions** tab, pick the latest *Build BookingPrices.exe* run, and download the
  **BookingPrices** artifact. It contains `BookingPrices.exe` and the current `property_urls.json`.
- **Release:** push a tag such as `v1.2.0` (`git tag v1.2.0 && git push origin v1.2.0`) and the workflow attaches
  `BookingPrices.zip` to a GitHub Release.

Keep `property_urls.json` in the same folder as `BookingPrices.exe`; the spreadsheets are saved there too.
Firefox must be installed on the machine that runs it.

### Building locally

```
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --noconfirm BookingPrices.spec
```

The exe is written to `dist\BookingPrices.exe`.
