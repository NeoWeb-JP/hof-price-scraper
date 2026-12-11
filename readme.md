## Building

The exe is built automatically by GitHub Actions on every push to `main` and on pull requests.

- **Latest build:** open the repo's **Actions** tab, pick the latest *Build BookingPrices.exe* run, and download the
  **BookingPrices** artifact. It contains `BookingPrices.exe` and the current `property_urls.json`.
- **Release:** push a tag such as `1.2.0` (`git tag 1.2.0 && git push origin 1.2.0`) and the workflow attaches
  `BookingPrices.zip` to a GitHub Release.

Keep `property_urls.json` in the same folder as `BookingPrices.exe`; the spreadsheets are saved there too.

## Spreadsheet

Each run writes `booking_data_<start>_<end>.xlsx` with two tabs:

- **Rate Competitor**: Edd's comparison sheet. House of Fisher prices per area, competitor prices, and
  the difference (green = House of Fisher cheaper, red = dearer). Grey cells are prices that weren't found;
  hover over one to see why.
- **Data**: every room type scraped, with the highest rate per room type.

The Rate Competitor layout is set in `rate_competitor.json` (keep it next to the exe). For each line it says
which property (as named in `property_urls.json`) and which Booking.com room names to use, in order of
preference. Edit it to add competitors or change room types; no rebuild needed. If the file is missing,
the tab is skipped.
Firefox must be installed on the machine that runs it.

### Building locally

```
python -m pip install -r requirements.txt pyinstaller
python -m PyInstaller --noconfirm BookingPrices.spec
```

The exe is written to `dist\BookingPrices.exe`.
