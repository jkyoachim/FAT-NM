# FAT NM

Working pages for the First American New Mexico pending parcels: `pull-list/` (starter parcels) and `catalog/` (document catalog). Rebuild with `python3 build/build_site.py build/shell.html <artifact_data.json> <starters.json> <docs.json> .`

## Hourly refresh

`scan-nm-uploads.ps1` runs hourly (Mon–Fri, 7:05 AM–9:05 PM Central) on JONDESK as the Windows task "FAT NM hourly upload scan". It copies new uploads into the pending parcel folders (copy only) and writes `On file status (auto).csv` and `Scan log (auto).csv` to `Shared Documents/Pending Parcels - Pull List & Catalogue (2026-11-17)/Hourly scan/`.

A scheduled Claude task refreshes these pages afterwards:
- incremental: `python3 build/refresh_from_log.py <scan log csv> . "<label>"` applies copied rows newer than `build/last_log_run.txt`;
- full: `python3 build/refresh_onfile.py "<On file status (auto).csv>" . "<label>"` recomputes On file and the catalog's recorded-doc and index lists.

## Cloud jobs (from 12/15/2026)

Two scheduled Claude tasks run in the cloud with the Microsoft 365 connector, so neither depends on JONDESK's git clone:

- **Hourly site refresh** (weekdays, about 20 minutes after each scan): reads `On file status (auto).csv`, `Loose on file (auto).csv` and `Scan runs (auto).csv` from the Hourly scan folder, runs `build/scan_label.py` and `build/refresh_onfile.py`, and pushes to `main` only when something changed. JONDESK still pushes after its own runs; whichever is first wins and the other finds nothing to do.
- **Daily crew pull list** (weekday mornings): runs `build/crew_daily.py` with the build kit (`Hourly scan/Daily crew build kit/crew-build-kit.json.gz` on SharePoint; it holds parcel data, so it is not in this repo), the On file status, the Additional Parcels tracker and every earlier crew workbook (for the crew's Pulled?/notes marks). It uploads a NEW file `FAT NM - Crew pull lists by priority (YYYY-MM-DD).xlsx` and never overwrites an existing one, then rebuilds `crew-list/` with `build/build_crew_list.py`.

The scan itself (reading the synced drive and copying uploads into parcel folders) still runs on JONDESK.
