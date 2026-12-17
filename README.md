# BUY PLAN - OTB

Streamlit application for Regular and Winter Buy Plan, Open-to-Buy (OTB), stock visibility, fill rate and pending PO reporting.

## Starting Month

- Default: December 2026.
- Use **Starting Month Change Option** in the sidebar to select any month from December 2026 to December 2028.
- The three-month BP window includes the selected month and the next two months.

| Starting month | Monthly BP column | Three-month BP column |
| --- | --- | --- |
| December 2026 | BP_DEC-26 | BP_DJF |
| January 2027 | BP_JAN-27 | BP_JFM |
| February 2027 | BP_FEB-27 | BP_FMA |

Ensure the corresponding BP columns exist in the source workbook. The Winter seasonal BP column remains BP_WINTER.

## Project files

- `app.py` - Streamlit application.
- `requirements.txt` - Python dependencies.
- `README.md` - Setup and usage instructions.

## Local installation (Windows)

Python 3.11 or 3.12 is recommended. Open Command Prompt in the project folder and run:

```bat
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

Open the local URL displayed in the terminal (normally http://localhost:8501).

## Streamlit Community Cloud deployment

1. Upload app.py, requirements.txt and README.md to the same GitHub repository folder.
2. Open https://share.streamlit.io/ and create or update your app using that repository.
3. Set the main file path to app.py and select Python 3.11 or 3.12 if available.
4. Deploy or reboot the app after updating the files.

The Windows-only pywin32 dependency is automatically skipped on Linux. Standard Excel exports work without Microsoft Excel Desktop.

## Input files

Supported formats: XLSX, XLS and XLSB.

| File | Purpose |
| --- | --- |
| GM_PRPO / Buy Plan | Required; Regular and Winter source data |
| PO Pending | Pending purchase orders |
| Schedule Date / Delivery Date | PO delivery schedule |
| GRC Report | Goods receipts for selected starting month |
| TNA Qty | Optional TNA quantities |
| Current PPO | Optional current pending PO quantities |

The Buy Plan workbook should contain REGULAR DATA and WINTER DATA sheets (or supported alternative names REGULAR, OTB-REGULAR, WINTER, OTB-WINTER).

## Usage

1. Select the starting month in the sidebar.
2. Upload the source files.
3. Click Generate BUY PLAN - OTB.
4. Review the dashboard and Regular/Winter reports; apply filters as needed.
5. Download the required Excel outputs from the Downloads tab.
6. After changing the starting month or input files, click Generate again before reviewing or downloading results.

GRC is filtered to the selected starting month. Monthly pending PO quantities include scheduled deliveries before the first day of the following month, including earlier pending deliveries.

## Excel outputs

Standard Excel downloads are available on Windows and Streamlit Cloud. Calculated OTB workbooks contain base data and calculated output. Live Excel Pivot exports require Windows, installed Microsoft Excel Desktop and pywin32; they are not available on Linux/Streamlit Cloud.

## Troubleshooting

- Missing BP fields: check the selected month and source workbook column names.
- Excel reading errors: reinstall dependencies using requirements.txt and verify the workbook format.
- Live Pivot unavailable: use standard Excel exports or run locally on Windows with Excel Desktop.
- After a month change: regenerate the report before exporting.

## Validation note

Dependency ranges are recommended compatibility ranges, not a fully tested environment lockfile. Validate with your actual input workbooks before production use.


## Regular monthly BP columns
Regular input must include all three selected monthly BP fields (e.g. BP_DEC-26, BP_JAN-27, BP_FEB-27). All three are retained in regular exports and Live Pivot. Missing monthly fields trigger a validation error rather than silently exporting zero. Existing cumulative BP and Winter logic are unchanged.

BP_WINTER is retained only in Winter reports and excluded from Regular DATA, OTB and Live Pivot outputs.
