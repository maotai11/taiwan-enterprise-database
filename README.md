# Taiwan Enterprise Database

Python tool for downloading Taiwan enterprise registry data from the Ministry of Economic Affairs GCIS Open Data API, exporting it to Excel, and regenerating the workbook on demand.

## Files

- `taiwan_enterprise_database_builder.py`: main tool
- `update_data.py`: rerun full download and overwrite Excel
- `test_taiwan_enterprise_database_builder.py`: unit tests
- `taiwan_enterprise_database.xlsx`: generated workbook

## Usage

```bash
python taiwan_enterprise_database_builder.py build
python update_data.py
```

Default Excel output path:

`C:\Users\LIN\taiwan-enterprise-database\taiwan_enterprise_database.xlsx`

## Notes

- The GCIS API may change endpoint behavior or require filters on some datasets.
- Re-running `update_data.py` will download fresh data and overwrite the Excel workbook.
