# Attribution No Sigma

Local rebuild of the Daily Tracking Difference report without using the legacy Sigma attribution report tables.

## Included

- `tracking_difference_no_sigma.py` - main report builder.
- `Daily_Tracking_Difference_Master_Template.xlsx` - Excel template used for output formatting/formulas.
- `ticker_attribute_map.csv` - fixed report universe and fund attributes.
- `tracking_difference_index_map.csv` - fund-to-index mapping for index return lookups/fallbacks.

## Notes

The script does not read `PROD.SIGMA.PM_ATTRIBUTION_REPORT` or `PROD.SIGMA.PM_ATTRIBUTION_FACTORS`.
It still uses the approved Snowflake index reference tables first, with Bloomberg as fallback for missing indexes:

- `PROD.SIGMA.PM_CONSOLIDATED_INDEX_VALUES_US`
- `PROD.SIGMA.PM_CONSOLIDATED_INDEX_CLOSE`

