# Data dictionary (all data synthetic)

## raw_transactions.xlsx / sheet `Raw_Transactions`
| Column | Type in raw | Notes |
|---|---|---|
| Transaction ID | text | T0001... may be duplicated |
| Date | mixed | real dates, `dd-mm-yyyy`, `yyyy/mm/dd`, `Mon dd, yyyy` |
| Segment | text | may be lower/upper case, padded, or abbreviated (BA/PAT/IA) |
| Department | text | aliases (e.g. "ops", "r & d"), blanks, "N/A" |
| Category | text | aliases, plus invalid values (Misc, Entertainment, Unknown, Gifts) |
| Vendor | text | synthetic ("Vendor E3") |
| Amount | mixed | number, "Rs-symbol + Indian-grouped" text, decimal text, negative, blank |

## Clean_Transactions (workbook)
Transaction ID, Date, Month No*, Month*, Segment, Department, Category, Vendor, Actual (Rs), Cost Centre ID*, Budget Line Exists*, Outlier Flag*  (*formula columns).

## Budget_Data
Month No, Month, Segment, Department, Category, Budget (Rs). One row per month per valid Segment x Department x Category line. Two lines are deliberately missing; the affected transactions are disclosed on `Unbudgeted_Spend`.

## Mappings
Cost centres (Segment x Department), master lists, and alias tables used for standardisation.

## Exceptions
Every raw row not carried into the clean table, with the reason.
