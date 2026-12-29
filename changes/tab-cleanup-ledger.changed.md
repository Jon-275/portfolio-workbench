**The model checks are on one sheet.** Cash_Flow had ten hidden columns that repeated the amounts on Checks. They are gone, and the income sources and unpaid bills now start in columns AD and AH, next to the rest of the cash flow. No figure changes. If you made formulas of your own that read Cash_Flow from column AD on, update them.

For maintainers:
- The ledger registry (`contracts/ledger_fields.json`, schema 5) has a `retired` list with the ten columns and the field of Checks that holds each value. All 222 fields of v1.7.0 and their saved cells are still compared. Snapshots and audit records keep the v1.7.0 column letters.
- The workbook has 468 ledger fields in place of 478, so a base result has 58,968 positions in place of 60,228.
- Planning Metrics B25 counts the results on Checks. The spending obligation check of Cash_Flow still counts in Reconciliation.
- The reader takes a plan from the v1.7.0 columns and from the present ones.
