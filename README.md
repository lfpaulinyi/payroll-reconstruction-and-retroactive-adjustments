# Payroll Reconstruction and Retroactive Adjustments

**Author of the original project: Luis Felipe Paulinyi**

I developed this VBA-based tool while working in the payroll area of the Brazilian Federal Revenue Service (COGEP), before the widespread availability of generative AI tools. Its purpose was to reconstruct historical remuneration and estimate differences resulting from retroactive changes in civil servants' career progression.

The original source workbook contained a universe of 827 employee entries and approximately 1.44 million rows across two large payroll-history worksheets. The program extracted selected pay components for individual employees, processed their payroll records chronologically, and compared recorded amounts with the remuneration implied by the relevant progression orders and historical pay tables.

## Computational approach

1. Extract the relevant payroll entries for each employee and build an individual calculation worksheet.
2. Convert month/year strings into dates and sort the records chronologically.
3. Consolidate selected earnings, reversals and deductions by reporting month.
4. Infer the grade and step associated with the recorded base pay using the historical remuneration table.
5. Determine the applicable grade and step from the retroactive progression order.
6. Reconstruct the expected remuneration, including applicable salary components, length-of-service supplements, vacation pay and year-end bonuses.
7. Compare amounts paid with amounts due. The historical workbook contains both monthly totals and an example of an aggregate difference calculation.

This is an administrative payroll reconciliation tool, rather than an implementation of an econometric estimation method. It demonstrates the translation of administrative rules into computational procedures, manipulation of large datasets in Excel and calculation of counterfactual amounts under a different pay schedule.

## Original code samples

| Source | Purpose |
| --- | --- |
| [HistoricalPayrollExtraction.bas](vba/historical/HistoricalPayrollExtraction.bas) | Employee selection, partitioned payroll-history lookup, pay-component filtering and individual worksheet generation. |
| [HistoricalRemunerationCalculation.bas](vba/historical/HistoricalRemunerationCalculation.bas) | Date conversion, monthly consolidation, pay-table and progression-order lookup, and computation of the amount paid and expected pay. |

These are archival portfolio editions of the original VBA routines. The control flow, calculations and original programming style have been retained. Comments have been translated into English; institutional filenames, worksheet names, pay-component codes, order identifiers and identifier-partition constants have been replaced with generic or fictitious values. Unused commented-out case exclusions and references to old filenames have been removed. Portuguese variable names are retained to preserve the original coding style. These source files are UTF-8 text for code review, not runnable modules against the demonstration workbook. They require the original-era workbook structure and data and have not been executed in Excel in this edition.

## Synthetic demonstration

[Download the clean demonstration workbook](workbook/Payroll_Reconstruction_Demo.xlsx).

The demo was prepared separately in December 2026 with AI assistance, using entirely fabricated records for two employees over four months. All employee IDs, dates, rates, pay components and progression orders are fictional. No actual employee records, historical pay-table values or original workbook objects or caches are included.

The workbook uses live Excel formulas and has four tabs:

- **Summary:** recorded pay, calculated pay and the difference by fictional employee.
- **Monthly:** monthly reconstruction of each selected pay component, with the recorded and corrected grades and the resulting difference.
- **Rates and Orders:** fictitious grading, salary and progression schedules.
- **Input:** editable fabricated payroll amounts.

![Summary of the synthetic demonstration](screenshots/summary.png)

The demonstration deliberately simplifies the historical methodology: an allowance is modeled as a scheduled amount, length-of-service pay is recalculated as a proportion of base pay, vacation supplement is modeled as one third of regular pay plus the service supplement when present, and the year-end bonus is modeled using base pay plus allowance. These are illustrative calculations, **not statutory rules or legal entitlement calculations**. Reversals reduce the comparison amount paid. The demo does not model taxes, interest, monetary correction, actual payroll systems or all edge cases in the original code.

### Reproducibility

Open the workbook in Excel. Adjust the amber input values or the fictional progression schedule to see monthly calculations and the aggregate difference update. The original VBA is not required to operate this workbook.

The accompanying [monthly results](sample-output/monthly-results.csv) and [summary](sample-output/summary.csv) contain the initial synthetic results as plain text. They were generated from the demonstration workbook and checked against independent decimal arithmetic. A sensitivity test confirmed that increasing a reversal by 20 increased the calculated aggregate difference by 20, and that restoring the input restored the original result. The Excel formula calculation was checked in the authoring environment; native execution of the historical VBA has not been verified.

## Authorship and disclosure

The historical VBA routines were developed by me in COGEP, before contemporary generative AI tools. AI assistance in the 2026 portfolio edition was limited to code extraction, translation, anonymization, documentation and creation of the separate synthetic demonstration and validation materials. The latter is not presented as original-era work.

No confidential payroll records are included. The historical code is a professional work sample and is not an official publication. No license for redistribution of institutional work is asserted. Publication or external sharing of the historical source remains subject to applicable institutional authorization.
