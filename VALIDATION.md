# Validation — 2 December 2026

- **56 automated tests passed**: extraction, mapping, currency rates, history,
  CLI safeguards, template structure, and all four quarters including 2027 Q1.
- **28 workbook recalculation checks passed**, with no detected formula errors.
  Changes to a monthly flow, current FX and retained stock propagate to the
  expected summaries. Native Excel charts and editable inputs were preserved.
- **10 supplied workbooks → 12 country records**, with zero file-extraction
  errors in the isolated sample run, including Brazil XLSB.
- **3,430 KPI cells** matched full-workbook versus Base-only calculation across
  Austria, Belgium, France, Germany, Spain and Nordics. Numeric tolerance:
  absolute 1e-8 / relative 1e-12. Independent Austria KPI_3 is excluded from that
  parity claim because it is not calculable from Base.
- Synthetic tests include a Nordic record after physical row 16638, missing or
  formula EUR amounts without Parameters, 2027 vintages alongside 2018 records,
  wrong-quarter FX, duplicate countries and unsupported UK Base-only rules.
- Hashes of the supplied country files were unchanged after testing.
- The shipped historical store still equals a fresh migration of the earlier
  history; the truncated samples did not replace historical figures.
- The CORE stock/flow, NON CORE, France, South Africa, Brazil and historical
  indicator views were rendered and visually reviewed.

These are structural/calculation checks, not a claim that the shortened sample
figures are production totals. The Q3 example uses the previous reporting
history. Known limitations and source-formula quirks are documented in README.
UK/Portugal Base rules still require their full reference templates; independent
manual values such as Austria KPI_3 and Nordic CST must be supplied separately.

`validation/` contains the numeric check results and parity summary. The full
customer-level source workbooks are intentionally not included in this project.
