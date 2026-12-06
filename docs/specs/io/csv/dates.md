# Dates in delimited text

## Observations

| Behaviour | Test |
| --- | --- |
| A field `YYYY-MM-DD`, optionally followed by `T` or `t` and `hh:mm:ss` with an optional fraction after `.` or `,`, between ASCII spaces, is a serial number even when special numbers are not detected. The year has four or five digits, an optional minus sign and a value from -32767 to 32767 other than 0. There are no offsets, and the hour has two digits. | `iso_dates` in `sheetrs-csv` |
| Dates up to 1582-10-04 are dates of the Julian calendar and the days run on to 1582-10-15, so 5 to 14 October 1582 do not exist; a year before 1 counts as in the calendar without a year 0. Whether February has 29 days follows the Gregorian rule in both calendars. | `iso_dates` in `sheetrs-csv` |
| Hour 24 stands for midnight at the end of the day and takes no minutes, seconds or fraction. | `iso_dates` in `sheetrs-csv` |

## Decision: 29 February 1900

A field `1900-02-29` (and `2/29/1900` with special numbers detected), a day that only the date system of 1900 of other
programs counts, is text, as the oracle reads it; `2/28/1900` is 60 and `1900-03-01` is 61
(`fields_of_29_february_1900_are_text` in `sheetrs-csv`, and the same fields in `iso_dates` and
`special_numbers`, which compare them with the oracle). The fields of these days were taken from what the
oracle gives and not derived from a rule of its own; the maintainer accepted it as it is on 2026-12-06, so these
fields stay text and are no open defect.

## Open defects

None known.
