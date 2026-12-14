# Dates in the model

Serial day numbers shared by every format.

## Observations

| Behaviour | Test |
| --- | --- |
| A serial number counts days from 1899-12-30, or from 1904-01-01 in the 1904 system; the zero can be any date in a format that lets the file choose it. | `date_cells_follow_date_system_flag` in `sheetrs-xlsx` and `dates_follow_the_null_date_as_the_oracle_reads_them` in `sheetrs-ods` |
| The days between two dates are the days of the proleptic Gregorian calendar, with no 29 February 1900 to skip. | `dates_follow_the_null_date_as_the_oracle_reads_them` in `sheetrs-ods` |

A date before year 1 has a serial number that depends on the format that holds it, because each reader goes through a different path of `LibreOffice` (`observe_dates.py`, `xlsx_dates_before_year_one.tsv`, `xlsx_jan1_years_before_one.tsv`, `ods_dates_before_year_one.tsv`, 1 855 dates):

| Behaviour | Test |
| --- | --- |
| An ODS `office:date-value` counts a year before 1 without a year 0 (`-0001` is the year before year 1) and gives the serial of the astronomical calendar of the year that follows the number in the file; 29 February is accepted in the years that precede a leap year. Every date of the observations (-32768 to 5, every year from -700 to -1 for 1 January) is reproduced. | `dates_before_year_one_are_read_as_the_office_reads_them` in `sheetrs-io` |
| An XLSX cell of type `d` goes through the date class of the office, which before year 1 is not a calendar. The days of a year count with truncated divisions, `year*365 + q(year,4) - q(year,100) + q(year,400)` for the year before the date, where `q` is the truncated quotient less one for a negative year closer to zero than the divisor (`-3` and `-2` for 4, `-99` to `-1` for 100, `-399` to `-1` for 400), and the days of February count by the leap years of those divisions (multiples of 4 by their truncated remainders), but the 29th is accepted in the years that precede a multiple of 4 (`-0001-02-29` has the day of 1 March, `-0004-02-29` is refused with the value 0). `serial_of_office_date` of `DateSystem` is that rule and reproduces every date of the observations. | same, and `office_dates_before_year_one_count_negative_serials` in `sheetrs-core` |

The serial of the 29th that is accepted equals the one of 1 March, and a date that is refused is the value 0, as the oracle gives it. A year other than 0 from -32768 to 32767 is a date; the astronomical calendar of the model (`serial_of_date`) stays for the dates that come from another path, such as the formulas.

## Open defects

None known.
