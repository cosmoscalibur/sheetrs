#!/usr/bin/env python3
"""Writes what LibreOffice knows of locales, as JSON, through `com.sun.star.i18n.LocaleData`.

`dump_locale.py <output> <tag>...`: for each tag (`es-CO`), the separators, the symbols of time, the currency,
the names of the months and the days of its Gregorian calendar and the patterns that a date is accepted in.
"""

import importlib.util
import json
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

import uno


def dump(service, formats, tag):
    language, country = tag.split("-")
    locale = uno.createUnoStruct("com.sun.star.lang.Locale")
    locale.Language, locale.Country = language, country
    item = service.getLocaleItem(locale)
    currencies = service.getAllCurrencies(locale)
    default = next((c for c in currencies if c.Default), currencies[0])
    calendars = service.getAllCalendars(locale)
    gregorian = next(c for c in calendars if c.Name == "gregorian")
    codes = {}
    for name, kind in (("date_short", 2), ("date_long", 3), ("time", 4), ("currency", 8), ("number", 1)):
        key = formats.getStandardFormat(kind, locale)
        codes[name] = formats.getByKey(key).FormatString
    return {
        "tag": tag,
        "standard_formats": codes,
        "decimal": item.decimalSeparator,
        "group": item.thousandSeparator,
        "list": item.listSeparator,
        "date_separator": item.dateSeparator,
        "time_separator": item.timeSeparator,
        "time_100sec_separator": item.time100SecSeparator,
        "am": item.timeAM,
        "pm": item.timePM,
        "long_date_day_of_week_separator": item.LongDateDayOfWeekSeparator,
        "long_date_day_separator": item.LongDateDaySeparator,
        "long_date_month_separator": item.LongDateMonthSeparator,
        "long_date_year_separator": item.LongDateYearSeparator,
        "measurement": item.measurementSystem,
        "quotation_start": item.quotationStart,
        "quotation_end": item.quotationEnd,
        "currency": {
            "symbol": default.Symbol,
            "bank_symbol": default.BankSymbol,
            "decimals": default.DecimalPlaces,
        },
        "months_wide": [m.FullName for m in gregorian.Months],
        "months_abbr": [m.AbbrevName for m in gregorian.Months],
        "days_wide": [d.FullName for d in gregorian.Days],
        "days_abbr": [d.AbbrevName for d in gregorian.Days],
        "days_order": [d.ID for d in gregorian.Days],
        "start_of_week": gregorian.StartOfWeek,
        "minimum_days_in_first_week": gregorian.MinimumNumberOfDaysForFirstWeek,
        "date_acceptance_patterns": list(service.getDateAcceptancePatterns(locale)),
    }


def main():
    output, *tags = sys.argv[1:]
    work = Path(tempfile.mkdtemp(prefix="dumploc_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        service = context.ServiceManager.createInstanceWithContext("com.sun.star.i18n.LocaleData", context)
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        document = oracle.new_document(desktop)
        formats = document.NumberFormats
        data = [dump(service, formats, tag) for tag in tags]
        document.close(True)
        Path(output).write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
