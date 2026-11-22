"""Convert a RadioID user dump to the four-column OpenGD77 CSV."""

import argparse
import csv
from datetime import datetime
import re
from pathlib import Path
from tempfile import NamedTemporaryFile


US_STATES = {
    "Alabama": "AL",
    "Alaska": "AK",
    "Arizona": "AZ",
    "Arkansas": "AR",
    "California": "CA",
    "Colorado": "CO",
    "Connecticut": "CT",
    "District of Columbia": "DC",
    "District Of Columbia": "DC",
    "Delaware": "DE",
    "Florida": "FL",
    "Georgia": "GA",
    "Hawaii": "HI",
    "Idaho": "ID",
    "Illinois": "IL",
    "Indiana": "IN",
    "Iowa": "IA",
    "Kansas": "KS",
    "Kentucky": "KY",
    "Louisiana": "LA",
    "Maine": "ME",
    "Maryland": "MD",
    "Massachusetts": "MA",
    "Michigan": "MI",
    "Minnesota": "MN",
    "Mississippi": "MS",
    "Missouri": "MO",
    "Montana": "MT",
    "Nebraska": "NE",
    "Nevada": "NV",
    "New Hampshire": "NH",
    "New Jersey": "NJ",
    "New Mexico": "NM",
    "New York": "NY",
    "North Carolina": "NC",
    "North Dakota": "ND",
    "Ohio": "OH",
    "Oklahoma": "OK",
    "Oregon": "OR",
    "Pennsylvania": "PA",
    "Rhode Island": "RI",
    "South Carolina": "SC",
    "South Dakota": "SD",
    "Tennessee": "TN",
    "Texas": "TX",
    "Utah": "UT",
    "Vermont": "VT",
    "Virginia": "VA",
    "Washington": "WA",
    "West Virginia": "WV",
    "Wisconsin": "WI",
    "Wyoming": "WY",
}

CANADIAN_PROVINCES = {
    "Alberta": "AB",
    "British Columbia": "BC",
    "Manitoba": "MB",
    "New Brunswick": "NB",
    "Newfoundland": "NL",
    "Nova Scotia": "NS",
    "Ontario": "ON",
    "Prince Edward Island": "PE",
    "Quebec": "QC",
    "Saskatchewan": "SK",
    "Northern Territories": "NT",
    "Nunavut": "NU",
    "Yukon": "YT",
}

COUNTRY_NAMES = {
    "United Kingdom": "GB",
    "Korea Republic of": "Korea",
    "Argentina Republic": "Argentina",
}
COUNTRY_ONLY = {
    "Bosnia and Hercegovina": "Bosnia.Hercegovina",
    "U.S. Virgin Islands": "U.S.Virgin.Islands",
    "Trinidad and Tobago": "Trinidad and Tobago",
}
OUTPUT_COLUMNS = ("RADIO_ID", "CALLSIGN", "FIRST_NAME", "QTH")
INPUT_COLUMNS = {"RADIO_ID", "CALLSIGN", "FIRST_NAME", "CITY", "STATE", "COUNTRY"}
EXCEL_NUMBER = re.compile(
    r"[+-]?\$?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)"
    r"(?:[Ee][+-]?\d+|%)?"
)
EXCEL_DATE_FORMATS = ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%m-%d-%Y")


def clean(value):
    return "" if value.casefold() == "none" else value


def text_field(value, invalid):
    value = clean(value)
    stripped = value.strip()
    # Excel's CSV import can interpret a field as a number, Boolean, or date.
    if EXCEL_NUMBER.fullmatch(stripped) or stripped.upper() in {"TRUE", "FALSE"}:
        return invalid
    for date_format in EXCEL_DATE_FORMATS if "/" in stripped or "-" in stripped else ():
        try:
            datetime.strptime(stripped, date_format)
        except ValueError:
            continue
        return invalid
    return value


def display_length(value):
    return len(value.encode("utf-16-le")) // 2


def display_prefix(value, limit):
    return value.encode("utf-16-le")[: limit * 2].decode("utf-16-le", errors="ignore")


def format_qth(city, state, country):
    if country == "United States":
        state = US_STATES.get(state, state)
        return f"{display_prefix(city, 18)}.{state}" if city else state
    if country == "Canada":
        state = CANADIAN_PROVINCES.get(state, state)
        region = f"{state}.CAN"
        return f"{display_prefix(city, 14)}.{region}" if city else region
    if country == "Thailand":
        state = "Ayutthaya" if state == "Phra Nakhon Si Ayutthaya" else state
        return f"{state}.TH" if state else "TH"
    if country == "United Arab Emirates":
        region = state or display_prefix(city, 17)
        return f"{region}.UAE" if region else "UAE"
    if country in COUNTRY_ONLY:
        return COUNTRY_ONLY[country]

    country = COUNTRY_NAMES.get(country, country)
    for locations in ((city, state), (city,), (state,)):
        candidate = ".".join((*locations, country))
        if all(locations) and display_length(candidate) <= 21:
            return candidate
    return country


def convert(source, output):
    reader = csv.DictReader(source, strict=True)
    header = reader.fieldnames or []
    if len(set(header)) != len(header) or not INPUT_COLUMNS.issubset(header):
        raise ValueError("RadioID CSV has missing or duplicate column names")

    writer = csv.writer(output)
    writer.writerow(OUTPUT_COLUMNS)
    count = 0
    for row in reader:
        if None in row or None in row.values() or not re.fullmatch(r"[0-9]+", row["RADIO_ID"]):
            raise ValueError(f"Invalid RadioID CSV record at line {reader.line_num}")

        name = display_prefix(text_field(row["FIRST_NAME"], "Inv.F.Name"), 21)
        city = text_field(row["CITY"], "Inv.City")
        state = clean(row["STATE"])
        if state.casefold() == "all regions":
            state = ""
        qth = format_qth(city, state, clean(row["COUNTRY"])).replace(" ", ".")
        writer.writerow((row["RADIO_ID"], row["CALLSIGN"], name, qth))
        count += 1

    if not count:
        raise ValueError("RadioID CSV contains no records")
    return count


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="Downloaded RadioID CSV")
    parser.add_argument("output", type=Path, help="Destination for the converted CSV")
    args = parser.parse_args()
    if args.input.resolve() == args.output.resolve():
        parser.error("input and output paths must differ")

    pending = None
    try:
        with args.input.open(encoding="utf-8-sig", newline="") as source:
            with NamedTemporaryFile(
                mode="w", encoding="utf-8", newline="", dir=args.output.parent, delete=False
            ) as output:
                pending = Path(output.name)
                count = convert(source, output)
        pending.replace(args.output)
    except (OSError, ValueError, csv.Error) as error:
        parser.exit(1, f"Conversion failed: {error}\n")
    finally:
        if pending is not None:
            pending.unlink(missing_ok=True)

    print(f"Converted {count:,} RadioID records")


if __name__ == "__main__":
    main()
