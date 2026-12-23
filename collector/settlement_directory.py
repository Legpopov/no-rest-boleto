"""Build sharded offline settlement lookups from GeoNames (CC BY 4.0)."""
from __future__ import annotations

import argparse
from collections import defaultdict
from pathlib import Path
import re
from zipfile import ZipFile


def key(text: str) -> str:
    return " ".join(text.lower().replace("ё", "е").replace("_", " ").split())


def shard(text: str) -> int:
    encoded = text.encode("utf-16-le")
    index = 0
    for offset in range(0, len(encoded), 2):
        index = (31 * index + encoded[offset] + 256 * encoded[offset + 1]) % 1024
    return index


def rows(archive: Path):
    with ZipFile(archive) as source:
        member = next(name for name in source.namelist()
                      if re.fullmatch(r"(allCountries|[A-Z]{2})\.txt", name))
        with source.open(member) as stream:
            for line in stream:
                row = line.decode("utf-8").rstrip("\r\n").split("\t")
                if len(row) == 19:
                    yield row


def aliases(row):
    return {alias for item in (row[1], row[2], *row[3].split(","))
            if (alias := key(item)) and len(alias) <= 240}


def flush(directory, prefix, buckets):
    for part, lines in buckets.items():
        with (directory / f"{prefix}-{part:04}.tsv").open("a", encoding="utf-8", newline="\n") as target:
            target.writelines(lines)
    buckets.clear()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archive", type=Path)
    parser.add_argument("--out", type=Path, required=True)
    options = parser.parse_args()
    output = options.out
    output.mkdir()
    points, regions = defaultdict(list), defaultdict(list)
    point_count = alias_count = 0
    ignored = {"PPLQ", "PPLH", "PPLW"}
    sovereign = {"PCLI", "PCLD", "PCLF", "PCLS", "PCL", "TERR"}

    for row in rows(options.archive):
        country = row[8]
        if not re.fullmatch(r"[A-Z]{2}", country):
            continue
        region = f"{country}.{row[10]}"
        if row[7] == "ADM1":
            for alias in sorted(aliases(row)):
                regions[shard(alias)].append(f"{alias}\t{region}\n")
        elif row[7] in sovereign:
            for alias in sorted(aliases(row) | {country.lower()}):
                regions[shard(alias)].append(f"{alias}\t{country}\n")
        if row[6] != "P" or row[7] in ignored:
            continue
        point_count += 1
        for alias in sorted(aliases(row)):
            points[shard(alias)].append(f"{alias}\t{region}\t{row[4]}\t{row[5]}\t{country}\t{row[0]}\n")
            alias_count += 1
        if point_count % 200_000 == 0:
            flush(output, "p", points)
    flush(output, "p", points)
    flush(output, "r", regions)
    (output / "SOURCE.txt").write_text(
        f"GeoNames geographical database\nhttps://www.geonames.org/export/\n"
        f"Creative Commons Attribution 4.0\nhttps://creativecommons.org/licenses/by/4.0/\n"
        f"Input: {options.archive.name}\n{point_count} populated places; {alias_count} lookup entries.\n"
        "Coordinates and place identifiers originate from GeoNames. Converted to indexed UTF-8 lookup tables.\n",
        encoding="utf-8",
    )
    print(point_count, "populated places;", alias_count, "lookup entries", flush=True)


if __name__ == "__main__":
    main()
