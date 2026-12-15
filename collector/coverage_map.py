"""Build the world map from the same semester inputs as the Excel routing report."""
import argparse
from collections import defaultdict
import json
from pathlib import Path

from .branch_scope import city_key
from .routing import SemesterRouter


def read(path):
    return json.loads(path.read_text(encoding='utf-8'))


def add_coordinates(geography, city_countries, provider):
    by_name = defaultdict(set)
    for row in provider:
        point = row.get('coordinates') or {}
        lon, lat = point.get('lon'), point.get('lat')
        if not isinstance(lon, (int, float)) or not isinstance(lat, (int, float)):
            continue
        if -180 <= lon <= 180 and -90 <= lat <= 90:
            key = city_key(row['name']), row['country_code']
            by_name[key].add((lon, lat))
    for city, country in city_countries.items():
        suffix = f' ({country})'
        matches = by_name[city_key(city.removesuffix(suffix)), country]
        if city not in geography and len(matches) == 1:
            geography[city] = list(next(iter(matches)))


def main():
    parser = argparse.ArgumentParser(__doc__)
    parser.add_argument('--catalog', type=Path, default=Path('data/planning.json'))
    parser.add_argument('--report', type=Path, default=Path('data/route-coverage/routing.json'))
    parser.add_argument('--site', type=Path, default=Path('site/coverage'))
    parser.add_argument('--provider-cities', type=Path, help='Optional local Travelpayouts RU city directory')
    parser.add_argument('--readme', type=Path, help='Refresh the coverage counts in the README')
    args = parser.parse_args()
    catalog, report = read(args.catalog), read(args.report)
    if catalog['retrieved_at'] != report['snapshot_at']:
        raise ValueError('Rebuild routing_report before generating the map')
    coordinates = args.site / 'coordinates.json'
    geography = read(coordinates)
    if args.provider_cities:
        add_coordinates(geography, catalog['city_countries'], read(args.provider_cities))
        coordinates.write_text(
            json.dumps(geography, ensure_ascii=False, sort_keys=True, separators=(',', ':')) + '\n',
            encoding='utf-8',
        )
    visible = set(geography) & set(catalog['cities'])
    if not visible:
        raise ValueError('No map coordinates match the catalog')
    edges = SemesterRouter(catalog).edges(
        report['months'], baggage=report['baggage'], rail_classes=report['rail_classes'],
    )
    limit = report['max_known_transfers']
    cities = sorted(set(catalog['cities']))
    city_id = {city: index for index, city in enumerate(cities)}
    result = {
        'snapshot_at': report['snapshot_at'],
        'months': report['months'],
        'preferences': report['preferences'],
        'max_transfers': limit,
        'rail_classes': report['rail_classes'],
        'baggage': report['baggage'],
        'cities': cities,
        'coordinates': [geography.get(city) for city in cities],
        'edges': [
            [city_id[edge['origin']], city_id[edge['destination']], edge['mode'],
             round(edge['price'] * 100), edge['transfers'], edge['transfers_unknown']]
            for edge in edges if edge['transfers'] <= limit
        ],
    }
    (args.site / 'graph.json').write_text(
        json.dumps(result, ensure_ascii=False, separators=(',', ':')) + '\n', encoding='utf-8',
    )
    if args.readme:
        points = result['coordinates']
        mapped_edges = sum(1 for a, b, *_ in result['edges'] if points[a] and points[b])
        start, end = '<!-- coverage-map:start -->', '<!-- coverage-map:end -->'
        readme = args.readme.read_text(encoding='utf-8')
        before, rest = readme.split(start, 1)
        _, after = rest.split(end, 1)
        counts = report['counts']
        metadata = (
            f"Снимок `{report['snapshot_at'][:19]} UTC`. Семестр "
            f"`{report['months'][0]} — {report['months'][-1]}`. "
            f"Города — {len(cities):_} в каталоге и {len(visible):_} с координатами на карте. "
            f"Направленные ценовые участки на весь семестр — {mapped_edges:_}.\n\n"
            f"В проверяемом контуре оценка найдена для {counts.get('priced_path', 0):_} "
            f"из {counts.get('requested', 0):_} направленных пар. "
            f"Из них одним билетом — {counts.get('direct_complete_semester', 0):_}."
        ).replace('_', ' ')
        block = f'{start}\n{metadata}\n{end}'
        args.readme.write_text(before + block + after, encoding='utf-8')


if __name__ == '__main__':
    main()
