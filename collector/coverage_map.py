"""Build the world map from the same semester inputs as the Excel routing report."""
import argparse
from collections import defaultdict
import json
from pathlib import Path

from .air_expansion_report import reachable
from .branch_scope import city_key
from .routing import SemesterRouter


MAP_MODES = {
    'air': ('Авиа', '#238636'),
    'rail': ('Поезд', '#0969da'),
    'bus': ('Автобус', '#bc4c00'),
}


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


def route_segments(start, end):
    lon1, lat1 = start
    lon2, lat2 = end
    if abs(lon2 - lon1) <= 180:
        return [[start, end]]
    # Cut at the antimeridian so a short connection does not span the map.
    boundary = 180 if lon1 > lon2 else -180
    wrapped_lon = lon2 + 2 * boundary
    if wrapped_lon == lon1:
        return [[start, [boundary, lat2]]]
    crossing_lat = lat1 + (lat2 - lat1) * (boundary - lon1) / (wrapped_lon - lon1)
    return [[start, [boundary, crossing_lat]], [[-boundary, crossing_lat], end]]


def route_features(coordinates, mapped_edges):
    connections = defaultdict(set)
    for origin, destination, mode in mapped_edges:
        connections[mode].add(tuple(sorted((origin, destination))))

    for mode, (title, color) in MAP_MODES.items():
        segments = [
            segment
            for origin, destination in sorted(connections[mode])
            for segment in route_segments(coordinates[origin], coordinates[destination])
        ]
        if segments:
            yield {
                'type': 'Feature',
                'geometry': {'type': 'MultiLineString', 'coordinates': segments},
                'properties': {'title': title, 'stroke': color, 'stroke-width': 2, 'stroke-opacity': 0.6},
            }


def main():
    parser = argparse.ArgumentParser(__doc__)
    parser.add_argument('--catalog', type=Path, default=Path('data/planning.json'))
    parser.add_argument('--report', type=Path, default=Path('data/route-coverage/routing.json'))
    parser.add_argument('--site', type=Path, default=Path('site/coverage'))
    parser.add_argument('--provider-cities', type=Path, help='Optional local Travelpayouts RU city directory')
    parser.add_argument('--readme', type=Path, help='Refresh the embedded GitHub map as well')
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
        mapped_edges = [(a, b, mode) for a, b, mode, *_ in result['edges'] if points[a] and points[b]]
        displayed = {row['origin'] for row in report['routes']} & visible
        displayed.update(cities[index] for a, b, _ in mapped_edges for index in (a, b))
        priced = reachable(edges, displayed, limit)
        features = list(route_features(points, mapped_edges))
        for city in sorted(displayed):
            outbound = priced[city]
            round_trip = sum(city in priced[other] for other in outbound)
            features.append({
                'type': 'Feature',
                'geometry': {'type': 'Point', 'coordinates': geography[city]},
                'properties': {
                    'title': city,
                    'description': f'Туда: {len(outbound)}. Туда и обратно: {round_trip}. '
                                   f'Других городов на карте: {len(displayed) - 1}.',
                    'marker-color': '#0969da' if round_trip else '#57606a',
                },
            })
        lines = [json.dumps(feature, ensure_ascii=False, separators=(',', ':')) for feature in features]
        geojson = '{"type":"FeatureCollection","features":[\n' + ',\n'.join(lines) + '\n]}'
        start, end = '<!-- coverage-map:start -->', '<!-- coverage-map:end -->'
        readme = args.readme.read_text(encoding='utf-8')
        before, rest = readme.split(start, 1)
        _, after = rest.split(end, 1)
        metadata = (
            f"Снимок `{report['snapshot_at'][:19]} UTC`. Семестр "
            f"`{report['months'][0]} — {report['months'][-1]}`. "
            f"Городов на карте — {len(displayed):,}.".replace(',', ' ')
        )
        block = f'{start}\n{metadata}\n\n```geojson\n{geojson}\n```\n{end}'
        args.readme.write_text(before + block + after, encoding='utf-8')


if __name__ == '__main__':
    main()
