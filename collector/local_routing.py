"""Connect coordinates to the semester fare graph through road routes."""
import argparse
from collections import defaultdict
import csv
from dataclasses import dataclass
from itertools import product
import json
import math
from pathlib import Path
from urllib.parse import urlsplit

import requests

from .common import DATA_DIR, ROOT, env
from .planning import semester_months
from .routing import SemesterRouter, best_route


@dataclass(frozen=True)
class Point:
    lat: float
    lon: float

    def __post_init__(self):
        if not (-90 <= self.lat <= 90 and -180 <= self.lon <= 180):
            raise ValueError('Координаты вне WGS84')

    def osrm(self):
        return f'{self.lon:.7f},{self.lat:.7f}'

    def as_json(self):
        return [self.lat, self.lon]


@dataclass(frozen=True)
class Anchor:
    city: str
    road: dict | None = None


class RoadServiceError(RuntimeError):
    pass


class OsrmRoads:
    def __init__(self, base_url, session=None):
        url = urlsplit(base_url)
        if url.scheme not in ('http', 'https') or not url.hostname or url.query or url.fragment:
            raise ValueError('OSRM_URL должен содержать базовый HTTP(S)-адрес OSRM без параметров запроса')
        self.url = base_url.rstrip('/')
        self.session = session if session is not None else requests.Session()

    def route(self, start, end):
        coordinates = f'{start.osrm()};{end.osrm()}'
        try:
            response = self.session.get(
                f'{self.url}/route/v1/driving/{coordinates}',
                params={'overview': 'false', 'radiuses': '1000;1000'},
                timeout=12,
            )
            payload = response.json()
        except (requests.RequestException, ValueError) as error:
            raise RoadServiceError('OSRM недоступен или вернул некорректный ответ') from error

        if not isinstance(payload, dict):
            raise RoadServiceError('OSRM вернул некорректный ответ')
        if response.status_code in (200, 400) and payload.get('code') in ('NoRoute', 'NoSegment'):
            return None
        if response.status_code != 200 or payload.get('code') != 'Ok':
            raise RoadServiceError(f'OSRM не выполнил запрос (HTTP {response.status_code})')
        try:
            route = payload['routes'][0]
            metres, seconds = route['distance'], route['duration']
            if any(isinstance(number, bool) or not isinstance(number, (int, float))
                   or not math.isfinite(number) or number < 0 for number in (metres, seconds)):
                raise ValueError('Invalid OSRM distance or duration')
        except (IndexError, KeyError, TypeError, ValueError) as error:
            raise RoadServiceError('В ответе OSRM нет корректного расстояния и времени') from error
        return {
            'mode': 'car',
            'from': start.as_json(),
            'to': end.as_json(),
            'distance_m': metres,
            'duration_s': seconds,
            'price_rub': None,
            'source': 'OSRM / OpenStreetMap',
        }


def city_key(name):
    return name.strip().casefold().replace('ё', 'е')


def read_centres(path, catalog):
    references = defaultdict(set)
    with path.open(encoding='utf-8-sig', newline='') as source:
        for row in csv.DictReader(source):
            if row['lat'] and row['lon']:
                references[city_key(row['city'])].add((
                    row['country_code'], Point(float(row['lat']), float(row['lon'])),
                ))
    result = {}
    for name, country in catalog.get('city_countries', {}).items():
        matches = references[city_key(name)]
        points = {point for code, point in matches if not country or code == country}
        if len(points) == 1:
            result[name] = points.pop()
    return result


def km_between(a, b):
    lat_a, lat_b = math.radians(a.lat), math.radians(b.lat)
    lat_diff = lat_b - lat_a
    lon_diff = math.radians(b.lon - a.lon)
    chord = math.sin(lat_diff / 2)**2 + math.cos(lat_a) * math.cos(lat_b) * math.sin(lon_diff / 2)**2
    return 12742 * math.asin(math.sqrt(min(1, chord)))


def resolve(text, centres, cities):
    name_matches = [city for city in cities if city_key(city) == city_key(text)]
    if len(name_matches) == 1:
        name = name_matches[0]
        return name, centres.get(name)
    if len(name_matches) > 1:
        raise ValueError(f'Неоднозначное название города: {text}')
    try:
        lat, lon = (float(value.strip()) for value in text.split(','))
        return None, Point(lat, lon)
    except ValueError:
        raise ValueError(f'{text}: укажите город из каталога или координаты широта,долгота') from None


def access_anchors(name, point, hubs, centres, roads, *, departing, limit, max_km):
    anchors = [Anchor(name)] if name in hubs else []
    if point is None:
        return anchors, 0
    failures = 0
    candidates = sorted(
        (km_between(point, centre), city)
        for city, centre in centres.items() if city in hubs and city != name
    )
    for straight_km, city in candidates[:limit]:
        if straight_km > max_km:
            break
        if roads is None:
            raise RoadServiceError('Укажите OSRM_URL для расчёта автомобильного участка')
        centre = centres[city]
        start, end = (point, centre) if departing else (centre, point)
        try:
            road = roads.route(start, end)
        except RoadServiceError:
            failures += 1
            continue
        if road is not None and road['distance_m'] <= max_km * 1000:
            anchors.append(Anchor(city, road))
    return anchors, failures


def plan_with_access(edges, centres, origin, destination, preferences, roads=None, *, limit=5, max_km=120):
    if not 1 <= limit <= 20 or not math.isfinite(max_km) or max_km <= 0:
        raise ValueError('Нужно от 1 до 20 кандидатов и положительный радиус, км')
    edges = [edge for edge in edges if edge['mode'] in preferences]
    outgoing = {edge['origin'] for edge in edges}
    incoming = {edge['destination'] for edge in edges}
    cities = outgoing | incoming | centres.keys()
    start, start_point = resolve(origin, centres, cities)
    end, end_point = resolve(destination, centres, cities)
    if (start is not None and start == end) or (start is None and end is None and start_point == end_point):
        raise ValueError('Укажите разные точки отправления и назначения')

    if start in outgoing and end in incoming:
        route = best_route(edges, start, end, preferences)
        if route['status'] == 'ok':
            return outcome(Anchor(start), Anchor(end), route)

    starts, start_failures = access_anchors(
        start, start_point, outgoing, centres, roads, departing=True, limit=limit, max_km=max_km,
    )
    ends, end_failures = access_anchors(
        end, end_point, incoming, centres, roads, departing=False, limit=limit, max_km=max_km,
    )
    failures = start_failures + end_failures

    def rank(pair):
        a, b = pair
        local = [anchor.road for anchor in pair if anchor.road]
        return (
            sum(road['distance_m'] for road in local),
            sum(road['duration_s'] for road in local),
            a.city, b.city,
        )

    for a, b in sorted(product(starts, ends), key=rank):
        if a.city == b.city:
            if a.road or b.road:
                return outcome(a, b, None, osrm_failures=failures)
            continue
        route = best_route(edges, a.city, b.city, preferences)
        if route['status'] == 'ok':
            return outcome(a, b, route, osrm_failures=failures)
    if failures:
        raise RoadServiceError(f'Поиск маршрута не завершён: OSRM не проверил участков — {failures}')
    return {
        'status': 'no_priced_path_within_scope',
        'total_rub': None,
        'origin_candidates': len(starts),
        'destination_candidates': len(ends),
        'reason': 'В пределах проверенных узлов и фильтров семестра подходящая связка не найдена',
    }


def outcome(start, end, intercity, *, osrm_failures=0):
    local = bool(start.road or end.road)
    tickets = intercity['price'] if intercity else None
    result = {
        'status': 'partial_cost' if local else 'priced_tickets',
        'origin_hub': start.city,
        'destination_hub': end.city,
        'first_mile': start.road,
        'intercity': intercity,
        'last_mile': end.road,
        'ticket_subtotal_rub': tickets,
        'total_rub': None if local else tickets,
        'note': 'Узел для подъезда — центр города. Стоимость автомобильных участков не рассчитана.' if local else None,
    }
    if osrm_failures:
        result['warnings'] = [f'Маршрут выбран среди проверенных узлов. Ошибок OSRM — {osrm_failures}.']
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('origin', help='Город или координаты широта,долгота')
    parser.add_argument('destination', help='Город или координаты широта,долгота')
    parser.add_argument('--launch', type=int, required=True, help='Год запуска')
    parser.add_argument('--cohort', type=int, default=1)
    parser.add_argument('--semester', type=int, required=True)
    parser.add_argument('--preferences', nargs='+', choices=('rail', 'air', 'bus'), default=['rail', 'air', 'bus'])
    parser.add_argument('--rail-classes', nargs='+', default=['coupe'])
    parser.add_argument('--baggage', action='store_true')
    parser.add_argument('--allowance-ru', type=float)
    parser.add_argument('--allowance-ab', type=float)
    parser.add_argument('--candidates', type=int, default=5)
    parser.add_argument('--max-access-km', type=float, default=120)
    parser.add_argument('--catalog', type=Path, default=DATA_DIR / 'planning.json')
    parser.add_argument('--centres', type=Path, default=ROOT / 'collector' / 'cities.csv')
    args = parser.parse_args()
    if len(set(args.preferences)) != len(args.preferences):
        parser.error('Виды транспорта не должны повторяться')
    try:
        catalog = json.loads(args.catalog.read_text(encoding='utf-8'))
        centres = read_centres(args.centres, catalog)
        months = semester_months(args.launch, args.cohort, args.semester)
        edges = SemesterRouter(catalog).edges(
            months, baggage=args.baggage, allowance_ru=args.allowance_ru,
            allowance_ab=args.allowance_ab, rail_classes=args.rail_classes,
        )
        url = env('OSRM_URL')
        plan = plan_with_access(
            edges, centres, args.origin, args.destination, args.preferences,
            OsrmRoads(url) if url else None, limit=args.candidates, max_km=args.max_access_km,
        )
    except (OSError, ValueError, RoadServiceError) as error:
        parser.exit(2, f'{error}\n')
    print(json.dumps(dict(plan, months=months, snapshot_at=catalog['retrieved_at']), ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
