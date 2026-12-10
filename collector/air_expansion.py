"""Collect directional fares from uncovered cities to established hubs."""
from argparse import ArgumentParser
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
import hashlib
import json
from pathlib import Path
import re
import threading

from .branch_scope import endpoints, with_air_destinations
from .common import DATA_DIR, env
from .planning import semester_months
from .planning_air import URL, normalize
from .planning_air_extra import URL as PERIOD_URL, normalize as normalize_period
from .routing import SemesterRouter
from .surface import ReceiptSession, now

SNAPSHOT = DATA_DIR / 'air-current' / 'expanded-origins.json'


def scope(registry, edges, hub_limit=12, preferred_hubs=()):
    outgoing, incoming = Counter(), Counter()
    for edge in edges:
        outgoing[edge['origin']] += 1
        incoming[edge['destination']] += 1
    cities = sorted(outgoing.keys() | incoming.keys())
    codes = {city: endpoint['iata'] for city, endpoint in registry.items()
             if re.fullmatch('[A-Z]{3}', endpoint.get('iata', ''))}
    origins = {city: codes[city] for city in cities if not outgoing[city] and city in codes}
    unresolved = [city for city in cities if not outgoing[city] and city not in codes]
    candidates = sorted(
        (city for city in outgoing.keys() & incoming.keys() if city in codes),
        key=lambda city: (codes[city] not in preferred_hubs, -min(outgoing[city], incoming[city]), city),
    )
    hubs = {city: codes[city] for city in candidates[:hub_limit]}
    if origins and not hubs:
        raise ValueError('No bidirectionally connected IATA hubs in the baseline')
    return dict(cities=cities, origins=origins, hubs=hubs, unresolved=unresolved)


def collect(session, token, origin, month, hubs, source=URL, *, direct_only=False):
    result = dict(origin=origin, month=month, checked_at=now(), source=source, status='ok')
    quotes = []
    start = len(session.receipts)
    try:
        for page in range(1, 21):
            parameters = dict(origin=origin, one_way='true', market='ru', currency='rub',
                              sorting='route', limit=1000, page=page)
            if source == PERIOD_URL:
                parameters.update(beginning_of_period=month + '-01', period_type='month',
                                  group_by='directions', show_to_affiliates='false')
                parse = normalize_period
            else:
                parameters.update(departure_at=month, unique='true', direct='true' if direct_only else 'false')
                parse = normalize
            response = session.get(
                source, params=parameters,
                headers={'X-Access-Token': token, 'Accept-Encoding': 'gzip, deflate'}, timeout=15,
            )
            result['http_status'] = response.status_code
            if response.status_code == 400 and 'not flightable' in str(response.json().get('error', '')).lower():
                result['status'] = 'origin_not_supported'
                break
            response.raise_for_status()
            body = response.json()
            receipt = session.receipts[-1]
            for quote in parse(body, origin, month):
                if quote['destination'] in hubs and (not direct_only or quote.get('transfers') == 0):
                    quote.update(source=response.url, receipt_sha256=receipt['sha256'],
                                 retrieved_at=receipt['retrieved_at'], baggage_included=None)
                    quote['id'] = hashlib.sha256(json.dumps(quote, sort_keys=True).encode()).hexdigest()
                    quotes.append(quote)
            if len(body['data']) < 1000:
                break
        else:
            raise ValueError('Truncated pagination')
        if not quotes and result['status'] == 'ok':
            result['status'] = 'no_hub_fare'
    except Exception as error:
        result.update(status='source_error', error_type=type(error).__name__)
        quotes = []
    return {**result, 'receipts': session.receipts[start:], 'quotes': quotes}


def main():
    parser = ArgumentParser(__doc__)
    parser.add_argument('--launch', type=int, default=2026)
    parser.add_argument('--cohort', type=int, default=1)
    parser.add_argument('--semester', type=int, default=2)
    parser.add_argument('--catalog', type=Path, default=DATA_DIR / 'planning.json')
    parser.add_argument('--air', type=Path, default=DATA_DIR / 'air-current' / 'latest.json')
    parser.add_argument('--state-dir', type=Path, required=True)
    parser.add_argument('--out', type=Path, default=SNAPSHOT)
    parser.add_argument('--workers', type=int, choices=range(1, 9), default=8)
    parser.add_argument('--period-cache', action='store_true')
    parser.add_argument('--direct-country', metavar='ISO2')
    parser.add_argument('--preferred-hubs', nargs='+', default=())
    parser.add_argument('--retry-errors', action='store_true')
    args = parser.parse_args()
    if args.direct_country and args.period_cache:
        parser.error('Direct-only collection uses prices_for_dates')
    read = lambda path: json.loads(path.read_text(encoding='utf-8'))
    catalog, air = read(args.catalog), read(args.air)
    months = semester_months(args.launch, args.cohort, args.semester)
    if any(month < now()[:7] for month in months):
        parser.error('Aviasales expansion requires a current or future semester')
    registry = with_air_destinations(endpoints(), air)
    edges = SemesterRouter(catalog).edges(months)
    if args.direct_country:
        cities = sorted({edge[key] for edge in edges for key in ('origin','destination')
                         if catalog['city_countries'].get(edge[key]) == args.direct_country.upper()})
        mapped = {city: registry[city]['iata'] for city in cities
                  if re.fullmatch('[A-Z]{3}', registry.get(city, {}).get('iata', ''))}
        area = dict(cities=cities, origins=mapped, hubs=mapped, unresolved=sorted(set(cities)-mapped.keys()))
    else:
        area = scope(registry, edges, preferred_hubs=args.preferred_hubs)
    source = PERIOD_URL if args.period_cache else URL
    hubs = set(area['hubs'].values())
    requested = sorted({(code, month) for code in area['origins'].values() for month in months})
    state = args.state_dir
    state.mkdir(parents=True, exist_ok=True)
    plan = dict(scope=area, requested=[list(key) for key in requested], months=months,
                baseline_at=catalog['retrieved_at'])
    if args.period_cache:
        plan['source'] = source
    if args.direct_country:
        plan['direct_country'] = args.direct_country.upper()
    plan_file = state / 'scope.json'
    if plan_file.exists() and read(plan_file) != plan:
        raise ValueError('Saved expansion scope differs; use a new state directory')
    plan_file.write_text(json.dumps(plan, ensure_ascii=False), encoding='utf-8')
    rows = {}
    for path in state.glob('query-*.json'):
        record = read(path)
        rows[record['origin'], record['month']] = record
    pending = [key for key in requested if key not in rows
               or (args.retry_errors and rows[key]['status'] == 'source_error')]
    print(f'{len(area["origins"])} cities, {len(hubs)} hubs, {len(requested)} queries ({len(pending)} pending); '
          f'{len(area["unresolved"])} missing IATA endpoint', flush=True)
    local = threading.local()
    token = env('TRAVELPAYOUTS_TOKEN', required=True) if pending else None

    def checked(key):
        if not hasattr(local, 'session'):
            local.session = ReceiptSession(state / 'raw')
        return collect(local.session, token, *key, hubs, source, direct_only=bool(args.direct_country))

    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futures = {pool.submit(checked, key): key for key in pending}
        for index, future in enumerate(as_completed(futures), 1):
            key = futures[future]
            record = future.result()
            path = state / ('query-' + '-'.join(key) + '.json')
            temporary = path.with_suffix('.tmp')
            temporary.write_text(json.dumps(record, ensure_ascii=False), encoding='utf-8')
            temporary.replace(path)
            rows[key] = record
            if index % 50 == 0 or index == len(pending):
                print(f'{index}/{len(pending)} queries', flush=True)

    results = [rows[key] for key in requested]
    best = {}
    for row in results:
        for quote in row['quotes']:
            key = quote['origin'], quote['destination'], row['month']
            if key not in best or quote['price'] < best[key]['price']:
                best[key] = quote
    covered_codes = set(area['origins'].values()) | hubs
    metadata = {code: item for code, item in air.get('city_metadata', {}).items() if code in covered_codes}
    result = dict(plan, complete=True, updated_at=max([plan['baseline_at'], *[r['checked_at'] for r in results]]),
                  city_metadata=metadata,
                  source=source, statuses=dict(Counter(r['status'] for r in results)),
                  queries=[{k: v for k, v in r.items() if k != 'quotes'} for r in results],
                  quotes=[best[key] for key in sorted(best)])
    args.out.parent.mkdir(parents=True, exist_ok=True)
    temporary = args.out.with_suffix('.tmp')
    temporary.write_text(json.dumps(result, ensure_ascii=False, separators=(',', ':')) + '\n', encoding='utf-8')
    temporary.replace(args.out)
    print(f'{len(best)} origin/hub/month fares; statuses {result["statuses"]}', flush=True)


if __name__ == '__main__':
    main()
