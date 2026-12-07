"""Find missing rail and bus directions to nearby priced hubs."""
from argparse import ArgumentParser
from collections import Counter
import json
from pathlib import Path

from .branch_scope import endpoints
from .common import DATA_DIR, ROOT
from .local_routing import km_between, read_centres
from .planning import semester_months
from .route_campaign import collect_checked, read, write
from .routing import SemesterRouter
from .surface import now

MODES = {'rail': ('express', 1000), 'bus': ('bus_slug', 600)}


def select(edges, cities, registry, centres, baseline, hub_limit):
    already_priced = {(r['origin'], r['destination'], r['mode'])
                      for r in baseline['routes'] if r['status'] == 'ok'}
    requested = set()
    details = {}
    for mode, (identifier, radius) in MODES.items():
        mode_edges = [edge for edge in edges if edge['mode'] == mode]
        outgoing = {edge['origin'] for edge in mode_edges}
        incoming = {edge['destination'] for edge in mode_edges}
        serviceable = {city for city in cities if registry.get(city, {}).get(identifier)}
        eligible = serviceable & centres.keys()
        hubs = outgoing & incoming & eligible
        missing = cities - (outgoing & incoming)
        beyond_radius = []
        for city in sorted(missing & eligible):
            nearby = sorted((km_between(centres[city], centres[hub]), hub)
                            for hub in hubs if hub != city)
            selected = [hub for distance, hub in nearby if distance <= radius][:hub_limit]
            if not selected:
                beyond_radius.append(city)
            for hub in selected:
                for a, b in ((city, hub), (hub, city)):
                    route = a, b, mode
                    if route not in already_priced:
                        requested.add(route)
        details[mode] = dict(
            no_source_identifier=sorted(missing - serviceable),
            no_coordinates=sorted((missing & serviceable) - eligible),
            beyond_radius=beyond_radius,
            hubs=sorted(hubs),
            radius_km=radius,
        )
    return sorted(requested), details


def main():
    parser = ArgumentParser(__doc__)
    parser.add_argument('--state-dir', type=Path, required=True)
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--catalog', type=Path, default=DATA_DIR/'planning.json')
    parser.add_argument('--surface', type=Path, default=DATA_DIR/'surface'/'latest.json')
    parser.add_argument('--launch', type=int, default=2026)
    parser.add_argument('--cohort', type=int, default=1)
    parser.add_argument('--semester', type=int, default=2)
    parser.add_argument('--hubs', type=int, default=2, choices=range(1, 5))
    parser.add_argument('--workers', type=int, default=8, choices=range(1, 9))
    args = parser.parse_args()
    catalog, baseline = read(args.catalog), read(args.surface)
    months = semester_months(args.launch, args.cohort, args.semester)
    edges = SemesterRouter(catalog).edges(months)
    cities = {edge[key] for edge in edges for key in ('origin', 'destination')}
    registry = endpoints()
    centres = read_centres(ROOT/'collector'/'cities.csv', catalog)
    requested, details = select(edges, cities, registry, centres, baseline, args.hubs)
    scope = dict(cities=sorted(cities), details=details, baseline_at=catalog['retrieved_at'],
                 months=months, requested_routes=[list(route) for route in requested])
    manifest = args.state_dir/'scope.json'
    if manifest.exists():
        old = read(manifest)
        if old['scope'] != scope:
            raise ValueError('The saved surface campaign scope differs')
        started_at = old['started_at']
    else:
        started_at = now()
        write(manifest, {'scope': scope, 'started_at': started_at})
    print(json.dumps(dict(Counter(mode for _, _, mode in requested))), flush=True)
    if not requested:
        return
    rows = collect_checked(args.state_dir, requested, registry, args.workers)
    write(args.out, dict(schema_version=2, complete=True, started_at=started_at,
                         updated_at=max(row['checked_at'] for row in rows),
                         scope=sorted({city for a, b, _ in requested for city in (a, b)}),
                         requested_routes=requested, routes=rows))
    print(dict(Counter((r['mode'], r['status']) for r in rows)), flush=True)


if __name__ == '__main__':
    main()
