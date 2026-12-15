"""Keep complete direct flight series that close Russian priced-path gaps."""
import argparse
from collections import defaultdict
from pathlib import Path

from .air_expansion_report import counts, transfer_distances
from .route_campaign import read, write
from .routing import SemesterRouter


def select_direct(catalog, snapshot):
    scope = snapshot['scope']
    cities = set(scope['cities'])
    months = set(snapshot['months'])
    reverse = {iata: city for city, iata in scope['origins'].items()}
    edges = SemesterRouter(catalog).edges(snapshot['months'])
    old = counts(edges, cities)
    observations = defaultdict(list)
    for fare in snapshot['quotes']:
        if fare.get('transfers') != 0:
            continue
        origin, destination = reverse[fare['origin']], reverse[fare['destination']]
        if origin != destination:
            observations[origin,destination].append(fare)
    candidates = {
        pair: fares for pair, fares in observations.items()
        if {fare['departure_at'][:7] for fare in fares} == months
    }
    selected = {}
    while candidates:
        distances = transfer_distances(edges, cities)
        missing = [(a, b) for a in cities for b in cities - distances[a].keys()]
        if not missing:
            break

        def gain(pair):
            start, end = pair
            # A direct flight consumes one ticket, and the two divisions must
            # fit the same transfer limit as the full ticket planner.
            return sum(distances[a].get(start, 4) + 1 + distances[end].get(b, 4) <= 3
                       for a, b in missing)

        pair = min(candidates, key=lambda pair: (-gain(pair), pair))
        if not gain(pair):
            break
        selected[pair] = candidates.pop(pair)
        edges.append(dict(origin=pair[0], destination=pair[1], transfers=0))

    return (
        {**snapshot, 'quotes': [fare for pair in sorted(selected) for fare in selected[pair]]},
        dict(months=snapshot['months'], baseline_at=catalog['retrieved_at'], checked_at=snapshot['updated_at'],
             before=old, after_candidates=counts(edges, cities), improved_direct_routes=[list(pair) for pair in sorted(selected)],
             query_statuses=snapshot['statuses'], missing_identifiers=scope['unresolved']),
    )


def main():
    parser = argparse.ArgumentParser(__doc__)
    for name in ('catalog', 'snapshot', 'out', 'report'):
        parser.add_argument('--' + name, type=Path, required=True)
    args = parser.parse_args()
    prices, report = select_direct(read(args.catalog), read(args.snapshot))
    write(args.out, prices)
    write(args.report, report)
    print(report, flush=True)


if __name__ == '__main__':
    main()
