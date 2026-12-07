"""Compare rail, bus, and mixed fare paths over the fixed campaign geography."""
from argparse import ArgumentParser
from collections import Counter
from pathlib import Path

from .air_expansion_report import counts
from .route_campaign import read, write
from .routing import SemesterRouter


def main():
    parser = ArgumentParser(__doc__)
    for name in ('baseline', 'catalog', 'manifest', 'campaign', 'out'):
        parser.add_argument('--' + name, required=True, type=Path)
    args = parser.parse_args()
    before, after, manifest, campaign = map(read, (args.baseline, args.catalog, args.manifest, args.campaign))
    scope = manifest['scope']
    months = scope['months']
    cities = set(scope['cities'])
    before_edges = SemesterRouter(before).edges(months)
    after_edges = SemesterRouter(after).edges(months)
    paths = {'all': dict(before=counts(before_edges, cities), after=counts(after_edges, cities))}
    for mode in ('rail', 'bus'):
        paths[mode] = dict(
            before=counts([edge for edge in before_edges if edge['mode'] == mode], cities),
            after=counts([edge for edge in after_edges if edge['mode'] == mode], cities),
        )
    statuses = {
        mode: dict(Counter(row['status'] for row in campaign['routes'] if row['mode'] == mode))
        for mode in ('rail', 'bus')
    }
    report = dict(
        months=months, baseline_at=before['retrieved_at'], checked_at=campaign['updated_at'],
        filters=dict(rail_classes=['coupe'], baggage=False, max_known_transfers=2),
        scope=scope['details'], query_statuses=statuses, paths=paths,
    )
    write(args.out, report)
    print(statuses)
    print(paths)


if __name__ == '__main__':
    main()
