"""Compare the same directed city pairs before and after an air expansion."""
import argparse
from collections import defaultdict
import heapq
from itertools import combinations
import json
from pathlib import Path

from .common import DATA_DIR
from .routing import SemesterRouter, best_route


def transfer_distances(edges, origins, max_transfers=2):
    graph = defaultdict(dict)
    for edge in edges:
        # A path of k tickets has k-1 inter-ticket transfers. Positive weights
        # make the lightest path acyclic. Unknown internal transfers use the
        # same lower bound as the ticket planner.
        cost = 1 + (edge.get('transfers') or 0)
        neighbours = graph[edge['origin']]
        target = edge['destination']
        neighbours[target] = min(cost, neighbours.get(target, cost))
    cap = max_transfers + 1
    result = {}
    for origin in origins:
        best = {origin: 0}
        pending = [(0, origin)]
        while pending:
            distance, city = heapq.heappop(pending)
            if distance != best[city]:
                continue
            for target, cost in graph.get(city, {}).items():
                total = distance + cost
                if total <= cap and total < best.get(target, cap + 1):
                    best[target] = total
                    heapq.heappush(pending, (total, target))
        result[origin] = best
    return result


def reachable(edges, cities, max_transfers=2):
    return {origin: (best.keys() & cities) - {origin}
            for origin, best in transfer_distances(edges, cities, max_transfers).items()}


def counts(edges, cities):
    priced = reachable(edges, cities)
    two_way = sum(b in priced[a] and a in priced[b] for a, b in combinations(sorted(cities), 2))
    return {
        'cities': len(cities),
        'outgoing_cities': len({edge['origin'] for edge in edges} & cities),
        'directed_pairs': len(cities) * (len(cities) - 1),
        'directed_priced': sum(map(len, priced.values())),
        'two_way_priced': two_way,
    }


def main():
    parser = argparse.ArgumentParser(__doc__)
    parser.add_argument('--baseline', type=Path, required=True)
    parser.add_argument('--catalog', type=Path, default=DATA_DIR / 'planning.json')
    parser.add_argument('--expansion', type=Path, action='append')
    parser.add_argument('--out', type=Path, default=DATA_DIR / 'route-coverage' / 'air-expansion.json')
    args = parser.parse_args()
    read = lambda path: json.loads(path.read_text(encoding='utf-8'))
    baseline, catalog = read(args.baseline), read(args.catalog)
    paths = args.expansion or sorted((DATA_DIR / 'air-current').glob('expanded-origins*.json'), reverse=True)
    expansions = sorted((read(path) for path in paths), key=lambda item: item['baseline_at'])
    if not expansions:
        parser.error('No expansion snapshots to report')
    expansion = expansions[0]
    cities = set(expansion['scope']['cities'])
    months = expansion['months']
    edges_before = SemesterRouter(baseline).edges(months)
    edges_after = SemesterRouter(catalog).edges(months)
    control_pair = ('Душанбе', 'Чита')
    preferences = ['rail', 'air', 'bus']
    if any(item['months'] != months for item in expansions):
        parser.error('Expansion snapshots must cover the same semester')
    query_statuses = defaultdict(int)
    for item in expansions:
        for status, count in item['statuses'].items():
            query_statuses[status] += count
    report = dict(months=months, baseline_at=baseline['retrieved_at'], checked_at=max(item['updated_at'] for item in expansions),
                  query_statuses=dict(query_statuses),
                  campaigns=[dict(source=item['source'], statuses=item['statuses'],
                                  origins=len(item['scope']['origins']), hubs=item['scope']['hubs'])
                             for item in expansions],
                  candidate_origins=len({city for item in expansions for city in item['scope']['origins']}),
                  hub_count=len({city for item in expansions for city in item['scope']['hubs']}),
                  unresolved=sorted({city for item in expansions for city in item['scope']['unresolved']}),
                  before=counts(edges_before, cities), after=counts(edges_after, cities),
                  control_before=best_route(edges_before, *control_pair, preferences),
                  control_after=best_route(edges_after, *control_pair, preferences))
    args.out.write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print(json.dumps({key: report[key] for key in ('before', 'after', 'query_statuses')}, ensure_ascii=False))


if __name__ == '__main__':
    main()
