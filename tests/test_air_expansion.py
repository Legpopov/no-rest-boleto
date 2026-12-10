import unittest

from collector.air_expansion import scope
from collector.air_expansion_report import reachable
from collector.planning_catalog import merge_air_expansion
from collector.routing import best_route


class AirExpansionTests(unittest.TestCase):
    def test_scope_expands_arrival_only_cities_and_selects_connected_hub(self):
        registry = {'Town': {'iata': 'TWN'}, 'Hub': {'iata': 'HUB'}, 'Other': {'iata': 'OTH'}}
        edges = [{'origin': a, 'destination': b} for a, b in
                 [('Hub', 'Town'), ('Hub', 'Other'), ('Other', 'Hub'), ('Hub', 'NoCode')]]
        result = scope(registry, edges, 1)
        self.assertEqual(result['origins'], {'Town': 'TWN'})
        self.assertEqual(result['hubs'], {'Hub': 'HUB'})
        self.assertEqual(result['unresolved'], ['NoCode'])

    def test_merge_replaces_overlapping_quote_only_with_verified_newer_observation(self):
        old = dict(origin='TWN', destination='HUB', departure_at='2027-02-04',
                   retrieved_at='2026-11-14T00:00Z', price=5)
        new = {**old, 'retrieved_at': '2026-12-07T00:00Z', 'price': 10, 'receipt_sha256': 'receipt'}
        baseline = dict(quotes=[old], updated_at=old['retrieved_at'])
        expansion = dict(
            requested=[['TWN', '2027-02']], complete=True, scope={'hubs': {'Hub': 'HUB'}},
            queries=[dict(origin='TWN', month='2027-02', receipts=[{'status': 200, 'sha256': 'receipt'}])],
            quotes=[new], updated_at=new['retrieved_at'],
        )
        self.assertEqual(merge_air_expansion(baseline, expansion)['quotes'], [new])
        self.assertEqual(merge_air_expansion(baseline, {**expansion, 'quotes': []})['quotes'], [old])
        with self.assertRaises(ValueError):
            merge_air_expansion(baseline, {**expansion, 'queries': []})

    def test_reachability_matches_ticket_search_with_directions_and_transfer_limits(self):
        edges = [
            dict(origin=a, destination=b, transfers=transfers, mode='air', price=100)
            for a, b, transfers in [('a', 'b', 1), ('b', 'c', 0), ('c', 'd', 0), ('c', 'a', None)]
        ]
        cities = set('abcd')
        actual = reachable(edges, cities)
        for origin in cities:
            expected = {destination for destination in cities - {origin}
                        if best_route(edges, origin, destination, ['air'])['status'] == 'ok'}
            self.assertEqual(actual[origin], expected)


if __name__ == '__main__':
    unittest.main()
