import unittest
from unittest.mock import patch

from collector.russia_direct import select_direct


class RussiaDirectTests(unittest.TestCase):
    def test_uses_complete_direct_series_that_connects_a_missing_direction(self):
        edges = [
            dict(origin='A', destination='B', transfers=2),
            dict(origin='B', destination='C', transfers=0),
        ]
        months = ['2027-02', '2027-03']
        endpoints = {'A': 'AAA', 'B': 'BBB', 'C': 'CCC'}
        snapshot = dict(
            scope=dict(cities=list(endpoints), origins=endpoints, unresolved=[]),
            months=months, updated_at='2026-12-09', statuses={'ok': 4},
            quotes=[
                dict(origin='AAA', destination='BBB', departure_at=m+'-04', transfers=0)
                for m in months
            ] + [
                dict(origin='CCC', destination='AAA', departure_at='2027-02-04', transfers=0),
            ],
        )
        with patch('collector.russia_direct.SemesterRouter') as router:
            router.return_value.edges.return_value = edges
            selected, stats = select_direct({'retrieved_at': '2026-12-07'}, snapshot)
        self.assertEqual(stats['improved_direct_routes'], [['A', 'B']])
        self.assertEqual(stats['after_candidates']['directed_priced'],
                         stats['before']['directed_priced'] + 1)
        self.assertEqual(len(selected['quotes']), 2)


if __name__ == '__main__':
    unittest.main()
