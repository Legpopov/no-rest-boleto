import unittest

from collector.local_routing import Point
from collector.surface_expansion import select


class SurfaceExpansionTests(unittest.TestCase):
    def test_requests_both_directions_without_replacing_a_priced_route(self):
        edges = [
            {'origin': a, 'destination': b, 'mode': mode}
            for mode in ('rail', 'bus') for a, b in [('Near', 'Core'), ('Core', 'Near'), ('Near', 'Town')]
        ]
        registry = {name: {'express': name, 'bus_slug': name} for name in ('Town', 'Near', 'Core')}
        registry['BusOnly'] = {'bus_slug': 'bus'}
        centres = {'Town': Point(55, 36.9), 'Near': Point(55, 37), 'Core': Point(55, 39),
                   'BusOnly': Point(55, 37.1)}
        base = {'routes': [
            {'origin': 'Near', 'destination': 'Town', 'mode': 'rail', 'status': 'ok'},
        ]}
        routes, details = select(edges, set(centres), registry, centres, base, 1)
        self.assertIn(('Town', 'Near', 'rail'), routes)
        self.assertNotIn(('Near', 'Town', 'rail'), routes)
        self.assertIn(('Town', 'Near', 'bus'), routes)
        self.assertIn(('Near', 'Town', 'bus'), routes)
        self.assertIn('BusOnly', details['rail']['no_source_identifier'])
        self.assertNotIn(('Town', 'Core', 'bus'), routes)


if __name__ == '__main__':
    unittest.main()
