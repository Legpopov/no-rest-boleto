import unittest
from unittest.mock import Mock

from collector.local_routing import OsrmRoads, Point, RoadServiceError, plan_with_access


class LocalRoutingTests(unittest.TestCase):
    def setUp(self):
        self.point = Point(55, 37)
        self.near = Point(55, 37.01)
        self.far = Point(55, 37.02)
        self.centres = {'Near': self.near, 'Far': self.far, 'End': Point(59, 30)}
        self.edges = [
            {'origin': 'Near', 'destination': 'End', 'mode': 'rail', 'price': 200, 'transfers': 0},
            {'origin': 'Far', 'destination': 'End', 'mode': 'rail', 'price': 300, 'transfers': 0},
            {'origin': 'End', 'destination': 'Far', 'mode': 'rail', 'price': 350, 'transfers': 0},
        ]

    def test_prefers_nearest_hub_by_road_on_departure(self):
        roads = Mock()
        roads.route.side_effect = lambda start, end: {'distance_m': 6000 if end == self.near else 4000, 'duration_s': 300}
        result = plan_with_access(self.edges, self.centres, '55,37', 'End', ['rail'], roads)
        self.assertEqual(result['origin_hub'], 'Far')
        self.assertEqual(result['ticket_subtotal_rub'], 300)
        self.assertIsNone(result['total_rub'])
        self.assertIsNone(result['last_mile'])
        self.assertEqual([call.args for call in roads.route.call_args_list], [(self.point, self.near), (self.point, self.far)])

    def test_searches_reverse_with_reversed_road_legs_and_fares(self):
        roads = Mock()
        roads.route.side_effect = [{'distance_m': 2000, 'duration_s': 120}, {'distance_m': 4000, 'duration_s': 240}]
        other_incoming = {'origin': 'Other', 'destination': 'Near', 'mode': 'rail', 'price': 200, 'transfers': 0}
        result = plan_with_access([*self.edges, other_incoming], self.centres, 'End', '55,37', ['rail'], roads)
        self.assertEqual(result['destination_hub'], 'Far')
        self.assertEqual(result['ticket_subtotal_rub'], 350)
        self.assertEqual(result['last_mile']['distance_m'], 4000)
        self.assertEqual([call.args for call in roads.route.call_args_list], [(self.near, self.point), (self.far, self.point)])

    def test_preserves_existing_path_without_contacting_osrm(self):
        roads = Mock()
        result = plan_with_access(self.edges, self.centres, 'Near', 'End', ['rail'], roads)
        roads.route.assert_not_called()
        self.assertEqual(result['total_rub'], 200)

    def test_advances_to_next_candidate_when_road_is_missing(self):
        roads = Mock()
        roads.route.side_effect = [None, {'distance_m': 4000, 'duration_s': 240}]
        result = plan_with_access(self.edges, self.centres, '55,37', 'End', ['rail'], roads)
        self.assertEqual(result['origin_hub'], 'Far')
        self.assertEqual(result['status'], 'partial_cost')

    def test_osrm_error_keeps_the_route_through_a_checked_hub(self):
        road = {'distance_m': 4000, 'duration_s': 240}
        failure = RoadServiceError('OSRM unavailable')
        for responses, expected in (([road, failure], 'Near'), ([failure, road], 'Far')):
            with self.subTest(hub=expected):
                roads = Mock()
                roads.route.side_effect = responses
                result = plan_with_access(self.edges, self.centres, '55,37', 'End', ['rail'], roads)
                self.assertEqual(result['origin_hub'], expected)
                self.assertEqual(result['status'], 'partial_cost')
                self.assertIn('Ошибок OSRM — 1', result['warnings'][0])

    def test_no_route_with_osrm_failure_reports_incomplete_search(self):
        roads = Mock()
        roads.route.side_effect = [None, RoadServiceError('OSRM unavailable')]
        with self.assertRaisesRegex(RoadServiceError, 'Поиск маршрута не завершён'):
            plan_with_access(self.edges, self.centres, '55,37', 'End', ['rail'], roads)

    def test_osrm_adapter_distinguishes_no_route_from_service_error(self):
        session = Mock()
        response = session.get.return_value
        response.status_code = 200
        response.json.return_value = {'code': 'Ok', 'routes': [{'distance': 900, 'duration': 180}]}
        roads = OsrmRoads('http://localhost:5000/', session)
        result = roads.route(self.point, self.near)
        self.assertIn('/route/v1/driving/37.0000000,55.0000000;37.0100000,55.0000000', session.get.call_args.args[0])
        self.assertEqual(result['duration_s'], 180)
        self.assertIsNone(result['price_rub'])
        response.status_code = 400
        response.json.return_value = {'code': 'NoSegment'}
        self.assertIsNone(roads.route(self.point, self.near))
        response.status_code = 503
        with self.assertRaises(RoadServiceError):
            roads.route(self.point, self.near)


if __name__ == '__main__':
    unittest.main()
