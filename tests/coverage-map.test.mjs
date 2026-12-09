import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { bestRoute, indexEdges } from '../site/coverage/route.mjs';

const { cases } = JSON.parse(readFileSync(new URL('./fixtures/routing-contract.json', import.meta.url)));

for (const scenario of cases) {
  test(scenario.name, () => {
    const cities = [...new Set([scenario.origin, scenario.destination,
      ...scenario.edges.flatMap(edge => edge.slice(0, 2))])].sort();
    const edges = scenario.edges.map(([a, b, mode, price, transfers]) =>
      [cities.indexOf(a), cities.indexOf(b), mode, Math.round(price * 100), transfers, transfers === null]);
    const result = bestRoute(edges, indexEdges(edges), cities.indexOf(scenario.origin),
      cities.indexOf(scenario.destination), scenario.preferences, 2);
    if (scenario.status !== 'ok') {
      assert.equal(result, null);
      return;
    }
    assert.deepEqual([scenario.origin, ...result.path.map(i => cities[edges[i][1]])], scenario.cities);
    assert.equal(result.price, Math.round(scenario.price * 100));
    assert.equal(result.transfers, scenario.known_transfers);
    assert.equal(!result.unverified, scenario.verified);
  });
}
