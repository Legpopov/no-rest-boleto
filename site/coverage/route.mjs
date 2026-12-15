export function indexEdges(edges) {
  const outgoing = new Map();
  edges.forEach(([origin], index) => {
    if (!outgoing.has(origin)) outgoing.set(origin, []);
    outgoing.get(origin).push(index);
  });
  return outgoing;
}

function compare(a, b) {
  for (let i = 0; i < Math.min(a.length, b.length); i++) {
    if (a[i] !== b[i]) return a[i] < b[i] ? -1 : 1;
  }
  return a.length - b.length;
}

// Keep the selection rule in sync with collector/routing.py. Prices are integer kopecks.
export function bestRoute(edges, outgoing, origin, destination, preferences, maxTransfers) {
  if (origin === destination) return null;
  let best = null;
  let bestScore = null;
  const visited = new Set([origin]);
  const path = [];
  const lowerPreferences = preferences.slice(1).reverse();

  function visit(city, known, price, unknown, singleTicketOnly) {
    for (const index of outgoing.get(city) ?? []) {
      const [, target, mode, fare, internal, uncertain] = edges[index];
      if (!preferences.includes(mode) || visited.has(target) || fare <= 0) continue;
      if (singleTicketOnly && target !== destination) continue;
      const transfers = known + Number(path.length > 0) + (internal ?? 0);
      if (transfers > maxTransfers) continue;
      const total = price + fare;
      const unverified = unknown || internal === null || uncertain;
      path.push(index);
      if (target === destination) {
        const used = new Set(path.map(i => edges[i][2]));
        const score = [...lowerPreferences.map(m => Number(used.has(m))), transfers, total,
          ...path.flatMap(i => edges[i].slice(0, 3))];
        if (!best || compare(score, bestScore) < 0) {
          best = { price: total, transfers, unverified, path: [...path] };
          bestScore = score;
        }
      } else if (path.length <= maxTransfers) {
        visited.add(target);
        visit(target, transfers, total, unverified, false);
        visited.delete(target);
      }
      path.pop();
    }
  }

  visit(origin, 0, 0, false, true);
  if (!best) visit(origin, 0, 0, false, false);
  return best;
}
