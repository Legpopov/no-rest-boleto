import { bestRoute, indexEdges } from './route.mjs';

const root = document.querySelector('.network-page');
const origin = root.querySelector('[data-field="origin"]');
const destination = root.querySelector('[data-field="destination"]');
const transport = root.querySelector('[data-field="mode"]');
const graph = root.querySelector('.network-graph');
const result = root.querySelector('.network-result');
const direct = root.querySelector('.network-direct');
const foot = root.querySelector('.network-foot');
const labels = { rail: 'Поезд', air: 'Авиа', bus: 'Автобус' };
const money = new Intl.NumberFormat('ru-RU', { style: 'currency', currency: 'RUB' });
const fmt = kopecks => money.format(kopecks / 100);
const describe = edges => edges.map(([, , mode, price]) => `${labels[mode]} ${fmt(price)}`).join(' · ');

function mark(tag, attributes = {}, value = '') {
  const element = document.createElementNS('http://www.w3.org/2000/svg', tag);
  Object.entries(attributes).forEach(([key, val]) => element.setAttribute(key, val));
  if (value) element.textContent = value;
  return element;
}

function paragraph(text) {
  const element = document.createElement('p');
  element.textContent = text;
  return element;
}

function connection(start, end, mode, emphasis, offset = 0) {
  const dx = end.x - start.x;
  const dy = end.y - start.y;
  const length = Math.hypot(dx, dy);
  if (length < 1) return;
  const ux = dx / length;
  const uy = dy / length;
  const x1 = start.x + ux * 7 - uy * offset;
  const y1 = start.y + uy * 7 + ux * offset;
  const x2 = end.x - ux * 7 - uy * offset;
  const y2 = end.y - uy * 7 + ux * offset;
  graph.append(mark('line', {
    x1, y1, x2, y2, 'data-mode': mode, class: 'network-connection',
    'stroke-width': emphasis ? 2.4 : 1, opacity: emphasis ? 1 : .22,
  }));
  if (emphasis) graph.append(mark('path', {
    d: `M ${x2 - ux * 7 + uy * 4} ${y2 - uy * 7 - ux * 4} L ${x2} ${y2}
        L ${x2 - ux * 7 - uy * 4} ${y2 - uy * 7 + ux * 4}`,
    'data-mode': mode, stroke: 'currentColor', 'stroke-width': 2, style: 'stroke-dasharray:none', fill: 'none',
  }));
}

function buildNetworkView(data, outgoing, from, to, preferences) {
  const neighbors = new Map();
  for (const index of outgoing.get(from) ?? []) {
    const edge = data.edges[index];
    if (!preferences.includes(edge[2])) continue;
    const city = edge[1];
    if (!neighbors.has(city)) neighbors.set(city, []);
    neighbors.get(city).push(edge);
  }

  const there = bestRoute(data.edges, outgoing, from, to, preferences, data.max_transfers);
  const back = bestRoute(data.edges, outgoing, to, from, preferences, data.max_transfers);
  const legs = (there?.path ?? []).map(index => data.edges[index]);
  const routeTail = legs.length ? legs.map(edge => edge[1]) : [to];
  const same = from === to;
  const waypoints = same ? [from] : [from, ...routeTail];
  const selected = new Set(waypoints);
  const branches = [...neighbors.keys()].filter(city => !selected.has(city)).sort((a, b) => a - b);
  const offers = neighbors.get(to) ?? [];
  return { same, neighbors, there, back, legs, waypoints, branches, offers };
}

async function init() {
  const response = await fetch('graph.json');
  if (!response.ok) throw new Error(`HTTP ${response.status}`);
  const data = await response.json();
  const outgoing = indexEdges(data.edges);
  const incoming = new Set(data.edges.map(([, to]) => to));
  data.cities.forEach((city, index) => {
    origin.add(new Option(city, index));
    destination.add(new Option(city, index));
  });
  origin.value = data.cities.includes('Астрахань') ? data.cities.indexOf('Астрахань') : outgoing.keys().next().value;
  destination.value = data.cities.includes('Барнаул') ? data.cities.indexOf('Барнаул') : incoming.values().next().value;
  const reportDate = new Date(data.snapshot_at).toLocaleDateString('ru-RU', { timeZone: 'UTC' });
  const fromPeriod = data.months[0];
  const toPeriod = data.months.at(-1);
  const classes = data.rail_classes.map(code => code === 'coupe' ? 'купе' : code).join(', ');
  const bag = data.baggage ? 'авиа с багажом' : 'авиа без багажа';
  root.querySelector('[data-meta]').textContent = `${fromPeriod} — ${toPeriod} · ЖД: ${classes} · ${bag} · снимок ${reportDate} UTC`;

  function summary(label, from, route) {
    if (!route) return paragraph(`${label} · ценовой путь не найден`);
    const path = [from, ...route.path.map(i => data.edges[i][1])].map(city => data.cities[city]).join(' → ');
    const warning = route.unverified ? ' · лимит пересадок не проверен' : '';
    return paragraph(`${label} · ${path} · ${fmt(route.price)} · пересадок: ${route.transfers}${warning}`);
  }

  function render() {
    const from = Number(origin.value);
    const to = Number(destination.value);
    const preferences = transport.value ? [transport.value] : data.preferences;
    const { same, neighbors, there, back, legs, waypoints, branches, offers } =
      buildNetworkView(data, outgoing, from, to, preferences);
    const total = there && back ? fmt(there.price + back.price) : 'нет полной оценки';
    result.replaceChildren(...(same ? [paragraph('Выберите два разных города.')] : [
      summary('Туда', from, there), summary('Обратно', to, back), paragraph(`Туда и обратно · ${total}`),
    ]));
    direct.textContent = same ? '' : [
      legs.length ? `По участкам: ${describe(legs)}` : '',
      offers.length ? `Один билет: ${describe(offers)}` : 'Один билет: нет оценки',
    ].filter(Boolean).join(' | ');
    foot.textContent = `Других городов с одним билетом из ${data.cities[from]} — ${neighbors.size}. ` +
      `В каталоге: ${data.cities.length} городов. В графе на этот семестр: ${data.edges.length} направленных ценовых участков.`;

    const width = Math.max(280, Math.floor(graph.getBoundingClientRect().width || 320));
    const columns = Math.max(1, Math.floor((width - 30) / 22));
    const rows = Math.ceil(branches.length / columns);
    const height = rows ? 102 + rows * 22 : 84;
    graph.setAttribute('viewBox', `0 0 ${width} ${height}`);
    graph.style.height = `${height}px`;
    graph.replaceChildren();

    const positions = new Map();
    const slot = width / waypoints.length;
    waypoints.forEach((city, index) => positions.set(city, { x: (index + .5) * slot, y: 48 }));
    branches.forEach((city, index) => positions.set(city, {
      x: 16 + (index % columns + .5) * (width - 32) / columns,
      y: 108 + Math.floor(index / columns) * 22,
    }));
    for (const [city, edges] of neighbors) {
      edges.forEach((edge, index) => {
        if (!legs.includes(edge)) {
          connection(positions.get(from), positions.get(city), edge[2], false, (index - (edges.length - 1) / 2) * 2.5);
        }
      });
    }
    legs.forEach(([a, b, mode]) => connection(positions.get(a), positions.get(b), mode, true));

    branches.forEach(city => {
      const { x, y } = positions.get(city);
      const tooltip = `${data.cities[from]} → ${data.cities[city]} · ${describe(neighbors.get(city))}`;
      const group = mark('g', { tabindex: '0', role: 'button', 'aria-label': tooltip });
      group.append(mark('title', {}, tooltip), mark('circle', { cx: x, cy: y, r: 10, fill: 'transparent' }),
        mark('circle', { cx: x, cy: y, r: 3.2, class: 'network-neighbor' }));
      const select = () => {
        destination.value = city;
        render();
        destination.focus();
      };
      group.addEventListener('click', select);
      group.addEventListener('keydown', event => {
        if (event.key === 'Enter' || event.key === ' ') {
          event.preventDefault();
          select();
        }
      });
      graph.append(group);
    });
    waypoints.forEach(city => {
      const { x, y } = positions.get(city);
      const name = data.cities[city];
      const length = Math.floor((slot - 9) / 8);
      const caption = name.length > length ? name.slice(0, Math.max(3, length - 1)) + '…' : name;
      const text = mark('text', { x, y: 27, 'text-anchor': 'middle' }, caption);
      text.append(mark('title', {}, name));
      graph.append(mark('circle', { cx: x, cy: y, r: 5.5, class: 'network-waypoint' }), text);
    });
  }

  for (const control of [origin, destination, transport]) control.addEventListener('change', render);
  root.querySelector('[data-swap]').addEventListener('click', () => {
    [origin.value, destination.value] = [destination.value, origin.value];
    render();
  });
  let previousWidth = 0;
  new ResizeObserver(([entry]) => {
    if (entry.contentRect.width !== previousWidth) {
      previousWidth = entry.contentRect.width;
      render();
    }
  }).observe(root);
  render();
}

init().catch(error => {
  console.error(error);
  result.textContent = 'Граф не загрузился. Обновите страницу или откройте отчёт покрытия в репозитории.';
});
