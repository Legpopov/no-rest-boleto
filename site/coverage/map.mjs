import { bestRoute, indexEdges } from './route.mjs';

const root = document.querySelector('#world-trip-coverage');
const info = root.querySelector('.world-info');
const json = async (url) => {
  const response = await fetch(url);
  if (!response.ok) throw new Error(`HTTP ${response.status}`);
  return response.json();
};

async function init() {
  const [data, atlas] = await Promise.all([json('graph.json'), json('countries-110m.json')]);
  const { d3, topojson } = window;
  const input = key => root.querySelector(`[data-field="${key}"]`);
  const layer = key => d3.select(root.querySelector(`[data-layer="${key}"]`));
  const surface = root.querySelector('.world-map');
  const map = d3.select(surface);
  const sphere = { type: 'Sphere' };
  const projection = d3.geoNaturalEarth1().fitExtent([[12, 10], [988, 505]], sphere);
  const path = d3.geoPath(projection);
  const modes = { rail: 'поезд', air: 'авиа', bus: 'автобус' };
  const money = new Intl.NumberFormat('ru-RU', { style: 'currency', currency: 'RUB' });
  const formatPrice = kopecks => money.format(kopecks / 100);
  const outgoing = indexEdges(data.edges);
  const incoming = data.cities.map(() => 0);
  const points = data.coordinates.map(coordinates => coordinates && projection(coordinates));
  const mapped = points.flatMap((point, city) => point ? [city] : []);
  const visibleEdges = data.edges.flatMap(([a, b], index) => points[a] && points[b] ? [index] : []);
  const paths = new Map(visibleEdges.map(index => {
    const [a, b] = data.edges[index];
    return [index, path({ type: 'LineString', coordinates: [data.coordinates[a], data.coordinates[b]] })];
  }));
  let scale = 1;

  const options = { month: 'long', year: 'numeric', timeZone: 'UTC' };
  const formatMonth = month => new Date(`${month}-01T00:00:00Z`).toLocaleDateString('ru-RU', options);
  const date = new Date(data.snapshot_at).toLocaleDateString('ru-RU', { timeZone: 'UTC' });
  const bag = data.baggage ? 'авиа с багажом' : 'авиа без багажа';
  root.querySelector('[data-meta]').textContent =
    `${formatMonth(data.months[0])} — ${formatMonth(data.months.at(-1))} · ЖД: ${data.rail_classes.map(code => code === 'coupe' ? 'купе' : code).join(', ')} · ${bag} · снимок ${date} UTC`;
  data.edges.forEach(([, b]) => incoming[b]++);
  mapped.forEach(city => {
    input('from').add(new Option(data.cities[city], city));
    input('to').add(new Option(data.cities[city], city));
  });
  map.select('.world-sea').attr('d', path(sphere));
  map.select('.world-grid').attr('d', path(d3.geoGraticule10()));
  layer('land').selectAll('path')
    .data(topojson.feature(atlas, atlas.objects.countries).features)
    .join('path').attr('class', 'world-land').attr('d', path).attr('vector-effect', 'non-scaling-stroke');

  const zoom = d3.zoom().extent([[0, 0], [1000, 515]])
    .translateExtent([[0, 0], [1000, 515]]).scaleExtent([1, 16])
    .clickDistance(5).filter(event => event.type === 'wheel' ? event.ctrlKey : !event.button)
    .on('zoom', event => {
      scale = event.transform.k;
      layer('viewport').attr('transform', event.transform);
      sizeCities();
    });
  map.call(zoom);
  root.querySelector('[data-action="plus"]').onclick = () => map.call(zoom.scaleBy, 1.6);
  root.querySelector('[data-action="minus"]').onclick = () => map.call(zoom.scaleBy, 1 / 1.6);
  root.querySelector('[data-action="reset"]').onclick = () => map.call(zoom.transform, d3.zoomIdentity);

  function sizeCities() {
    const visual = Math.min(1.48, 1000 / Math.max(320, surface.clientWidth) * .85);
    layer('cities').selectAll('circle').attr('r', d => (d.active ? 5 : d.out ? 2.7 : 1.85) * visual / scale);
    layer('cities').selectAll('text')
      .attr('transform', d => `translate(${points[d.city]}) scale(${Math.max(1, visual) / scale})`);
  }

  function showRoutes(from, to, outbound, inbound) {
    function describe(label, a, route) {
      const line = document.createElement('p');
      if (!route) {
        line.textContent = `${label} · Нет ценового пути на весь семестр`;
        return line;
      }
      const legs = route.path.map(index => data.edges[index]);
      const cities = [a, ...legs.map(([, b]) => b)].map(city => data.cities[city]).join(' → ');
      const transport = legs.map(([, , mode]) => modes[mode]).join(' → ');
      const warning = route.unverified ? ` · лимит ${data.max_transfers} пересадок не проверен` : '';
      line.textContent = `${label} · ${cities} · ${transport} · ${formatPrice(route.price)}${warning}`;
      return line;
    }
    const sum = document.createElement('p');
    sum.textContent = outbound && inbound
      ? `Туда и обратно · ${formatPrice(outbound.price + inbound.price)} за одного человека`
      : 'Туда и обратно · нет полной оценки';
    info.replaceChildren(describe('Туда', from, outbound), describe('Обратно', to, inbound), sum);
  }

  function render() {
    const from = input('from').value === '' ? null : Number(input('from').value);
    const to = input('to').value === '' ? null : Number(input('to').value);
    const mode = input('mode').value;
    const preferences = mode ? [mode] : data.preferences;
    const pair = from !== null && to !== null;
    const focused = from !== null || to !== null;
    const outbound = pair && bestRoute(data.edges, outgoing, from, to, preferences, data.max_transfers);
    const inbound = pair && bestRoute(data.edges, outgoing, to, from, preferences, data.max_transfers);
    const displayed = visibleEdges.filter(index => {
      const [a, b, type] = data.edges[index];
      return (!mode || type === mode) && (from === null || a === from) && (to === null || b === to);
    });
    const active = new Set([from, to]);
    const routePaths = [outbound, inbound].flatMap((route, direction) =>
      (route?.path ?? []).filter(index => paths.has(index)).map(index => ({ index, direction })));
    for (const route of [outbound, inbound]) {
      route?.path?.forEach(index => data.edges[index].slice(0, 2).forEach(city => active.add(city)));
    }
    const connected = new Set(displayed.flatMap(index => data.edges[index].slice(0, 2)));

    layer('links').selectAll('path').data(displayed, index => index).join('path')
      .attr('class', 'world-link').attr('data-mode', index => data.edges[index][2])
      .attr('d', index => paths.get(index)).attr('stroke-width', focused || mode ? 1.1 : .65)
      .attr('opacity', focused || mode ? .5 : .17).attr('vector-effect', 'non-scaling-stroke');
    layer('route').selectAll('path').data(routePaths).join('path')
      .attr('class', 'world-link').attr('data-mode', d => data.edges[d.index][2])
      .attr('d', d => paths.get(d.index)).attr('stroke-width', d => d.direction ? 1.6 : 3)
      .attr('opacity', d => d.direction ? .65 : 1).attr('vector-effect', 'non-scaling-stroke');

    const cityData = mapped.map(city => ({ city, out: outgoing.get(city)?.length ?? 0, active: active.has(city) }));
    cityData.sort((a, b) => Number(a.active) - Number(b.active) || Number(Boolean(a.out)) - Number(Boolean(b.out)));
    const circles = layer('cities').selectAll('circle').data(cityData, d => d.city).join('circle')
      .attr('cx', d => points[d.city][0]).attr('cy', d => points[d.city][1])
      .attr('class', d => 'world-node' + (d.active ? ' world-active' : d.out ? ' world-origin' : ''))
      .attr('stroke-width', d => d.active ? 1.5 : .7).attr('vector-effect', 'non-scaling-stroke')
      .attr('opacity', d => d.active || (!focused && !mode) || connected.has(d.city) ? 1 : .28)
      .on('click', (event, d) => {
        input(from === null ? 'from' : 'to').value = d.city;
        render();
      }).order();
    circles.selectAll('title').data(d => [d]).join('title')
      .text(d => `${data.cities[d.city]} · исходящих ориентиров ${d.out} · входящих ${incoming[d.city]}`);
    layer('cities').selectAll('text').data(cityData.filter(d => d.active), d => d.city).join('text')
      .attr('class', 'world-label').attr('y', -9)
      .attr('text-anchor', d => points[d.city][0] < 180 ? 'start' : points[d.city][0] > 820 ? 'end' : 'middle')
      .text(d => data.cities[d.city]).raise();
    sizeCities();

    if (pair && from === to) info.textContent = 'Выберите разные города отправления и назначения.';
    else if (pair) showRoutes(from, to, outbound, inbound);
    else if (focused || mode) info.textContent = `В текущем фильтре · ${displayed.length} ценовых участков между нанесёнными городами`;
    else info.textContent = `На карте ${mapped.length} из ${data.cities.length} городов каталога · ${visibleEdges.length} направленных ценовых участков на весь семестр.`;
  }

  for (const field of ['from', 'to', 'mode']) input(field).addEventListener('change', render);
  new ResizeObserver(sizeCities).observe(surface);
  render();
}

init().catch(error => {
  console.error(error);
  info.textContent = 'Карта не загрузилась. Обновите страницу или откройте отчёт покрытия в репозитории.';
});
