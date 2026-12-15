const form = document.querySelector('#local-route');
const status = document.querySelector('#route-status');
const mapElement = document.querySelector('#route-map');
const origin = form.elements.namedItem('origin');
const destination = form.elements.namedItem('destination');
const submit = form.querySelector('[type="submit"]');
const swap = document.querySelector('#swap');
const mode = form.elements.namedItem('mode');

let sdkPromise;
let map;
let feature;

function readPoint(text, label) {
  const fields = text.split(',').map(field => field.trim());
  const [lat, lon] = fields.map(Number);
  if (fields.length !== 2 || fields.some(field => !field) ||
      !Number.isFinite(lat) || !Number.isFinite(lon) || Math.abs(lat) > 90 || Math.abs(lon) > 180) {
    throw new Error(label + ' — укажите широту и долготу через запятую.');
  }
  // В форме координаты записываются как широта, долгота. SDK принимает LngLat.
  return [lon, lat];
}

async function loadSdk() {
  const config = await fetch('/api/local-maps-config', { cache: 'no-store' });
  if (config.status === 503) throw new Error('В .env не задан Ymap_KEY.');
  if (!config.ok) throw new Error('Откройте проверку через локальный сервер проекта.');
  const { key } = await config.json();
  const url = new URL('https://api-maps.yandex.ru/v3/');
  url.search = new URLSearchParams({ apikey: key, lang: 'ru_RU' }).toString();
  await new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = url;
    script.onload = resolve;
    script.onerror = () => {
      script.remove();
      reject(new Error('Яндекс Карты не загрузились. Проверьте доступ к JS API и HTTP Referer для localhost.'));
    };
    document.head.append(script);
  });
  const sdk = window.ymaps3;
  if (!sdk) throw new Error('Яндекс не запустил JS API. Проверьте ключ и HTTP Referer для localhost.');
  let timeout;
  try {
    await Promise.race([sdk.ready, new Promise((_, reject) => {
      timeout = setTimeout(() => reject(new Error('Яндекс не подтвердил готовность JS API. Проверьте разрешённый HTTP Referer для localhost.')), 12000);
    })]);
  } finally {
    clearTimeout(timeout);
  }
  return sdk;
}

function getSdk() {
  if (!sdkPromise) sdkPromise = loadSdk().catch(error => {
    sdkPromise = undefined;
    throw error;
  });
  return sdkPromise;
}

function resetRoute() {
  if (feature) {
    map.removeChild(feature);
    feature = undefined;
  }
  status.textContent = '';
}

function renderRoute(sdk, route, center) {
  mapElement.hidden = false;
  if (!map) {
    map = new sdk.YMap(mapElement, { location: { center, zoom: 12 } });
    map.addChild(new sdk.YMapDefaultSchemeLayer());
    map.addChild(new sdk.YMapDefaultFeaturesLayer());
  }
  feature = new sdk.YMapFeature({
    geometry: route.geometry,
    style: { stroke: [{ color: '#1f5ad6', width: 5 }] },
  });
  map.addChild(feature);
  if (route.properties?.bounds) map.update({ location: { bounds: route.properties.bounds } });
}

swap.addEventListener('click', () => {
  [origin.value, destination.value] = [destination.value, origin.value];
  resetRoute();
});
form.addEventListener('input', resetRoute);
form.addEventListener('submit', async event => {
  event.preventDefault();
  resetRoute();
  let points;
  try {
    points = [readPoint(origin.value, 'Откуда'), readPoint(destination.value, 'Куда')];
  } catch (error) {
    status.textContent = error.message;
    return;
  }
  if (points[0][0] === points[1][0] && points[0][1] === points[1][1]) {
    status.textContent = 'Задайте разные точки отправления и назначения.';
    return;
  }

  const fields = [origin, destination, mode, swap, submit];
  fields.forEach(field => { field.disabled = true; });
  status.textContent = 'Строим маршрут…';
  try {
    const sdk = await getSdk();
    let route;
    try {
      const [first] = await sdk.route({ points, type: mode.value, bounds: true });
      route = first?.toRoute();
    } catch {
      status.textContent = 'Яндекс не вернул маршрут. Проверьте доступ к маршрутизации для этого ключа.';
      return;
    }
    if (!route?.geometry?.coordinates?.length) {
      status.textContent = 'Маршрут для выбранного транспорта не найден.';
      return;
    }
    renderRoute(sdk, route, points[0]);
    const { length, duration } = route.properties ?? {};
    const distanceText = Number.isFinite(length) ? new Intl.NumberFormat('ru', { maximumFractionDigits: 1 }).format(length / 1000) + ' км' : 'расстояние неизвестно';
    const durationText = Number.isFinite(duration) ? Math.ceil(duration / 60) + ' мин' : 'время неизвестно';
    status.textContent = distanceText + ' · ' + durationText + ' · стоимость не рассчитана';
  } catch (error) {
    status.textContent = error.message;
  } finally {
    fields.forEach(field => { field.disabled = false; });
  }
});
