# no-rest-boleto

Оценка бюджета поездки по открытым данным о билетах и гостиницах. На [сайте](https://no-rest-boleto.pages.dev/) можно посмотреть цены по городам и поискать варианты на даты. В Excel можно рассчитать бюджет на семестр и подставить его в свою смету.

## Что умеет

| Где | Что можно сделать |
| --- | --- |
| [Сайт](https://no-rest-boleto.pages.dev/) | Сравнить ориентиры из Москвы, посмотреть авиа и поезда на даты, отфильтровать гостиницы на карте |
| [Excel](excel/integration.md) | Посчитать авиа, поезд, автобус и проживание на семестр для нужного числа поездок и ночей |
| [Граф маршрутов](https://no-rest-boleto.pages.dev/coverage/) | Выбрать два города и транспорт, увидеть маршрут с ответвлениями и сумму билетов в каждом направлении |

Excel сначала ищет один билет на всё направление. Если подходящего билета на весь семестр нет, он подбирает цепочку. В обычной строке поездка туда и обратно считается по двум независимым маршрутам. Для поездки с остановками можно задать участки вручную.

## Покрытие планового калькулятора Excel

Толстые линии показывают выбранный маршрут, тонкие — другие направления из города отправления с ценой на весь семестр. В [интерактивном графе](https://no-rest-boleto.pages.dev/coverage/) можно нажать на узел ответвления, чтобы пересчитать маршрут до этого города.

[![Ветвистый граф маршрута Астрахань → Барнаул](site/coverage/network-preview.png)](https://no-rest-boleto.pages.dev/coverage/)

<details>
<summary>Географическая карта покрытия</summary>

На карте в README отмечены города отправления из проверяемого контура. Нажмите на метку, чтобы увидеть число городов с оценкой в одну сторону и в обе стороны. [Полноэкранная карта мира](https://no-rest-boleto.pages.dev/coverage/world.html) показывает города с однозначно сопоставленными координатами.

<!-- coverage-map:start -->
Снимок `2026-12-09T10:34:12 UTC`. Семестр `2027-02 — 2027-06`. Городов на карте — 1 544.

```geojson
{"type":"FeatureCollection","features":[
{"type":"Feature","geometry":{"type":"Point","coordinates":[48.05993,46.3588]},"properties":{"title":"Астрахань","description":"Туда: 195. Туда и обратно: 155. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[47.78066,52.02456]},"properties":{"title":"Балаково","description":"Туда: 179. Туда и обратно: 141. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[83.78357,53.34975]},"properties":{"title":"Барнаул","description":"Туда: 183. Туда и обратно: 146. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[34.41611,53.26353]},"properties":{"title":"Брянск","description":"Туда: 195. Туда и обратно: 154. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[31.27579,58.52099]},"properties":{"title":"Великий Новгород","description":"Туда: 195. Туда и обратно: 154. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[131.9113,43.13325]},"properties":{"title":"Владивосток","description":"Туда: 193. Туда и обратно: 147. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[40.31667,56.12667]},"properties":{"title":"Владимир","description":"Туда: 201. Туда и обратно: 160. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[44.5133,48.70805]},"properties":{"title":"Волгоград","description":"Туда: 198. Туда и обратно: 160. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[39.89781,59.21807]},"properties":{"title":"Вологда","description":"Туда: 198. Туда и обратно: 158. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[39.19193,51.66835]},"properties":{"title":"Воронеж","description":"Туда: 198. Туда и обратно: 160. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[28.74405,60.70922]},"properties":{"title":"Выборг","description":"Туда: 195. Туда и обратно: 154. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[43.46174,56.23822]},"properties":{"title":"Дзержинск","description":"Туда: 198. Туда и обратно: 160. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[37.8028,48.0159]},"properties":{"title":"Донецк","description":"Туда: 179. Туда и обратно: 141. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[60.64541,56.8431]},"properties":{"title":"Екатеринбург","description":"Туда: 203. Туда и обратно: 168. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[40.97665,57.00507]},"properties":{"title":"Иваново","description":"Туда: 195. Туда и обратно: 155. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[49.12333,55.78789]},"properties":{"title":"Казань","description":"Туда: 203. Туда и обратно: 169. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[20.45221,54.71043]},"properties":{"title":"Калининград","description":"Туда: 180. Туда и обратно: 141. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[36.26368,54.51359]},"properties":{"title":"Калуга","description":"Туда: 195. Туда и обратно: 154. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[49.6668,58.60353]},"properties":{"title":"Киров","description":"Туда: 201. Туда и обратно: 159. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[45.69665,51.02349]},"properties":{"title":"Красноармейск","description":"Туда: 105. Туда и обратно: 96. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[37.33861,55.82167]},"properties":{"title":"Красногорск","description":"Туда: 179. Туда и обратно: 141. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[65.34932,55.45905]},"properties":{"title":"Курган","description":"Туда: 183. Туда и обратно: 147. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[39.6,52.61667]},"properties":{"title":"Липецк","description":"Туда: 195. Туда и обратно: 154. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[37.61763,55.75579]},"properties":{"title":"Москва","description":"Туда: 247. Туда и обратно: 219. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[33.08558,68.97331]},"properties":{"title":"Мурманск","description":"Туда: 195. Туда и обратно: 154. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[44.00588,56.32687]},"properties":{"title":"Нижний Новгород","description":"Туда: 201. Туда и обратно: 162. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[82.89638,54.98327]},"properties":{"title":"Новосибирск","description":"Туда: 205. Туда и обратно: 172. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[73.36452,54.99135]},"properties":{"title":"Омск","description":"Туда: 201. Туда и обратно: 160. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[36.0995,52.96802]},"properties":{"title":"Орел","description":"Туда: 195. Туда и обратно: 154. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[55.10045,51.76665]},"properties":{"title":"Оренбург","description":"Туда: 195. Туда и обратно: 156. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[56.22697,58.00917]},"properties":{"title":"Пермь","description":"Туда: 201. Туда и обратно: 161. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[34.36404,61.77816]},"properties":{"title":"Петрозаводск","description":"Туда: 195. Туда и обратно: 154. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[158.63207,53.0584]},"properties":{"title":"Петропавловск-Камчатский","description":"Туда: 105. Туда и обратно: 96. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[43.07067,44.03977]},"properties":{"title":"Пятигорск","description":"Туда: 198. Туда и обратно: 160. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[39.75,47.25]},"properties":{"title":"Ростов-на-Дону","description":"Туда: 198. Туда и обратно: 160. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[50.16064,53.20377]},"properties":{"title":"Самара","description":"Туда: 199. Туда и обратно: 164. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[30.36091,59.93106]},"properties":{"title":"Санкт-Петербург","description":"Туда: 221. Туда и обратно: 188. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[46.01541,51.54618]},"properties":{"title":"Саратов","description":"Туда: 198. Туда и обратно: 160. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[32.04613,54.78141]},"properties":{"title":"Смоленск","description":"Туда: 195. Туда и обратно: 154. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[41.96834,45.04548]},"properties":{"title":"Ставрополь","description":"Туда: 179. Туда и обратно: 141. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[41.43961,52.73711]},"properties":{"title":"Тамбов","description":"Туда: 198. Туда и обратно: 159. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[35.92083,56.85867]},"properties":{"title":"Тверь","description":"Туда: 195. Туда и обратно: 156. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[38.59685,48.03876]},"properties":{"title":"Торез","description":"Туда: 180. Туда и обратно: 0. Других городов на карте: 1543.","marker-color":"#57606a"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[37.61754,54.19303]},"properties":{"title":"Тула","description":"Туда: 195. Туда и обратно: 154. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[48.38565,54.32148]},"properties":{"title":"Ульяновск","description":"Туда: 195. Туда и обратно: 155. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[135.07207,48.48144]},"properties":{"title":"Хабаровск","description":"Туда: 186. Туда и обратно: 145. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[47.26278,56.11677]},"properties":{"title":"Чебоксары","description":"Туда: 195. Туда и обратно: 154. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[61.43684,55.16444]},"properties":{"title":"Челябинск","description":"Туда: 198. Туда и обратно: 161. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[113.47119,52.0515]},"properties":{"title":"Чита","description":"Туда: 187. Туда и обратно: 145. Других городов на карте: 1543.","marker-color":"#0969da"}},
{"type":"Feature","geometry":{"type":"Point","coordinates":[37.85924,48.12678]},"properties":{"title":"Ясиноватая","description":"Туда: 68. Туда и обратно: 65. Других городов на карте: 1543.","marker-color":"#0969da"}}
]}
```
<!-- coverage-map:end -->

</details>

Проверяемый контур включает 50 городов отправления и 60 назначений. Это отдельная выборка из всего каталога. Числа по этой выборке, выбранные фильтры и список пробелов есть в [отчёте по ценовым путям](data/route-coverage/routing.md). Причины пропусков по видам транспорта и месяцам есть в [матрице покрытия](data/route-coverage/README.md).

### Ограничения и допущения

- **Покрытие зависит от направления, семестра и фильтров.** Для каждого билета требуется положительная цена на каждый месяц семестра. Тариф туда не копируется для обратного направления. `#Н/Д` означает нехватку данных для бюджета при выбранных условиях. Причина видна в колонке W.
- **Авиа — ориентиры из кэша Aviasales.** При наличии применимого исторического ориентира используется резерв АТОР. Багаж в кэше не определён. При запросе багажа применяется надбавка из книги.
- **Поезд и автобус — справочные тарифы.** Фильтр ЖД учитывает выбранные классы и фирменность. Наземная сезонность пока не оценена. Гостиницы рассчитываются по предложениям Островка после фильтров, заданных в книге.
- **Индексы задают сценарий бюджета.** Для применимых российских направлений используются индексы широких категорий Росстата. Для остальных направлений применяется сценарий роста цен в рублях. Отдельного прогноза курса и местных цен нет. [Методика и источники индексов](docs/planning.md)
- **Пересадки считаются по билетам.** Допускаются до двух известных пересадок, включая внутренние авиапересадки. Если их число неизвестно, расчёт отмечает, что лимит не проверен. Расписание, время стыковки, переезды между вокзалами и ночёвки при пересадке в сумму билетов не входят. [Правила подбора](docs/automatic-routing.md)

## Как пользоваться

**На сайте** выберите город. Для покупки проверьте цену и наличие билета у поставщика на свои даты.

**В Excel** укажите год запуска, семестр, число поездок, город отправления и город прибытия. Выберите порядок видов транспорта и настройку багажа. Для Астрахани → Воронежа на карте можно отдельно посмотреть цену туда и цену обратно. В Excel строка без ID и номера участка сложит эти цены и умножит результат на число поездок. В J будет сумма, в V — выбранный транспорт, в W — путь и ограничения.

**Поставить в свою книгу** можно через отдельный лист расчёта. Свою смету удобно связать с ним формулой по ID. [Пошаговая инструкция для Excel с любой структурой листов](excel/integration.md)

## Данные и запуск

| Что нужно | Где посмотреть |
| --- | --- |
| Цены для сайта | [Снимок цен](data/prices.json) и `data/hotels/` |
| Семестровые тарифы для Excel | [Компактный каталог](data/planning-excel.json) и [правила расчёта](docs/planning.md) |
| Исторические авиаориентиры | [Сбор и проверка данных АТОР](docs/research-collection.md) |
| Причины пробелов в ценах | [Проверка покрытия](docs/route-coverage.md) |
| Макрос для готового листа «Справочник» | [Описание обновления цен](excel/README.md) |

<details>
<summary>Запуск и публикация сайта</summary>

Локально с функциями поиска

```sh
node netlify/build-data.mjs
node netlify/dev-server.mjs 8888
```

В Cloudflare Pages задайте build command `node netlify/build-data.mjs`, выходную папку `site` и секрет `TRAVELPAYOUTS_TOKEN`. С тем же секретом в окружении можно запустить сбор отдельных городов.

```sh
pip install -r requirements.txt
python -m collector.collect --cities "Казань,Сочи"
```

Чтобы обновить карту для конкретного снимка, после сборки каталога выполните `python -m collector.routing_report`, затем `python -m collector.coverage_map --readme README.md`.

</details>
