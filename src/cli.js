#!/usr/bin/env node

import fs from "node:fs";
import path from "node:path";
import process from "node:process";
import XLSX from "xlsx";

const DEFAULT_INPUT = "1.xlsx";
const DEFAULT_OUTPUT_DIR = "results";
const DEFAULT_ADDRESS_COLUMN = 4;
const REQUEST_TIMEOUT_MS = 15000;
const USER_AGENT =
  "CadastrAddressEntities/0.1 (+local command line research tool)";

function normalizeSource(source) {
  const value = source.trim();
  const lower = value.toLowerCase();

  if (lower === "2gis" || lower === "twogis" || lower === "двегис") {
    return "TwoGis";
  }

  if (
    lower === "2gisscrape" ||
    lower === "twogisscrape" ||
    lower === "2gis-scrape" ||
    lower === "twogis-scrape" ||
    lower === "двегисскрейп"
  ) {
    return "TwoGisScrape";
  }

  if (lower === "yandexmaps" || lower === "yandex" || lower === "яндекс") {
    return "YandexMaps";
  }

  if (
    lower === "yandexscrape" ||
    lower === "yandex-scrape" ||
    lower === "яндексскрейп" ||
    lower === "яндекс-скрейп"
  ) {
    return "YandexScrape";
  }

  if (lower === "openstreetmap" || lower === "osm") {
    return "OpenStreetMap";
  }

  return value;
}

function parseArgs(argv) {
  const args = {
    input: DEFAULT_INPUT,
    outDir: DEFAULT_OUTPUT_DIR,
    addressColumn: DEFAULT_ADDRESS_COLUMN,
    limit: 0,
    delayMs: 900,
    delayJitterMs: 0,
    stages: 1,
    stageDelayMs: 0,
    stopOnCaptcha: false,
    sources: ["rusprofile.ru", "checko.ru", "OpenStreetMap"]
  };

  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index];
    const next = argv[index + 1];

    if (arg === "--input" || arg === "-i") {
      args.input = next;
      index += 1;
    } else if (arg === "--out" || arg === "-o") {
      args.outDir = next;
      index += 1;
    } else if (arg === "--address-column" || arg === "--addr-col") {
      args.addressColumn = Math.max(1, Number(next) || DEFAULT_ADDRESS_COLUMN);
      index += 1;
    } else if (arg === "--limit") {
      args.limit = Number(next) || 0;
      index += 1;
    } else if (arg === "--delay") {
      args.delayMs = Number(next) || 0;
      index += 1;
    } else if (arg === "--delay-jitter") {
      args.delayJitterMs = Number(next) || 0;
      index += 1;
    } else if (arg === "--stages") {
      args.stages = Math.max(1, Number(next) || 1);
      index += 1;
    } else if (arg === "--stage-delay") {
      args.stageDelayMs = Number(next) || 0;
      index += 1;
    } else if (arg === "--stop-on-captcha") {
      args.stopOnCaptcha = true;
    } else if (arg === "--sources") {
      args.sources = next.split(",").map(normalizeSource).filter(Boolean);
      index += 1;
    } else if (arg === "--help" || arg === "-h") {
      printHelp();
      process.exit(0);
    }
  }

  return args;
}

function printHelp() {
  console.log(`
Поиск юридических лиц по адресам из XLSX

Запуск:
  node ./src/cli.js --input 1.xlsx --out results

Параметры:
  -i, --input <file>       XLSX-файл, по умолчанию 1.xlsx
  -o, --out <dir>          Папка для результата, по умолчанию results
      --address-column <n> Номер колонки с адресами, по умолчанию 4
      --limit <number>     Обработать только первые N адресов
      --delay <ms>         Пауза между адресами, по умолчанию 900
      --delay-jitter <ms>  Случайная добавка к паузе от 0 до N миллисекунд
      --stages <number>    Количество этапов; после первого идут только адреса с ошибками
      --stage-delay <ms>   Пауза между этапами
      --stop-on-captcha    Отключить scrape-источник после captcha/anti-bot ответа
      --sources <list>     Источники через запятую: rusprofile.ru,checko.ru,OpenStreetMap,YandexMaps,TwoGis,YandexScrape,TwoGisScrape
  -h, --help               Показать справку

Опционально:
  DADATA_API_KEY=<token> node ./src/cli.js
  YANDEX_MAPS_API_KEY=<token> node ./src/cli.js --sources YandexMaps
  TWOGIS_API_KEY=<token> node ./src/cli.js --sources TwoGis
`);
}

function cellToString(value) {
  if (value === null || value === undefined) {
    return "";
  }

  return String(value).trim();
}

function readRows(inputFile, addressColumn) {
  if (!fs.existsSync(inputFile)) {
    throw new Error(`Файл не найден: ${inputFile}`);
  }

  const workbook = XLSX.readFile(inputFile, { cellDates: false });
  const sheetName = workbook.SheetNames[0];

  if (!sheetName) {
    return [];
  }

  const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], {
    header: 1,
    defval: ""
  });

  const addressColumnIndex = Math.max(0, addressColumn - 1);

  return rows
    .slice(1)
    .map((row, index) => ({
      rowNumber: index + 2,
      number: cellToString(row[0]),
      cadastralNumber: cellToString(row[1]),
      area: cellToString(row[2]),
      address: cellToString(row[addressColumnIndex]),
      commercialShare: cellToString(row[4])
    }))
    .filter((row) => row.address);
}

function normalizeWhitespace(value) {
  return value.replace(/\s+/g, " ").trim();
}

function stripHtml(value) {
  return normalizeWhitespace(
    value
      .replace(/<script[\s\S]*?<\/script>/gi, " ")
      .replace(/<style[\s\S]*?<\/style>/gi, " ")
      .replace(/<[^>]+>/g, " ")
      .replace(/&quot;/g, "\"")
      .replace(/&#x27;/g, "'")
      .replace(/&amp;/g, "&")
      .replace(/&lt;/g, "<")
      .replace(/&gt;/g, ">")
  );
}

function decodeHtmlEntities(value) {
  return value
    .replace(/&quot;/g, "\"")
    .replace(/&#x27;/g, "'")
    .replace(/&#39;/g, "'")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">");
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function findMatchingBrace(text, startIndex) {
  let depth = 0;
  let inString = false;
  let escaped = false;

  for (let index = startIndex; index < text.length; index += 1) {
    const char = text[index];

    if (inString) {
      if (escaped) {
        escaped = false;
      } else if (char === "\\") {
        escaped = true;
      } else if (char === "\"") {
        inString = false;
      }

      continue;
    }

    if (char === "\"") {
      inString = true;
    } else if (char === "{") {
      depth += 1;
    } else if (char === "}") {
      depth -= 1;

      if (depth === 0) {
        return index;
      }
    }
  }

  return -1;
}

function extractJsonObjectsAfterKey(text, key) {
  const objects = [];
  let searchFrom = 0;

  while (searchFrom < text.length) {
    const keyIndex = text.indexOf(key, searchFrom);

    if (keyIndex === -1) {
      break;
    }

    const objectStart = text.indexOf("{", keyIndex + key.length);

    if (objectStart === -1) {
      break;
    }

    const objectEnd = findMatchingBrace(text, objectStart);

    if (objectEnd === -1) {
      searchFrom = objectStart + 1;
      continue;
    }

    try {
      objects.push(JSON.parse(text.slice(objectStart, objectEnd + 1)));
    } catch {
      // Embedded state often contains escaped or partial objects; skip bad slices.
    }

    searchFrom = objectEnd + 1;
  }

  return objects;
}

function extractJsonScriptObjects(html) {
  const objects = [];
  const scriptRegex = /<script[^>]+(?:type="application\/json"|id="__NEXT_DATA__")[^>]*>([\s\S]*?)<\/script>/gi;
  let match;

  while ((match = scriptRegex.exec(html)) !== null) {
    const raw = decodeHtmlEntities(match[1] || "").trim();

    if (!raw || !raw.startsWith("{")) {
      continue;
    }

    try {
      objects.push(JSON.parse(raw));
    } catch {
      // Ignore non-JSON scripts.
    }
  }

  return objects;
}

function extractJsonAssignmentObjects(html, markers) {
  const objects = [];

  for (const marker of markers) {
    let searchFrom = 0;

    while (searchFrom < html.length) {
      const markerIndex = html.indexOf(marker, searchFrom);

      if (markerIndex === -1) {
        break;
      }

      const objectStart = html.indexOf("{", markerIndex + marker.length);

      if (objectStart === -1) {
        break;
      }

      const objectEnd = findMatchingBrace(html, objectStart);

      if (objectEnd === -1) {
        searchFrom = objectStart + 1;
        continue;
      }

      try {
        objects.push(JSON.parse(decodeHtmlEntities(html.slice(objectStart, objectEnd + 1))));
      } catch {
        // Ignore script fragments that are not plain JSON.
      }

      searchFrom = objectEnd + 1;
    }
  }

  return objects;
}

function walkJson(value, visit, seen = new Set()) {
  if (!value || typeof value !== "object" || seen.has(value)) {
    return;
  }

  seen.add(value);
  visit(value);

  if (Array.isArray(value)) {
    for (const item of value) {
      walkJson(item, visit, seen);
    }

    return;
  }

  for (const item of Object.values(value)) {
    walkJson(item, visit, seen);
  }
}

function collectScrapedResultsFromJson(jsonObjects, source, fallbackAddress) {
  const results = [];

  for (const root of jsonObjects) {
    walkJson(root, (item) => {
      if (Array.isArray(item) || typeof item !== "object") {
        return;
      }

      const name =
        item.CompanyMetaData?.name ||
        item.company?.name ||
        item.firm?.name ||
        item.legal_name ||
        item.legalName ||
        item.name ||
        item.title ||
        item.short_name ||
        item.shortName;
      const address =
        item.CompanyMetaData?.Address?.formatted ||
        item.CompanyMetaData?.address ||
        item.full_address_name ||
        item.address_name ||
        item.addressName ||
        item.address?.formatted ||
        item.address?.full_name ||
        item.address?.name ||
        item.address ||
        item.description ||
        "";

      if (typeof name !== "string" || name.length < 2) {
        return;
      }

      const rubrics = [
        ...(item.CompanyMetaData?.Categories || []),
        ...(item.rubrics || []),
        ...(item.Categories || []),
        ...(item.categories || [])
      ]
        .map((rubric) => rubric?.name || rubric?.title || rubric)
        .filter((rubric) => typeof rubric === "string")
        .join(", ");
      const phones = [
        ...(item.CompanyMetaData?.Phones || []),
        ...(item.Phones || []),
        ...(item.phones || []),
        ...(item.contact_groups || []).flatMap((group) => group.contacts || [])
      ]
        .map((phone) => phone.formatted || phone.number || phone.text || phone.value)
        .filter(Boolean)
        .join(", ");
      const url =
        item.CompanyMetaData?.url ||
        item.url ||
        item.link ||
        item.permalink ||
        item.href ||
        (source === "YandexScrape" ? "https://yandex.ru/maps" : "https://2gis.ru/");
      const externalId = item.id || item.CompanyMetaData?.id || item.company?.id || item.firm?.id || "";
      const schedule =
        item.CompanyMetaData?.Hours?.text ||
        item.schedule_name ||
        item.schedule?.description ||
        item.schedule?.text ||
        "";
      const snippet = [rubrics, phones ? `тел. ${phones}` : "", schedule]
        .filter(Boolean)
        .join("; ");

      if (!address && !snippet) {
        return;
      }

      results.push({
        source,
        name,
        url,
        snippet,
        externalId: cellToString(externalId),
        address: typeof address === "string" ? address : "",
        confidence: getConfidence(`${name} ${typeof address === "string" ? address : ""} ${snippet}`, fallbackAddress)
      });
    });
  }

  return results;
}

async function fetchPublicHtml(url, source) {
  const response = await fetchWithTimeout(url, {
    headers: {
      Accept: "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
      "Cache-Control": "no-cache",
      Referer: source === "YandexScrape" ? "https://yandex.ru/maps/" : "https://2gis.ru/"
    }
  });

  if (!response.ok) {
    throw new Error(`${source}: HTTP ${response.status}`);
  }

  const html = await response.text();
  const finalUrl = response.url || url;

  if (source === "YandexScrape" && (/showcaptcha/i.test(finalUrl) || /captcha|робот/i.test(html))) {
    throw new Error("YandexScrape: Яндекс вернул captcha, скрейпинг невозможен без ручного доступа");
  }

  if (source === "TwoGisScrape" && (/\/museum/i.test(finalUrl) || /museum\?return_url/i.test(html))) {
    throw new Error("TwoGisScrape: 2ГИС вернул anti-bot страницу museum");
  }

  return html;
}

async function fetchWithTimeout(url, options = {}) {
  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), REQUEST_TIMEOUT_MS);

  try {
    return await fetch(url, {
      ...options,
      signal: controller.signal,
      headers: {
        "User-Agent": USER_AGENT,
        "Accept-Language": "ru-RU,ru;q=0.9,en;q=0.4",
        ...(options.headers || {})
      }
    });
  } finally {
    clearTimeout(timeout);
  }
}

function decodeDuckUrl(value) {
  try {
    const url = new URL(value, "https://duckduckgo.com");
    const uddg = url.searchParams.get("uddg");
    return uddg ? decodeURIComponent(uddg) : url.toString();
  } catch {
    return value;
  }
}

function getConfidence(text, address) {
  const haystack = text.toLowerCase();
  const parts = address
    .toLowerCase()
    .replace(/челябинская область|челябинская обл\.?/g, "")
    .split(/[,\s]+/)
    .map((part) => part.replace(/[^\p{L}\p{N}/-]/gu, ""))
    .filter((part) => part.length > 2);

  const matches = parts.filter((part) => haystack.includes(part)).length;

  if (matches >= Math.min(5, parts.length)) {
    return "high";
  }

  if (matches >= 3) {
    return "medium";
  }

  return "low";
}

async function searchDuckDuckGo(address, site) {
  const query = [`site:${site}`, `"${address}"`, "ООО OR АО OR ИНН"].join(" ");
  const url = `https://duckduckgo.com/html/?q=${encodeURIComponent(query)}`;
  const response = await fetchWithTimeout(url);

  if (!response.ok) {
    throw new Error(`${site}: HTTP ${response.status}`);
  }

  const html = await response.text();
  const blocks = html.match(/<div class="result[\s\S]*?<\/div>\s*<\/div>/g) || [];

  return blocks.slice(0, 8).flatMap((block) => {
    const linkMatch = block.match(/<a[^>]+class="result__a"[^>]+href="([^"]+)"[^>]*>([\s\S]*?)<\/a>/i);
    const snippetMatch = block.match(/<a[^>]+class="result__snippet"[^>]*>([\s\S]*?)<\/a>/i);

    if (!linkMatch?.[1]) {
      return [];
    }

    const title = stripHtml(linkMatch?.[2] || site);
    const snippet = stripHtml(snippetMatch?.[1] || "");
    const urlFromResult = decodeDuckUrl(linkMatch[1]);

    return [{
      source: site,
      name: title,
      url: urlFromResult,
      snippet,
      externalId: "",
      address: "",
      confidence: getConfidence(`${title} ${snippet}`, address)
    }];
  });
}

async function searchOpenStreetMap(address) {
  const geoUrl = `https://nominatim.openstreetmap.org/search?format=json&limit=1&countrycodes=ru&q=${encodeURIComponent(address)}`;
  const geoResponse = await fetchWithTimeout(geoUrl);

  if (!geoResponse.ok) {
    throw new Error(`OpenStreetMap geocode: HTTP ${geoResponse.status}`);
  }

  const places = await geoResponse.json();
  const place = places[0];

  if (!place) {
    return [];
  }

  const query = `
    [out:json][timeout:10];
    (
      node(around:35,${place.lat},${place.lon})["name"];
      way(around:35,${place.lat},${place.lon})["name"];
      relation(around:35,${place.lat},${place.lon})["name"];
    );
    out tags center 25;
  `;

  const overpassResponse = await fetchWithTimeout("https://overpass-api.de/api/interpreter", {
    method: "POST",
    body: query,
    headers: {
      "Content-Type": "text/plain"
    }
  });

  if (!overpassResponse.ok) {
    throw new Error(`OpenStreetMap objects: HTTP ${overpassResponse.status}`);
  }

  const data = await overpassResponse.json();

  return (data.elements || [])
    .filter((element) => {
      const tags = element.tags || {};
      return Boolean(tags.name && (tags.office || tags.shop || tags.amenity || tags.craft || tags.operator || tags.brand));
    })
    .slice(0, 12)
    .map((element) => {
      const tags = element.tags || {};
      const details = [tags.office, tags.shop, tags.amenity, tags.craft, tags.brand, tags.operator]
        .filter(Boolean)
        .join(", ");

      return {
        source: "OpenStreetMap",
        name: tags.name || "Организация из OSM",
        url: `https://www.openstreetmap.org/${element.type}/${element.id}`,
        snippet: details || "Объект с названием рядом с найденным зданием. Это ориентир, не запись ЕГРЮЛ.",
        externalId: String(element.id),
        address: place.display_name || "",
        confidence: "medium"
      };
    });
}

function yandexFeatureToResult(feature, fallbackAddress, note = "") {
  const properties = feature.properties || {};
  const company = properties.CompanyMetaData || {};
  const geocoder = properties.GeocoderMetaData || {};
  const name = company.name || properties.name || geocoder.text || "Организация Яндекс.Карт";
  const companyAddress =
    company.Address?.formatted || company.address || geocoder.text || properties.description || "";
  const categories = (company.Categories || [])
    .map((category) => category.name)
    .filter(Boolean)
    .join(", ");
  const phones = (company.Phones || [])
    .map((phone) => phone.formatted || phone.number)
    .filter(Boolean)
    .join(", ");
  const url = company.url || company.Link?.href || company.links?.[0]?.href || "https://yandex.ru/maps";
  const snippetParts = [
    categories,
    phones ? `тел. ${phones}` : "",
    company.Hours?.text || "",
    note
  ].filter(Boolean);

  return {
    source: "YandexMaps",
    name,
    url,
    snippet: snippetParts.join("; "),
    externalId: company.id || properties.id || "",
    address: companyAddress,
    confidence: getConfidence(`${name} ${companyAddress} ${properties.description || ""}`, fallbackAddress)
  };
}

async function requestYandexMaps(params) {
  const token = process.env.YANDEX_MAPS_API_KEY;

  if (!token) {
    throw new Error("YandexMaps: задайте YANDEX_MAPS_API_KEY");
  }

  const url = new URL("https://search-maps.yandex.ru/v1/");

  for (const [key, value] of Object.entries({
    apikey: token,
    lang: "ru_RU",
    ...params
  })) {
    if (value !== undefined && value !== "") {
      url.searchParams.set(key, String(value));
    }
  }

  const response = await fetchWithTimeout(url.toString());

  if (!response.ok) {
    throw new Error(`YandexMaps: HTTP ${response.status}`);
  }

  return response.json();
}

async function searchYandexMaps(address) {
  const direct = await requestYandexMaps({
    text: address,
    type: "biz",
    results: 50
  });
  const directFeatures = direct.features || [];
  const results = directFeatures.map((feature) => yandexFeatureToResult(feature, address, "поиск по адресу"));

  const geo = await requestYandexMaps({
    text: address,
    type: "geo",
    results: 1
  });
  const coordinates = geo.features?.[0]?.geometry?.coordinates;

  if (Array.isArray(coordinates) && coordinates.length >= 2) {
    const [lon, lat] = coordinates;
    const nearby = await requestYandexMaps({
      text: "организация",
      type: "biz",
      ll: `${lon},${lat}`,
      spn: "0.0005,0.0005",
      rspn: 1,
      results: 50
    });

    results.push(
      ...(nearby.features || []).map((feature) =>
        yandexFeatureToResult(feature, address, "поиск организаций вокруг координат здания")
      )
    );
  }

  return results;
}

function yandexCompanyMetaToResult(company, fallbackAddress) {
  const name = company.name || company.title || "Организация Яндекс.Карт";
  const address = company.Address?.formatted || company.address || company.description || "";
  const categories = (company.Categories || company.categories || [])
    .map((category) => category.name || category.title || category)
    .filter(Boolean)
    .join(", ");
  const phones = (company.Phones || company.phones || [])
    .map((phone) => phone.formatted || phone.number || phone.text || phone.value)
    .filter(Boolean)
    .join(", ");
  const snippet = [categories, phones ? `тел. ${phones}` : "", company.Hours?.text || company.hours?.text || ""]
    .filter(Boolean)
    .join("; ");

  return {
    source: "YandexScrape",
    name,
    url: company.url || company.Link?.href || "https://yandex.ru/maps",
    snippet,
    externalId: company.id || "",
    address,
    confidence: getConfidence(`${name} ${address} ${snippet}`, fallbackAddress)
  };
}

async function searchYandexScrape(address) {
  const url = `https://yandex.ru/maps/?text=${encodeURIComponent(address)}`;
  const html = await fetchPublicHtml(url, "YandexScrape");
  const companyObjects = extractJsonObjectsAfterKey(html, "\"CompanyMetaData\"");
  const directResults = companyObjects.map((company) => yandexCompanyMetaToResult(company, address));
  const stateObjects = [
    ...extractJsonScriptObjects(html),
    ...extractJsonAssignmentObjects(html, [
      "window.__INITIAL_STATE__",
      "__INITIAL_STATE__",
      "window.initialState",
      "initialState"
    ])
  ];
  const stateResults = collectScrapedResultsFromJson(stateObjects, "YandexScrape", address);

  const results = uniqResults([...directResults, ...stateResults]);

  if (results.length === 0) {
    throw new Error("YandexScrape: в публичном HTML не найдены встроенные данные организаций");
  }

  return results;
}

async function requestTwoGis(params) {
  const token = process.env.TWOGIS_API_KEY || process.env.DGIS_API_KEY || process.env.TWOGIS_KEY;

  if (!token) {
    throw new Error("TwoGis: задайте TWOGIS_API_KEY");
  }

  const url = new URL("https://catalog.api.2gis.com/3.0/items");

  for (const [key, value] of Object.entries({
    key: token,
    locale: "ru_RU",
    ...params
  })) {
    if (value !== undefined && value !== "") {
      url.searchParams.set(key, String(value));
    }
  }

  const response = await fetchWithTimeout(url.toString());

  if (!response.ok) {
    throw new Error(`TwoGis: HTTP ${response.status}`);
  }

  const data = await response.json();

  if (data.meta?.code && data.meta.code !== 200) {
    throw new Error(`TwoGis: ${data.meta.error?.message || `code ${data.meta.code}`}`);
  }

  return data;
}

function twoGisContacts(item) {
  return (item.contact_groups || [])
    .flatMap((group) => group.contacts || [])
    .map((contact) => contact.text || contact.value || contact.comment)
    .filter(Boolean)
    .join(", ");
}

function twoGisRubrics(item) {
  return (item.rubrics || [])
    .map((rubric) => rubric.name)
    .filter(Boolean)
    .join(", ");
}

function twoGisSchedule(item) {
  if (typeof item.schedule_name === "string") {
    return item.schedule_name;
  }

  if (typeof item.schedule?.description === "string") {
    return item.schedule.description;
  }

  return "";
}

function twoGisBranchToResult(item, fallbackAddress, buildingAddress) {
  const address = item.full_address_name || item.address_name || item.address?.full_name || buildingAddress || "";
  const contacts = twoGisContacts(item);
  const rubrics = twoGisRubrics(item);
  const schedule = twoGisSchedule(item);
  const itin = item.itin ? `ИНН ${item.itin}` : "";
  const details = [rubrics, contacts ? `контакты: ${contacts}` : "", schedule, itin].filter(Boolean);

  return {
    source: "TwoGis",
    name: item.name || "Организация 2ГИС",
    url: item.id ? `https://2gis.ru/search/${encodeURIComponent(item.name || item.id)}` : "https://2gis.ru/",
    snippet: details.join("; "),
    externalId: item.id || "",
    address,
    confidence: getConfidence(`${item.name || ""} ${address}`, fallbackAddress)
  };
}

async function searchTwoGis(address) {
  const buildingData = await requestTwoGis({
    q: address,
    type: "building",
    page_size: 5,
    fields: "items.point,items.full_address_name,items.address_name"
  });
  const building = buildingData.result?.items?.[0];

  if (!building?.id) {
    return [];
  }

  const results = [];
  const pageSize = 50;
  const maxPages = 10;

  for (let page = 1; page <= maxPages; page += 1) {
    const branchesData = await requestTwoGis({
      building_id: building.id,
      type: "branch",
      search_type: "indoor",
      page,
      page_size: pageSize,
      fields: [
        "items.address",
        "items.address_name",
        "items.full_address_name",
        "items.rubrics",
        "items.contact_groups",
        "items.schedule",
        "items.schedule_name",
        "items.itin"
      ].join(",")
    });
    const branches = branchesData.result?.items || [];

    results.push(
      ...branches.map((item) =>
        twoGisBranchToResult(item, address, building.full_address_name || building.address_name || "")
      )
    );

    if (branches.length < pageSize) {
      break;
    }
  }

  return results;
}

async function searchTwoGisScrape(address) {
  const urls = [
    `https://2gis.ru/search/${encodeURIComponent(address)}`,
    `https://2gis.ru/chelyabinsk/search/${encodeURIComponent(address)}`
  ];
  const errors = [];

  for (const url of urls) {
    try {
      const html = await fetchPublicHtml(url, "TwoGisScrape");
      const stateObjects = [
        ...extractJsonScriptObjects(html),
        ...extractJsonAssignmentObjects(html, [
          "window.__INITIAL_STATE__",
          "__INITIAL_STATE__",
          "window.__data__",
          "__data__",
          "window.initialState",
          "initialState"
        ])
      ];
      const results = collectScrapedResultsFromJson(stateObjects, "TwoGisScrape", address);

      if (results.length > 0) {
        return uniqResults(results);
      }
    } catch (error) {
      errors.push(error instanceof Error ? error.message : String(error));
    }
  }

  throw new Error(
    errors.length > 0
      ? errors.join(" | ")
      : "TwoGisScrape: в публичном HTML не найдены встроенные данные организаций"
  );
}

function isCaptchaLikeError(message) {
  return /captcha|showcaptcha|anti-bot|museum|робот/i.test(message);
}

async function searchDadata(address) {
  const token = process.env.DADATA_API_KEY;

  if (!token) {
    return [];
  }

  const response = await fetchWithTimeout("https://suggestions.dadata.ru/suggestions/api/4_1/rs/suggest/party", {
    method: "POST",
    headers: {
      Authorization: `Token ${token}`,
      "Content-Type": "application/json",
      Accept: "application/json"
    },
    body: JSON.stringify({ query: address, count: 10 })
  });

  if (!response.ok) {
    throw new Error(`DaData: HTTP ${response.status}`);
  }

  const data = await response.json();

  return (data.suggestions || []).map((suggestion) => {
    const details = [
      suggestion.data?.inn ? `ИНН ${suggestion.data.inn}` : "",
      suggestion.data?.ogrn ? `ОГРН ${suggestion.data.ogrn}` : "",
      suggestion.data?.state?.status ? `статус ${suggestion.data.state.status}` : ""
    ].filter(Boolean);

    return {
      source: "DaData",
      name: suggestion.value || "Юридическое лицо",
      url: suggestion.data?.inn ? `https://egrul.nalog.ru/index.html` : "https://egrul.nalog.ru/",
      snippet: details.join(", "),
      externalId: suggestion.data?.inn || suggestion.data?.ogrn || "",
      address: suggestion.data?.address?.value || "",
      confidence: getConfidence(`${suggestion.data?.address?.value || ""} ${suggestion.value || ""}`, address)
    };
  });
}

function uniqResults(results) {
  const seen = new Set();

  return results.filter((result) => {
    const key = `${result.source}|${result.name}|${result.url}`.toLowerCase();

    if (seen.has(key)) {
      return false;
    }

    seen.add(key);
    return true;
  });
}

async function searchAddress(address, enabledSources) {
  const tasks = [];
  const errors = [];
  const captchaSources = [];

  for (const source of enabledSources) {
    if (source === "OpenStreetMap") {
      tasks.push({ source, promise: searchOpenStreetMap(address) });
    } else if (source === "YandexMaps") {
      tasks.push({ source, promise: searchYandexMaps(address) });
    } else if (source === "YandexScrape") {
      tasks.push({ source, promise: searchYandexScrape(address) });
    } else if (source === "TwoGis") {
      tasks.push({ source, promise: searchTwoGis(address) });
    } else if (source === "TwoGisScrape") {
      tasks.push({ source, promise: searchTwoGisScrape(address) });
    } else {
      tasks.push({ source, promise: searchDuckDuckGo(address, source) });
    }
  }

  if (process.env.DADATA_API_KEY) {
    tasks.push({ source: "DaData", promise: searchDadata(address) });
  }

  const settled = await Promise.allSettled(tasks.map((task) => task.promise));
  const results = settled.flatMap((item, index) => {
    if (item.status === "fulfilled") {
      return item.value;
    }

    const taskSource = tasks[index]?.source || "source";
    const message = item.reason instanceof Error ? item.reason.message : String(item.reason);
    errors.push(message);

    if ((taskSource === "YandexScrape" || taskSource === "TwoGisScrape") && isCaptchaLikeError(message)) {
      captchaSources.push(taskSource);
    }

    return [];
  });

  const scores = { high: 3, medium: 2, low: 1 };

  return {
    results: uniqResults(results).sort((a, b) => scores[b.confidence] - scores[a.confidence]),
    errors,
    captchaSources: [...new Set(captchaSources)]
  };
}

function csvEscape(value) {
  const text = cellToString(value);
  return /[",\r\n;]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}

function toCsv(rows) {
  const header = [
    "stage",
    "attempt_status",
    "row_number",
    "cadastral_number",
    "source_address",
    "entity_name",
    "entity_address",
    "source",
    "confidence",
    "external_id",
    "url",
    "snippet",
    "errors"
  ];

  const lines = rows.map((row) => header.map((key) => csvEscape(row[key])).join(";"));

  return [header.join(";"), ...lines].join("\r\n");
}

function formatProgress(done, total, dataAddresses, foundRows, errorAddresses, sourceErrors) {
  const width = 28;
  const ratio = total === 0 ? 1 : done / total;
  const filled = Math.round(width * ratio);
  const bar = `${"#".repeat(filled)}${"-".repeat(width - filled)}`;
  const percent = Math.round(ratio * 100).toString().padStart(3, " ");

  return [
    `[${bar}] ${percent}%`,
    `обработано ${done}/${total}`,
    `с данными ${dataAddresses}`,
    `записей ${foundRows}`,
    `ошибки ${errorAddresses} адр./${sourceErrors} ист.`
  ].join(" | ");
}

function writeProgress(done, total, dataAddresses, foundRows, errorAddresses, sourceErrors, currentAddress = "") {
  const line = `${formatProgress(done, total, dataAddresses, foundRows, errorAddresses, sourceErrors)} ${currentAddress}`.slice(0, process.stdout.columns || 120);
  process.stdout.write(`\r${line.padEnd(process.stdout.columns || 120, " ")}`);
}

function getDelayWithJitter(delayMs, delayJitterMs) {
  if (delayJitterMs <= 0) {
    return delayMs;
  }

  return delayMs + Math.floor(Math.random() * (delayJitterMs + 1));
}

function rowKey(row) {
  return `${row.rowNumber}|${row.address}`;
}

async function main() {
  const args = parseArgs(process.argv.slice(2));
  const inputPath = path.resolve(args.input);
  const outDir = path.resolve(args.outDir);
  const startedAt = new Date();
  const rows = readRows(inputPath, args.addressColumn);
  const selectedRows = args.limit > 0 ? rows.slice(0, args.limit) : rows;
  const allResults = [];
  let totalFound = 0;
  let totalErrors = 0;
  let processedAttempts = 0;
  const dataAddressKeys = new Set();
  const errorAddressKeys = new Set();
  const disabledSources = new Set();

  fs.mkdirSync(outDir, { recursive: true });

  console.log(`Файл: ${inputPath}`);
  console.log(`Колонка с адресами: ${args.addressColumn}`);
  console.log(`Адресов к обработке: ${selectedRows.length}`);
  console.log(`Папка результата: ${outDir}`);
  console.log(`Источники: ${args.sources.join(", ")}${process.env.DADATA_API_KEY ? ", DaData" : ""}`);
  console.log(`Пауза между адресами: ${args.delayMs} мс${args.delayJitterMs > 0 ? ` + случайно 0-${args.delayJitterMs} мс` : ""}`);
  console.log(`Этапов обработки: ${args.stages}${args.stageDelayMs > 0 ? `, пауза между этапами: ${args.stageDelayMs} мс` : ""}`);
  if (args.sources.includes("YandexMaps") && !process.env.YANDEX_MAPS_API_KEY) {
    console.log("YandexMaps включен, но YANDEX_MAPS_API_KEY не задан: источник вернет ошибку по каждому адресу.");
  }
  if (args.sources.includes("TwoGis") && !process.env.TWOGIS_API_KEY && !process.env.DGIS_API_KEY && !process.env.TWOGIS_KEY) {
    console.log("TwoGis включен, но TWOGIS_API_KEY не задан: источник вернет ошибку по каждому адресу.");
  }
  if (args.sources.includes("YandexScrape") || args.sources.includes("TwoGisScrape")) {
    console.log("Scrape-источники нестабильны: если сайт вернет captcha/anti-bot страницу, ошибка попадет в результат.");
    if (args.stopOnCaptcha) {
      console.log("При captcha/anti-bot ответе соответствующий scrape-источник будет отключен до конца запуска.");
    }
  }

  let stageRows = selectedRows;

  for (let stage = 1; stage <= args.stages && stageRows.length > 0; stage += 1) {
    const nextStageRows = [];

    if (stage > 1) {
      process.stdout.write("\n");
      console.log(`Этап ${stage}/${args.stages}: повторная обработка адресов с ошибками предыдущего этапа (${stageRows.length}).`);
    } else {
      console.log(`Этап ${stage}/${args.stages}: первичная обработка адресов (${stageRows.length}).`);
    }

    writeProgress(0, stageRows.length, dataAddressKeys.size, totalFound, errorAddressKeys.size, totalErrors);

    for (let index = 0; index < stageRows.length; index += 1) {
      const row = stageRows[index];
      const key = rowKey(row);
      const activeSources = args.sources.filter((source) => !disabledSources.has(source));
      writeProgress(index, stageRows.length, dataAddressKeys.size, totalFound, errorAddressKeys.size, totalErrors, row.address);

      let results = [];
      let errors = [];
      let captchaSources = [];

      if (activeSources.length === 0) {
        errors = ["Все источники отключены до конца запуска"];
      } else {
        ({ results, errors, captchaSources } = await searchAddress(row.address, activeSources));
      }

      processedAttempts += 1;
      totalFound += results.length;
      totalErrors += errors.length;

      if (results.length > 0) {
        dataAddressKeys.add(key);
      }

      if (errors.length > 0) {
        errorAddressKeys.add(key);
        nextStageRows.push(row);
      }

      if (args.stopOnCaptcha) {
        for (const source of captchaSources) {
          disabledSources.add(source);
        }
      }

      if (results.length === 0) {
        allResults.push({
          stage,
          attempt_status: errors.length > 0 ? "error" : "no_data",
          row_number: row.rowNumber,
          cadastral_number: row.cadastralNumber,
          source_address: row.address,
          entity_name: "",
          entity_address: "",
          source: "",
          confidence: "",
          external_id: "",
          url: "",
          snippet: "",
          errors: errors.join(" | ")
        });
      } else {
        for (const result of results) {
          allResults.push({
            stage,
            attempt_status: errors.length > 0 ? "partial_success" : "success",
            row_number: row.rowNumber,
            cadastral_number: row.cadastralNumber,
            source_address: row.address,
            entity_name: result.name,
            entity_address: result.address || "",
            source: result.source,
            confidence: result.confidence,
            external_id: result.externalId || "",
            url: result.url,
            snippet: result.snippet,
            errors: errors.join(" | ")
          });
        }
      }

      writeProgress(index + 1, stageRows.length, dataAddressKeys.size, totalFound, errorAddressKeys.size, totalErrors);

      if ((args.delayMs > 0 || args.delayJitterMs > 0) && index < stageRows.length - 1) {
        await sleep(getDelayWithJitter(args.delayMs, args.delayJitterMs));
      }
    }

    process.stdout.write("\n");
    console.log(
      `Этап ${stage}/${args.stages} завершен. Ошибки на этапе: ${nextStageRows.length}.` +
        (stage < args.stages && nextStageRows.length > 0 ? " Они пойдут на следующий этап." : "")
    );

    stageRows = nextStageRows;

    if (stage < args.stages && stageRows.length > 0 && args.stageDelayMs > 0) {
      await sleep(args.stageDelayMs);
    }
  }

  const unresolvedErrorAddresses = stageRows.length;

  process.stdout.write("\n");

  const stamp = startedAt.toISOString().replace(/[:.]/g, "-");
  const csvPath = path.join(outDir, `entities-${stamp}.csv`);
  const jsonPath = path.join(outDir, `entities-${stamp}.json`);
  const summaryPath = path.join(outDir, `summary-${stamp}.json`);
  const summary = {
    input: inputPath,
    addressColumn: args.addressColumn,
    outputDirectory: outDir,
    startedAt: startedAt.toISOString(),
    finishedAt: new Date().toISOString(),
    processedAddresses: selectedRows.length,
    processedAttempts,
    stagesRequested: args.stages,
    addressesWithData: dataAddressKeys.size,
    addressesWithErrors: errorAddressKeys.size,
    unresolvedErrorAddresses,
    outputRows: allResults.length,
    foundEntities: totalFound,
    sourceErrors: totalErrors,
    sources: args.sources,
    disabledSources: [...disabledSources],
    delayMs: args.delayMs,
    delayJitterMs: args.delayJitterMs,
    stageDelayMs: args.stageDelayMs,
    stopOnCaptcha: args.stopOnCaptcha,
    dadataEnabled: Boolean(process.env.DADATA_API_KEY),
    yandexMapsEnabled: Boolean(process.env.YANDEX_MAPS_API_KEY),
    twoGisEnabled: Boolean(process.env.TWOGIS_API_KEY || process.env.DGIS_API_KEY || process.env.TWOGIS_KEY),
    scrapeSourcesEnabled: args.sources.filter((source) => source === "YandexScrape" || source === "TwoGisScrape")
  };

  fs.writeFileSync(csvPath, toCsv(allResults), "utf8");
  fs.writeFileSync(jsonPath, JSON.stringify(allResults, null, 2), "utf8");
  fs.writeFileSync(summaryPath, JSON.stringify(summary, null, 2), "utf8");

  console.log(`Готово. Обработано адресов: ${selectedRows.length}`);
  console.log(`Попыток обработки с учетом этапов: ${processedAttempts}`);
  console.log(`Удалось получить данные по адресам: ${dataAddressKeys.size}`);
  console.log(`Найдено записей организаций: ${totalFound}`);
  console.log(`Адресов, где хотя бы раз были ошибки источников: ${errorAddressKeys.size}`);
  console.log(`Осталось адресов с ошибками после последнего этапа: ${unresolvedErrorAddresses}`);
  console.log(`Ошибок источников всего: ${totalErrors}`);
  if (disabledSources.size > 0) {
    console.log(`Отключены источники из-за captcha/anti-bot: ${[...disabledSources].join(", ")}`);
  }
  console.log(`CSV: ${csvPath}`);
  console.log(`JSON: ${jsonPath}`);
  console.log(`Сводка: ${summaryPath}`);
}

main().catch((error) => {
  process.stdout.write("\n");
  console.error(error instanceof Error ? error.message : error);
  process.exit(1);
});
