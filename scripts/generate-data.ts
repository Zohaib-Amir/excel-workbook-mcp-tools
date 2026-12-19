// Writes data/lng-cargoes.simulated.csv: 10,000 made-up LNG cargo rows.
// Seeded, so re-running produces the same file. None of it is real market data.
import { writeFileSync } from 'node:fs';

let seed = 20240101;
const rand = () => {
  // mulberry32
  seed = (seed + 0x6d2b79f5) | 0;
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
};
const pick = <T>(items: T[]) => items[Math.floor(rand() * items.length)];

const loadRegions = ['US Gulf', 'Qatar', 'Australia', 'West Africa', 'Norway'];
const dischargeRegions = ['NW Europe', 'Japan', 'South Korea', 'China', 'India'];
const start = Date.UTC(2024, 0, 1);
const days = 731; // 2024-01-01 .. 2025-12-31
const rows: string[] = [];
const dates = Array.from({ length: 10_000 }, () => Math.floor(rand() * days)).sort((a, b) => a - b);

dates.forEach((day, i) => {
  const loadDate = new Date(start + day * 86_400_000).toISOString().slice(0, 10);
  const volume = Math.round((3_000_000 + rand() * 900_000) / 1000) * 1000;
  const price = Math.round((8 + rand() * 8) * 100) / 100;
  const status = loadDate < '2025-10-01' ? 'Delivered' : loadDate < '2025-11-15' ? 'Loaded' : 'Scheduled';
  const id = `SIM-${String(i + 1).padStart(5, '0')}`;
  rows.push([id, loadDate, pick(loadRegions), pick(dischargeRegions), volume, price, Math.round(volume * price), status].join(','));
});

const header = 'cargo_id,load_date,load_region,discharge_region,volume_mmbtu,price_usd_mmbtu,value_usd,status';
writeFileSync(new URL('../data/lng-cargoes.simulated.csv', import.meta.url), [header, ...rows].join('\n') + '\n');
console.log(`wrote ${rows.length} simulated rows`);
