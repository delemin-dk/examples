// A minimal deleminAPI client for Node 18+ and the browser. MIT licence.
//   import { delemin } from "./delemin.mjs";
//   const company = await delemin("/companies/24256790");
const BASE = "https://delemin.com/api/v1";

export async function delemin(path, params = {}, key = globalThis.process?.env?.DELEMIN_KEY) {
  const url = new URL(BASE + path);
  for (const [k, v] of Object.entries(params)) url.searchParams.set(k, String(v));
  const res = await fetch(url, { headers: { Authorization: `Bearer ${key}`, Accept: "application/json" } });
  if (!res.ok) throw new Error(`deleminAPI ${res.status}: ${await res.text()}`);
  return res.json();
}

if (import.meta.url === `file://${process.argv[1]}`) {
  console.log(JSON.stringify(await delemin("/lookup", { q: "Copenhagen Atomics" }), null, 2));
}
