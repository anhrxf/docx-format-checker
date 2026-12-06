import fs from "node:fs";
import path from "node:path";
import type { NextConfig } from "next";

// Muat fallback dari ../.env jika proyek dijalankan dari subdirektori rapilaporan/
function loadParentEnvFallback() {
  if (process.env.GEMINI_API_KEY) return;
  const parentEnv = path.resolve(process.cwd(), "../.env");
  if (!fs.existsSync(parentEnv)) return;
  for (const rawLine of fs.readFileSync(parentEnv, "utf8").split(/\r?\n/)) {
    const line = rawLine.trim();
    if (!line || line.startsWith("#")) continue;
    const eq = line.indexOf("=");
    if (eq <= 0) continue;
    const key = line.slice(0, eq).trim();
    let val = line.slice(eq + 1).trim();
    if (
      (val.startsWith('"') && val.endsWith('"')) ||
      (val.startsWith("'") && val.endsWith("'"))
    ) {
      val = val.slice(1, -1);
    }
    if (key && val && !process.env[key]) {
      process.env[key] = val;
    }
  }
}

loadParentEnvFallback();

const nextConfig: NextConfig = {
  /* config options here */
  cacheComponents: true,
  partialPrefetching: true,
  turbopack: {
    rules: {
      "*.css": {
        loaders: ["@tailwindcss/turbopack"],
        as: "*.css",
      },
    },
  },
};

export default nextConfig;
