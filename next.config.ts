import type { NextConfig } from "next";

/**
 * `.next` is where Vercel’s Next deployment looks for artifacts. A custom distDir only
 * when building locally AND `NEXT_DIST_DIR` is set. On Vercel (`VERCEL=1`) always use default
 * `.next` — even if NEXT_DIST_DIR is accidentally set in the project env vars.
 */
const onVercel = process.env.VERCEL === "1";
const customDistDir =
  !onVercel && process.env.NEXT_DIST_DIR?.trim()
    ? process.env.NEXT_DIST_DIR.trim()
    : undefined;

const nextConfig: NextConfig =
  customDistDir && customDistDir !== ".next"
    ? { distDir: customDistDir }
    : {};

export default nextConfig;
