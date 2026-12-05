import { createMDX } from "fumadocs-mdx/next";

const withMDX = createMDX();

/** @type {import('next').NextConfig} */
const config = {
  reactStrictMode: true,
  // CI typechecks in a separate task.
  typescript: { ignoreBuildErrors: true },
  // `PROFILE=1 pnpm build` keeps source maps, so perf traces name functions.
  productionBrowserSourceMaps: process.env.PROFILE === "1",
  async headers() {
    return [
      {
        source: "/docs/:path*",
        headers: [{ key: "Vary", value: "Accept" }],
      },
    ];
  },
};

export default withMDX(config);
