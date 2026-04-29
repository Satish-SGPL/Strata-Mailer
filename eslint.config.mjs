import nextCoreWebVitals from "eslint-config-next/core-web-vitals";
import nextTypescript from "eslint-config-next/typescript";

const config = [
  ...nextCoreWebVitals,
  ...nextTypescript,
  {
    ignores: [
      ".next/**",
      "next-build/**",
      "next-build*/**",
      "next-build-verify/**",
      "components/mail-merge-studio.tsx",
      "components/mail-merge-workspace.tsx",
    ],
  },
];

export default config;
