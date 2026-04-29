const requiredMicrosoftEnvVars = [
  "MICROSOFT_TENANT_ID",
  "MICROSOFT_CLIENT_ID",
  "MICROSOFT_CLIENT_SECRET",
  "MICROSOFT_REDIRECT_URI",
] as const;

export type MicrosoftConfig = {
  tenantId: string;
  clientId: string;
  clientSecret: string;
  redirectUri: string;
};

function readEnv(name: (typeof requiredMicrosoftEnvVars)[number]) {
  return process.env[name]?.trim() ?? "";
}

export function getMissingMicrosoftEnvVars() {
  return requiredMicrosoftEnvVars.filter((name) => !readEnv(name));
}

export function getMicrosoftConfig(): MicrosoftConfig {
  const missing = getMissingMicrosoftEnvVars();

  if (missing.length > 0) {
    throw new Error(`Missing Microsoft environment variables: ${missing.join(", ")}`);
  }

  return {
    tenantId: readEnv("MICROSOFT_TENANT_ID"),
    clientId: readEnv("MICROSOFT_CLIENT_ID"),
    clientSecret: readEnv("MICROSOFT_CLIENT_SECRET"),
    redirectUri: readEnv("MICROSOFT_REDIRECT_URI"),
  };
}
