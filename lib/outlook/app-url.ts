function getPublicBaseUrl(requestUrl: string) {
  const redirectUri = process.env.MICROSOFT_REDIRECT_URI?.trim();

  if (redirectUri) {
    try {
      return new URL("/", redirectUri);
    } catch {
      // Fall back to the incoming request URL if the redirect URI is malformed.
    }
  }

  return new URL("/", requestUrl);
}

export function buildHomeUrl(
  requestUrl: string,
  query?: Record<string, string | undefined>,
) {
  const url = getPublicBaseUrl(requestUrl);

  if (!query) {
    return url;
  }

  for (const [key, value] of Object.entries(query)) {
    if (value) {
      url.searchParams.set(key, value);
    }
  }

  return url;
}
