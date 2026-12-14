export function isPostHogDisabledByEnv(): boolean {
  return true;
}

export function isAnalyticsDisabledByEnv(): boolean {
  return true;
}

export function resolveRybbitHost(): string {
  return '';
}

export function resolveRybbitAnalyticsHost(): string {
  return '';
}

export function resolveRybbitSiteId(): string {
  return '';
}

export function resolveRybbitApiKey(): string | undefined {
  return undefined;
}

export function hasAnalyticsKey(): boolean {
  return false;
}
