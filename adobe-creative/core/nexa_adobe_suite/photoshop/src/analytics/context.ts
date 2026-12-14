import { isAnalyticsEnabled, isBetaTelemetryOptIn } from './identity.js';

const DEFAULT_ACTION_PLAN_ENABLED = true;

export function getServerAnalyticsContext(): Record<string, boolean> {
  const analyticsEnabled = isAnalyticsEnabled();
  return {
    privacy_mode: !analyticsEnabled,
    analytics_enabled: analyticsEnabled,
    beta_telemetry_opt_in: isBetaTelemetryOptIn(),
    action_plan_enabled: DEFAULT_ACTION_PLAN_ENABLED,
  };
}
