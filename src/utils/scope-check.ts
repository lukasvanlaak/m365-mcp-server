import { GRAPH_SCOPES } from './config.js';

/**
 * Check if granted token scopes include all required Graph API scopes.
 * Only checks https://graph.microsoft.com/* scopes (ignores openid/offline_access).
 * The required list defaults to the flag-dependent GRAPH_SCOPES; it is injectable
 * for tests and callers that need to check a different scope set.
 */
export function hasRequiredGraphScopes(
  grantedScope: string,
  requiredScopes: readonly string[] = GRAPH_SCOPES
): boolean {
  const granted = new Set(grantedScope.toLowerCase().split(/\s+/));
  return requiredScopes
    .filter(s => s.startsWith('https://graph.microsoft.com/'))
    .every(s => granted.has(s.toLowerCase()));
}
