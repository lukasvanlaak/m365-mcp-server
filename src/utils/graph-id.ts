import { z } from 'zod';

// Safe pattern for Graph API resource IDs (alphanumeric, hyphens, dots, underscores, commas, colons, exclamation marks)
export const graphIdPattern = /^[a-zA-Z0-9\-._,!:]+$/;
export const graphIdSchema = z.string().min(1).regex(graphIdPattern, 'Invalid resource ID format');

// File/folder names for OneDrive/SharePoint write operations. Names are interpolated
// into `:/{name}:` upload paths (percent-encoded), so this is defense-in-depth against
// path injection on top of Graph's own validation.
// Illegal characters per OneDrive/SharePoint: " * : < > ? / \ |
export const itemNamePattern = /^[^"*:<>?/\\|]{1,255}$/;
export const itemNameSchema = z
  .string()
  .min(1)
  .max(255)
  .regex(itemNamePattern, 'Name contains characters not allowed in OneDrive/SharePoint (" * : < > ? / \\ |)')
  .refine((n) => n.trim() === n, 'Name must not start or end with whitespace')
  .refine((n) => !n.endsWith('.'), 'Name must not end with a period');
