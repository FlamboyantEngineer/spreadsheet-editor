import type { XlsxWarning } from './contracts.js';

/** One finding of an import or export, counted under its code. */
export interface ReportedWarning {
  code: string;
  message: string;
  location: string;
  disposition?: XlsxWarning['disposition'];
}

/** Keep only the first five distinct examples even when a workbook repeats a feature. */
export function addWarningLocation(locations: string[], location: string) {
  if (locations.length < 5 && !locations.includes(location)) locations.push(location);
}

/** Warnings counted by code and disposition, with up to five distinct locations each. */
export function createWarnings(disposition: XlsxWarning['disposition']) {
  const warnings = new Map<string, XlsxWarning>();
  return {
    warn: (warning: ReportedWarning | XlsxWarning) => {
      const { code, message } = warning;
      const outcome = warning.disposition ?? disposition;
      const key = outcome + ':' + code;
      const entry = warnings.get(key) ?? {
        code,
        message,
        disposition: outcome,
        count: 0,
        locations: [],
      };
      entry.count += 'count' in warning ? warning.count : 1;
      for (const location of 'locations' in warning ? warning.locations : [warning.location])
        addWarningLocation(entry.locations, location);
      warnings.set(key, entry);
    },
    list: () => [...warnings.values()],
  };
}
