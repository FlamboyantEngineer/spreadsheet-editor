import type { StyleChange } from '../model/cell-styles.js';

/** Strikethrough is one of several decorations a cell may have at the same time. */
export function toggleStyle(
  active: Record<string, string>,
  property: string,
  value: string,
): StyleChange {
  if (property !== 'text-decoration')
    return { [property]: active[property] === value ? null : value };
  const remove = active[property]?.split(/\s+/).includes(value);
  return (style) => {
    const tokens = new Set(
      (style[property] ?? '').split(/\s+/).filter((token) => token && token !== 'none'),
    );
    if (remove) tokens.delete(value);
    else tokens.add(value);
    return { [property]: [...tokens].join(' ') || null };
  };
}
