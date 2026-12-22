/** Muestra hora legible; si viene FECHA ERP completa, deja solo la hora. */
export function shortTime(value: string): string {
  if (!value || value === '—') return '—';
  const match = value.match(/^(\d{2}\/\d{2}\/\d{4})\s+(\d{1,2}:\d{2}:\d{2}\s*(?:AM|PM))$/i);
  if (match) return match[2].replace(/\s+/g, ' ');
  return value;
}

export function shortDate(value: string): string {
  if (!value || value === '—') return '';
  const match = value.match(/^(\d{2}\/\d{2}\/\d{4})/);
  return match ? match[1] : '';
}

/** Texto corto para title + lista expandible para buscar. */
export function buildNoScheduleTooltip(
  items: { id: string; nombre: string; when: string }[],
): string {
  if (!items.length) return 'Ningún registro sin horarios.';
  const uniqueIds = [...new Set(items.map((i) => i.id))];
  const preview = uniqueIds.slice(0, 25).join(', ');
  const more = uniqueIds.length > 25 ? ` … (+${uniqueIds.length - 25})` : '';
  return `${items.length} registros sin Ent./Sal. · ${uniqueIds.length} empleados: ${preview}${more}`;
}
