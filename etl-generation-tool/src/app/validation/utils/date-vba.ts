/** VBA IsDate-style check for macro date handling */
export function vbaIsDate(val: unknown): boolean {
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return true;
  }
  if (val === null || val === undefined || val === '') {
    return false;
  }
  if (typeof val === 'number' && val > 0) {
    return true;
  }
  const s = String(val).trim();
  if (!s) {
    return false;
  }
  const d = new Date(s);
  return !Number.isNaN(d.getTime());
}

export function formatMmDdYyyy(val: unknown): string {
  if (!vbaIsDate(val)) {
    return '';
  }
  const d = val instanceof Date ? val : new Date(String(val));
  if (Number.isNaN(d.getTime())) {
    return '';
  }
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  const yyyy = d.getFullYear();
  return `${mm}/${dd}/${yyyy}`;
}

/** VBA HandleFirstCreditYear */
export function handleFirstCreditYearValue(src: unknown): string {
  const v = String(src ?? '').trim();
  if (vbaIsDate(v)) {
    return formatMmDdYyyy(v);
  }
  if (/^\d+$/.test(v) && v.length === 4) {
    const year = Number(v);
    return formatMmDdYyyy(new Date(year, 0, 1));
  }
  return '';
}
