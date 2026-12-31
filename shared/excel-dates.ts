export type DateSystem = '1900' | '1904';

const day = 86_400_000;
const epochs = { '1900': Date.UTC(1899, 11, 31), '1904': Date.UTC(1904, 0, 1) };

// Input is a validated ISO calendar date. Work in UTC so daylight saving never shifts a day.
export function dateSerial(iso: string, system: DateSystem) {
  const days = (Date.parse(`${iso}T00:00:00Z`) - epochs[system]) / day;
  if (days < 0) throw new Error(`${iso} is before the start of this workbook’s ${system} date system.`);
  return days + (system === '1900' && iso >= '1900-03-01' ? 1 : 0);
}

export function calendarDate(value: string | number | boolean, system?: DateSystem) {
  if (!system || typeof value !== 'number' || !Number.isInteger(value) || value < (system === '1900' ? 1 : 0)) return;
  if (system === '1900' && value === 60) return '1900-02-29'; // Excel's compatibility day.
  const time = epochs[system] + (value - (system === '1900' && value > 60 ? 1 : 0)) * day;
  if (time <= Date.UTC(9999, 11, 31)) return new Date(time).toISOString().slice(0, 10);
}
