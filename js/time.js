// Fechas y horas siempre en hora local de España (cambia sola entre horario de invierno y verano).
export const TZ = 'Europe/Madrid';

const dayKeyFmt = new Intl.DateTimeFormat('en-CA', { timeZone: TZ, year: 'numeric', month: '2-digit', day: '2-digit' });
const hourFmt = new Intl.DateTimeFormat('en-GB', { timeZone: TZ, hour: '2-digit', hourCycle: 'h23' });
const dayLabelFmt = new Intl.DateTimeFormat('es-ES', { timeZone: TZ, weekday: 'long', day: 'numeric', month: 'long' });
const timeFmt = new Intl.DateTimeFormat('es-ES', { timeZone: TZ, hour: '2-digit', minute: '2-digit' });
const fullFmt = new Intl.DateTimeFormat('es-ES', { timeZone: TZ, weekday: 'long', day: 'numeric', month: 'long', year: 'numeric', hour: '2-digit', minute: '2-digit', second: '2-digit' });

/** "2026-12-06" según el día en España */
export function dayKey(iso) { return dayKeyFmt.format(new Date(iso)); }
/** Hora en España, 0-23 */
export function hourOf(iso) { return parseInt(hourFmt.format(new Date(iso)), 10) % 24; }
/** "sábado, 6 de diciembre" a partir de "2026-12-06" */
export function dayLabel(key) {
  const [y, m, d] = key.split('-').map(Number);
  const s = dayLabelFmt.format(new Date(Date.UTC(y, m - 1, d, 12)));
  return s.charAt(0).toUpperCase() + s.slice(1);
}
export function timeLabel(iso) { return timeFmt.format(new Date(iso)); }
export function fullLabel(iso) { return fullFmt.format(new Date(iso)); }
