import { Component, computed, input, signal } from '@angular/core';
import {
  TarjetaIncidenciaRow,
  TarjetaResumenRow,
  TarjetaSheetView,
  TarjetaVacacionesRow,
} from '../../core/excel-converter.service';

const TARJETAS = [
  { id: 'empleados', nombre: 'Empleados', unidad: 'empleados' },
  { id: '1', nombre: 'Faltas no justificadas', unidad: 'días' },
  { id: '19', nombre: 'Faltas por sanción', unidad: 'días' },
  { id: '7', nombre: 'Retardos', unidad: 'días' },
  { id: '2', nombre: 'Permisos sin goce', unidad: 'días' },
  { id: '3', nombre: 'Permisos con goce', unidad: 'días' },
  { id: '23', nombre: 'Permiso por paternidad', unidad: 'días' },
  { id: '4', nombre: 'Incapacidad por enfermedad general', unidad: 'días' },
  { id: '5', nombre: 'Incapacidad por riesgo de trabajo', unidad: 'días' },
  { id: '6', nombre: 'Incapacidad por maternidad', unidad: 'días' },
  { id: 'vacaciones', nombre: 'Días de vacaciones', unidad: 'días' },
  { id: '20', nombre: 'Vacaciones trabajadas', unidad: 'días' },
  { id: 'descanso', nombre: 'Días de descanso', unidad: 'días' },
  { id: 'obligatorio', nombre: 'Descansos obligatorios', unidad: 'días' },
  { id: '15', nombre: 'Descansos obligatorios laborados', unidad: 'días' },
  { id: '14', nombre: 'Descansos laborados', unidad: 'días' },
  { id: '18', nombre: 'Séptimo día', unidad: 'días' },
  { id: '13', nombre: 'Prima dominical', unidad: 'días' },
  { id: 'extra', nombre: 'Horas extra', unidad: 'horas' },
  { id: 'dobles', nombre: 'Horas dobles', unidad: 'horas' },
  { id: 'triples', nombre: 'Horas triples', unidad: 'horas' },
  { id: 'incidencias', nombre: 'Incidencias', unidad: 'registros' },
  { id: 'sinClave', nombre: 'Sin clave', unidad: 'registros' },
] as const;

function fechaIso(value: string): string {
  const text = value.trim();
  const local = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(text);
  if (local) return local[3] + '-' + local[2].padStart(2, '0') + '-' + local[1].padStart(2, '0');
  return /^\d{4}-\d{2}-\d{2}/.exec(text)?.[0] ?? '';
}

function semanaDe(day: string): string {
  const date = new Date(day + 'T00:00:00Z');
  if (Number.isNaN(date.getTime())) return '';
  date.setUTCDate(date.getUTCDate() - (date.getUTCDay() + 6) % 7);
  return date.toISOString().slice(0, 10);
}

type Detalle = { id: string; nombre: string; total: number; fechas: Set<string> };

@Component({
  selector: 'app-tarjeta-dashboard',
  templateUrl: './dashboard.html',
})
export class TarjetaDashboardComponent {
  readonly view = input.required<TarjetaSheetView>();
  readonly incidencias = input.required<TarjetaIncidenciaRow[]>();
  readonly vacaciones = input.required<TarjetaVacacionesRow[]>();
  readonly extras = input.required<TarjetaResumenRow[]>();

  protected readonly desde = signal('');
  protected readonly hasta = signal('');
  protected readonly empleado = signal('');
  protected readonly seleccion = signal('');
  protected readonly tarjetas = TARJETAS;

  private readonly columnas = computed(() => {
    const h = this.view().headers.map((v) => v.trim().toLowerCase());
    return {
      id: h.indexOf('id'), nombre: h.indexOf('nombre completo'),
      nombres: h.indexOf('nombre'), apellido: h.indexOf('apellido'),
      fecha: h.indexOf('fecha'), horario: h.indexOf('horario'),
    };
  });

  protected readonly empleados = computed(() => {
    const c = this.columnas();
    const names = new Map<string, string>();
    for (const row of this.view().rows) {
      const id = (row[c.id] ?? '').trim();
      const name = (row[c.nombre] ?? '').trim() ||
        [row[c.nombres], row[c.apellido]].filter(Boolean).join(' ').trim();
      if (id && (!names.has(id) || name)) names.set(id, name);
    }
    return [...names].map(([clave, nombre]) => ({ clave, nombre }))
      .sort((a, b) => a.clave.localeCompare(b.clave, undefined, { numeric: true }));
  });

  protected readonly rangoArchivo = computed(() => {
    const idx = this.columnas().fecha;
    const fechas = this.view().rows.map((row) => fechaIso(row[idx] ?? '')).filter(Boolean).sort();
    const mostrar = (fecha: string) => fecha.split('-').reverse().join('/');
    if (!fechas.length) return '';
    const primera = mostrar(fechas[0]);
    const ultima = mostrar(fechas[fechas.length - 1]);
    return primera === ultima ? primera : primera + ' al ' + ultima;
  });

  private inRange(day: string, id: string): boolean {
    return !!day && (!this.empleado() || id === this.empleado()) &&
      (!this.desde() || day >= this.desde()) && (!this.hasta() || day <= this.hasta());
  }

  protected readonly resumen = computed(() => {
    const names = new Map(this.empleados().map((e) => [e.clave, e.nombre]));
    const metrics = new Map<string, Map<string, Detalle>>();
    const seen = new Set<string>();
    const add = (metric: string, id: string, day: string, amount = 1) => {
      if (!id || !this.inRange(day, id) || amount <= 0) return;
      const people = metrics.get(metric) ?? new Map<string, Detalle>();
      if (metric === 'empleados' && people.has(id)) return;
      const person = people.get(id) ?? { id, nombre: names.get(id) ?? '', total: 0, fechas: new Set<string>() };
      person.total += amount;
      person.fechas.add(day);
      people.set(id, person);
      metrics.set(metric, people);
    };
    const c = this.columnas();
    const sourceDays = new Set<string>();
    for (const row of this.view().rows) {
      const id = (row[c.id] ?? '').trim();
      const day = fechaIso(row[c.fecha] ?? '');
      const key = JSON.stringify([id, day]);
      if (!id || !day || sourceDays.has(key)) continue;
      sourceDays.add(key);
      add('empleados', id, day);
      const schedule = (row[c.horario] ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().trim();
      if (schedule === 'DESCANSO') add('descanso', id, day);
      if (schedule === 'DESCANSO OBLIGATORIO' || schedule === 'DIA DE DESCANSO OBLIGATORIO') add('obligatorio', id, day);
    }
    for (const row of this.incidencias()) {
      const day = fechaIso(row.fecha);
      const key = JSON.stringify([row.id, day, row.clave]);
      if (seen.has(key)) continue;
      seen.add(key);
      add(row.clave || 'sinClave', row.id, day);
      add('incidencias', row.id, day);
    }
    const vacationDays = new Set<string>();
    for (const row of this.vacaciones()) {
      const day = fechaIso(row.fecha);
      const key = JSON.stringify([row.empleado, day]);
      if (vacationDays.has(key)) continue;
      vacationDays.add(key);
      add('vacaciones', row.empleado, day);
    }

    const extraDays = new Map<string, { id: string; day: string; cents: number }>();
    for (const row of this.extras()) {
      const day = fechaIso(row.fecha);
      const cents = Math.round(Number(row.cantidad) * 100);
      if (!row.id || !day || !Number.isFinite(cents) || cents <= 0) continue;
      const key = JSON.stringify([row.id, day]);
      const item = extraDays.get(key) ?? { id: row.id, day, cents: 0 };
      item.cents += cents;
      extraDays.set(key, item);
    }
    const weekly = new Map<string, number>();
    for (const item of [...extraDays.values()].sort((a, b) => a.day.localeCompare(b.day))) {
      const week = semanaDe(item.day);
      if (!week) continue;
      const key = JSON.stringify([item.id, week]);
      const prior = weekly.get(key) ?? 0;
      const doubles = Math.min(item.cents, Math.max(0, 900 - prior));
      weekly.set(key, prior + item.cents);
      add('extra', item.id, item.day, item.cents / 100);
      add('dobles', item.id, item.day, doubles / 100);
      add('triples', item.id, item.day, (item.cents - doubles) / 100);
    }
    return metrics;
  });

  protected readonly indicadores = computed(() => TARJETAS.map((card) => ({
    ...card,
    total: card.id === 'empleados' ? (this.resumen().get(card.id)?.size ?? 0) :
      Math.round([...(this.resumen().get(card.id)?.values() ?? [])].reduce((sum, e) => sum + e.total, 0) * 100) / 100,
  })));

  protected readonly detalle = computed(() =>
    [...(this.resumen().get(this.seleccion())?.values() ?? [])]
      .sort((a, b) => b.total - a.total || a.id.localeCompare(b.id, undefined, { numeric: true })),
  );

  protected readonly tarjetaActiva = computed(() => TARJETAS.find((card) => card.id === this.seleccion()));

  protected abrir(id: string, panel: HTMLElement): void {
    this.seleccion.set(id);
    panel.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  protected formato(value: number): string {
    return value.toLocaleString('es-MX', { maximumFractionDigits: 2 });
  }

  protected fechas(days: Set<string>): string {
    return [...days].sort().map((day) => day.split('-').reverse().join('/')).join(', ');
  }

  protected reset(): void {
    this.desde.set('');
    this.hasta.set('');
    this.empleado.set('');
  }
}
