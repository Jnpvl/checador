import { Component, computed, input, signal } from '@angular/core';
import {
  TarjetaIncidenciaRow,
  TarjetaResumenRow,
  TarjetaSheetView,
  TarjetaVacacionesRow,
} from '../../core/excel-converter.service';

const TIPOS = [
  { clave: '1', nombre: 'Falta no justificada', grupo: 'Faltas' },
  { clave: '19', nombre: 'Falta por sanción', grupo: 'Faltas' },
  { clave: '2', nombre: 'Permiso sin goce de sueldo', grupo: 'Permisos' },
  { clave: '3', nombre: 'Permiso con goce de sueldo', grupo: 'Permisos' },
  { clave: '4', nombre: 'Incapacidad por enfermedad general', grupo: 'Incapacidades' },
  { clave: '5', nombre: 'Incapacidad por riesgo de trabajo', grupo: 'Incapacidades' },
  { clave: '6', nombre: 'Incapacidad por maternidad', grupo: 'Incapacidades' },
  { clave: '7', nombre: 'Retardos', grupo: 'Asistencia' },
  { clave: '13', nombre: 'Prima dominical', grupo: 'Descansos y primas' },
  { clave: '14', nombre: 'Día de descanso laborado', grupo: 'Descansos y primas' },
  { clave: '15', nombre: 'Día de descanso obligatorio laborado', grupo: 'Descansos y primas' },
  { clave: '16', nombre: 'Pensión alimenticia', grupo: 'Otros' },
  { clave: '17', nombre: 'Vacaciones disfrutadas', grupo: 'Vacaciones' },
  { clave: '18', nombre: 'Séptimo día', grupo: 'Descansos y primas' },
  { clave: '20', nombre: 'Vacaciones trabajadas', grupo: 'Vacaciones' },
] as const;
const GRUPOS = ['Faltas', 'Permisos', 'Incapacidades', 'Asistencia', 'Descansos y primas', 'Vacaciones', 'Otros'];

function fechaIso(value: string): string {
  const text = value.trim();
  const local = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(text);
  if (local) return `${local[3]}-${local[2].padStart(2, '0')}-${local[1].padStart(2, '0')}`;
  return /^\d{4}-\d{2}-\d{2}/.exec(text)?.[0] ?? '';
}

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
  protected readonly grupo = signal('');
  protected readonly grupos = GRUPOS;

  private readonly columnas = computed(() => {
    const headers = this.view().headers.map((h) => h.trim().toLowerCase());
    return { id: headers.indexOf('id'), nombre: headers.indexOf('nombre completo'), nombres: headers.indexOf('nombre'), apellido: headers.indexOf('apellido'), fecha: headers.indexOf('fecha'), horario: headers.indexOf('horario') };
  });

  protected readonly rangoArchivo = computed(() => {
    const idx = this.columnas().fecha;
    const fechas = this.view().rows.map((row) => fechaIso(row[idx] ?? '')).filter(Boolean).sort();
    const mostrar = (fecha: string) => fecha.split('-').reverse().join('/');
    if (!fechas.length) return '';
    const primera = mostrar(fechas[0]);
    const ultima = mostrar(fechas[fechas.length - 1]);
    return primera === ultima ? primera : `${primera} al ${ultima}`;
  });

  protected readonly empleados = computed(() => {
    const { id, nombre, nombres, apellido } = this.columnas();
    const empleados = new Map<string, string>();
    for (const row of this.view().rows) {
      const clave = (row[id] ?? '').trim();
      const nombreCompleto = (row[nombre] ?? '').trim() ||
        [row[nombres], row[apellido]].filter(Boolean).join(' ').trim();
      if (clave && (!empleados.has(clave) || nombreCompleto)) empleados.set(clave, nombreCompleto);
    }
    return [...empleados].map(([clave, nombre]) => ({ clave, nombre }))
      .sort((a, b) => a.clave.localeCompare(b.clave, undefined, { numeric: true }));
  });

  private inRange(fecha: string, id: string): boolean {
    const day = fechaIso(fecha);
    return (!this.empleado() || id === this.empleado()) && !!day &&
      (!this.desde() || day >= this.desde()) && (!this.hasta() || day <= this.hasta());
  }

  protected readonly resumen = computed(() => {
    const byEmployee = new Map<string, { id: string; nombre: string; dias: Set<string>; descansos: Set<string>; obligatorios: Set<string>; vacaciones: Set<string>; counts: Map<string, number>; horas: number }>();
    const daily = new Map<string, { fecha: string; incidencias: number; vacaciones: number; descansos: number }>();
    const count = new Map<string, number>();
    const seen = new Set<string>();
    const getEmployee = (id: string) => {
      let item = byEmployee.get(id);
      if (!item) {
        item = { id, nombre: '', dias: new Set(), descansos: new Set(), obligatorios: new Set(), vacaciones: new Set(), counts: new Map(), horas: 0 };
        byEmployee.set(id, item);
      }
      return item;
    };
    const getDay = (fecha: string) => {
      const key = fechaIso(fecha);
      let item = daily.get(key);
      if (!item) {
        item = { fecha: key, incidencias: 0, vacaciones: 0, descansos: 0 };
        daily.set(key, item);
      }
      return item;
    };
    const cols = this.columnas();
    for (const row of this.view().rows) {
      const id = (row[cols.id] ?? '').trim();
      const fecha = row[cols.fecha] ?? '';
      if (!id || !this.inRange(fecha, id)) continue;
      const day = fechaIso(fecha);
      const employee = getEmployee(id);
      if (cols.nombre >= 0 && row[cols.nombre]) employee.nombre = row[cols.nombre];
      employee.dias.add(day);
      const schedule = (row[cols.horario] ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().trim();
      if (schedule === 'DESCANSO') {
        if (!employee.descansos.has(day)) getDay(fecha).descansos++;
        employee.descansos.add(day);
      }
      if (schedule === 'DESCANSO OBLIGATORIO' || schedule === 'DIA DE DESCANSO OBLIGATORIO') {
        employee.obligatorios.add(day);
      }
    }
    for (const row of this.incidencias()) {
      if (!row.id || !this.inRange(row.fecha, row.id)) continue;
      const key = JSON.stringify([row.id, fechaIso(row.fecha), row.clave]);
      if (seen.has(key)) continue;
      seen.add(key);
      count.set(row.clave, (count.get(row.clave) ?? 0) + 1);
      const employee = getEmployee(row.id);
      employee.counts.set(row.clave, (employee.counts.get(row.clave) ?? 0) + 1);
      getDay(row.fecha).incidencias++;
    }
    let vacationDays = 0;
    for (const row of this.vacaciones()) {
      if (!this.inRange(row.fecha, row.empleado)) continue;
      const employee = getEmployee(row.empleado);
      const day = fechaIso(row.fecha);
      if (employee.vacaciones.has(day)) continue;
      employee.vacaciones.add(day);
      vacationDays++;
      getDay(row.fecha).vacaciones++;
    }
    let hours = 0;
    for (const row of this.extras()) {
      if (!this.inRange(row.fecha, row.id)) continue;
      const value = Number(row.cantidad) || 0;
      getEmployee(row.id).horas += value;
      hours += value;
    }
    const employees = [...byEmployee.values()].sort((a, b) => a.id.localeCompare(b.id, undefined, { numeric: true }));
    const days = [...daily.values()].sort((a, b) => a.fecha.localeCompare(b.fecha));
    const restDays = employees.reduce((sum, e) => sum + e.descansos.size, 0);
    const mandatoryDays = employees.reduce((sum, e) => sum + e.obligatorios.size, 0);
    return { count, employees, days, vacationDays, restDays, mandatoryDays, hours, total: seen.size };
  });

  protected readonly indicadores = computed(() => {
    const r = this.resumen();
    const count = (key: string) => r.count.get(key) ?? 0;
    return [
      { nombre: 'Empleados', valor: r.employees.length, detalle: 'En el periodo' },
      { nombre: 'Faltas no justificadas', valor: count('1'), detalle: 'Clave 1' },
      { nombre: 'Faltas por sanción', valor: count('19'), detalle: 'Clave 19' },
      { nombre: 'Retardos', valor: count('7'), detalle: 'Clave 7' },
      { nombre: 'Incapacidades', valor: count('4') + count('5') + count('6'), detalle: 'Claves 4, 5 y 6' },
      { nombre: 'Días de vacaciones', valor: r.vacationDays, detalle: 'Disfrutadas, sin descanso' },
      { nombre: 'Días de descanso', valor: r.restDays, detalle: 'Horario DESCANSO' },
      { nombre: 'Descansos obligatorios', valor: r.mandatoryDays, detalle: 'Horario obligatorio' },
      { nombre: 'Obligatorios laborados', valor: count('15'), detalle: 'Clave 15' },
      { nombre: 'Horas extra', valor: Number(r.hours.toFixed(2)), detalle: 'Horas decimales' },
      { nombre: 'Incidencias', valor: r.total, detalle: 'Claves por empleado y día' },
      { nombre: 'Sin clave', valor: count(''), detalle: 'Permisos por revisar' },
    ];
  });

  protected readonly desglose = computed(() => {
    const counts = this.resumen().count;
    const rows: { clave: string; nombre: string; grupo: string; total: number }[] = TIPOS.filter((t) => !this.grupo() || t.grupo === this.grupo())
      .map((t) => ({ ...t, total: counts.get(t.clave) ?? 0 }));
    if (!this.grupo() || this.grupo() === 'Otros') {
      rows.push({ clave: '', nombre: 'Sin clave', grupo: 'Otros', total: counts.get('') ?? 0 });
    }
    const max = Math.max(1, ...rows.map((r) => r.total));
    return rows.map((r) => ({ ...r, percent: r.total / max * 100 }));
  });

  protected readonly maxDia = computed(() => Math.max(1, ...this.resumen().days.map((d) => d.incidencias)));
  protected reset(): void {
    this.desde.set('');
    this.hasta.set('');
    this.empleado.set('');
    this.grupo.set('');
  }
}
