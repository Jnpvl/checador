import { fakeAsync, TestBed, tick } from '@angular/core/testing';
import { TarjetaComponent } from './tarjeta';
import { TarjetaSheetView } from '../core/excel-converter.service';

describe('Tarjeta · filtro ID exacto con delay', () => {
  function origenView(): TarjetaSheetView {
    return {
      sheetName: 'sheet0',
      preamble: [],
      headers: [
        'ID',
        'Fecha',
        'Horario',
        'Hora de inicio del trabajo',
        'Hora final del trabajo',
        'Hora de fichaje a la entrada',
        'Hora de fichaje a la salida',
        'Tipo de permiso',
      ],
      rows: [
        ['1', '10/11/2026', 'T1', '08:00', '16:00', '--', '--', ''],
        ['10', '10/11/2026', 'T1', '08:00', '16:00', '--', '--', ''],
        ['11', '10/11/2026', 'T1', '08:00', '16:00', '--', '--', ''],
      ],
    };
  }

  beforeEach(async () => {
    await TestBed.configureTestingModule({
      imports: [TarjetaComponent],
    }).compileComponents();
  });

  it('origen: ID 1 no muestra 10 ni 11, y aplica tras delay', fakeAsync(() => {
    const fixture = TestBed.createComponent(TarjetaComponent);
    const app = fixture.componentInstance as unknown as {
      tarjetaView: { set(v: TarjetaSheetView): void };
      onTarjetaOrigenIdInput(value: string): void;
      tarjetaOrigenFilteredRows(): { cells: string[] }[];
      tarjetaOrigenIdInput(): string;
    };
    app.tarjetaView.set(origenView());

    app.onTarjetaOrigenIdInput('1');
    expect(app.tarjetaOrigenIdInput()).toBe('1');
    expect(app.tarjetaOrigenFilteredRows().length).toBe(3);

    tick(299);
    expect(app.tarjetaOrigenFilteredRows().length).toBe(3);

    tick(1);
    const ids = app.tarjetaOrigenFilteredRows().map((r) => r.cells[0]);
    expect(ids).toEqual(['1']);
  }));

  it('incidencias: CVE_EMPL 1 no muestra 10 ni 11, y aplica tras delay', fakeAsync(() => {
    const fixture = TestBed.createComponent(TarjetaComponent);
    const app = fixture.componentInstance as unknown as {
      tarjetaView: { set(v: TarjetaSheetView): void };
      onTarjetaIncidenciaEmplInput(value: string): void;
      tarjetaIncidenciasFiltered(): { id: string }[];
    };
    app.tarjetaView.set(origenView());

    app.onTarjetaIncidenciaEmplInput('1');
    expect(app.tarjetaIncidenciasFiltered().map((r) => r.id).sort()).toEqual(['1', '10', '11']);

    tick(300);
    expect(app.tarjetaIncidenciasFiltered().every((r) => r.id === '1')).toBe(true);
    expect(app.tarjetaIncidenciasFiltered().length).toBeGreaterThan(0);
  }));

  it('asistencia: CVE_EMPL 1 no muestra 10 ni 11, y aplica tras delay', fakeAsync(() => {
    const fixture = TestBed.createComponent(TarjetaComponent);
    const app = fixture.componentInstance as unknown as {
      tarjetaView: { set(v: TarjetaSheetView): void };
      result: { set(v: { rows: { CVE_EMPL: string }[] }): void };
      onTarjetaAsistenciaEmplInput(value: string): void;
      tarjetaAsistenciaFiltered(): { CVE_EMPL: string }[];
      tarjetaAsistenciaEmployeeCount(): number;
      rows(): { CVE_EMPL: string }[];
    };
    const view: TarjetaSheetView = {
      sheetName: 'sheet0',
      preamble: [],
      headers: [
        'ID',
        'Fecha',
        'Horario',
        'Hora de inicio del trabajo',
        'Hora final del trabajo',
        'Hora de fichaje a la entrada',
        'Hora de fichaje a la salida',
        'Tipo de permiso',
      ],
      rows: [
        ['1', '10/11/2026', 'T1', '08:00', '16:00', '08:00', '16:00', ''],
        ['10', '10/11/2026', 'T1', '08:00', '16:00', '08:00', '16:00', ''],
        ['11', '10/11/2026', 'T1', '08:00', '16:00', '08:00', '16:00', ''],
      ],
    };
    app.tarjetaView.set(view);
    app.result.set({
      rows: [
        { CVE_EMPL: '1' },
        { CVE_EMPL: '1' },
        { CVE_EMPL: '10' },
        { CVE_EMPL: '10' },
        { CVE_EMPL: '11' },
        { CVE_EMPL: '11' },
      ],
    });

    app.onTarjetaAsistenciaEmplInput('1');
    expect(app.tarjetaAsistenciaFiltered().length).toBe(6);
    expect(app.rows().length).toBe(6);

    tick(300);
    expect(app.tarjetaAsistenciaFiltered().every((r) => r.CVE_EMPL === '1')).toBe(true);
    expect(app.tarjetaAsistenciaFiltered().length).toBe(2);
    expect(app.tarjetaAsistenciaEmployeeCount()).toBe(1);
    expect(app.rows().length).toBe(6);
  }));
});
