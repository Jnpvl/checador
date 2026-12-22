import { ExcelConverterService, TarjetaSheetView } from './excel-converter.service';

describe('ExcelConverterService · Tarjeta Horario DESCANSO → clave 18', () => {
  const svc = new ExcelConverterService();

  function view(rows: string[][]): TarjetaSheetView {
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
      rows,
    };
  }

  it('Horario DESCANSO → CVE_INC 18 (sin regla 14)', () => {
    const result = svc.convertTarjetaIncidencias(
      view([
        ['501', '03/11/2026', 'DESCANSO', '', '', '--', '--', ''],
        ['502', '04/11/2026', 'DESCANSO', '08:00', '16:00', '08:00', '16:00', ''],
      ]),
    );
    const clave18 = result.filter((r) => r.clave === '18');
    expect(clave18.length).toBe(2);
    expect(clave18[0].id).toBe('501');
    expect(clave18[0].fecha).toBe('03/11/2026');
    expect(clave18[0].tipoPermiso).toBe('18 SEPTIMO DÍA');
    expect(clave18[0].cantinc).toBe('1');
    expect(clave18[1].id).toBe('502');
    expect(result.some((r) => r.clave === '14')).toBe(false);
    expect(result.some((r) => r.clave === '1')).toBe(false);
  });

  it('DESCANSO sin fichajes → solo 18, no falta 1', () => {
    const result = svc.convertTarjetaIncidencias(
      view([['501', '03/11/2026', 'DESCANSO', '', '', '--', '--', '']]),
    );
    expect(result.map((r) => r.clave)).toEqual(['18']);
  });

  it('Horario descanso (minúsculas) → 18', () => {
    const result = svc.convertTarjetaIncidencias(
      view([['503', '05/11/2026', 'descanso', '', '', '--', '--', '']]),
    );
    expect(result.find((r) => r.clave === '18')?.fecha).toBe('05/11/2026');
    expect(result.some((r) => r.clave === '1')).toBe(false);
  });

  it('Horario T1 → no crea 18', () => {
    const result = svc.convertTarjetaIncidencias(
      view([['504', '02/11/2026', 'T1', '08:00', '16:00', '08:00', '16:00', '']]),
    );
    expect(result.filter((r) => r.clave === '18').length).toBe(0);
  });

  it('Tipo de permiso "Dia de descanso laborado" sigue mapeando a 14 por catálogo', () => {
    const result = svc.convertTarjetaIncidencias(
      view([
        [
          '505',
          '06/11/2026',
          'T1',
          '08:00',
          '16:00',
          '08:00',
          '16:00',
          'Dia de descanso laborado',
        ],
      ]),
    );
    expect(result.find((r) => r.clave === '14')?.tipoPermiso).toBe('Dia de descanso laborado');
  });
});
