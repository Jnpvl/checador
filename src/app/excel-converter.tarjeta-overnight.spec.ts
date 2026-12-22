import { ExcelConverterService, TarjetaSheetView } from './excel-converter.service';

describe('ExcelConverterService · Tarjeta overnight 11:59', () => {
  const svc = new ExcelConverterService();

  function view(rows: string[][]): TarjetaSheetView {
    return {
      sheetName: 'sheet0',
      preamble: [],
      headers: [
        'ID',
        'Fecha',
        'Hora de inicio del trabajo',
        'Hora final del trabajo',
        'Hora de fichaje a la entrada',
        'Hora de fichaje a la salida',
        'Tipo de permiso',
      ],
      rows,
    };
  }

  it('salida madrugada en día mayor → 11:59 PM del día de entrada y midnightAdjusted', () => {
    const result = svc.convertTarjetaAttendance(
      view([
        // Día menor: no se capea
        ['9001', '04/11/2026', '20:00', '03:00', '20:00', '02:00', ''],
        // Día mayor del archivo: sí se capea
        ['9001', '05/11/2026', '20:00', '03:00', '20:00', '02:00', ''],
      ]),
    );

    const salidas = result.rows.filter((r) => r.TIPO === 'SALIDA');
    expect(salidas.length).toBe(2);

    const early = salidas.find((r) => !r.midnightAdjusted);
    // Día 04: salida 02:00 AM se deja (no es día mayor)
    expect(early).toBeTruthy();
    expect(early!.FECHA).toContain('04/11/2026');
    expect(early!.FECHA).toContain('02:00:00 AM');

    const capped = salidas.find((r) => r.midnightAdjusted);
    expect(capped).toBeTruthy();
    expect(capped!.FECHA).toBe('05/11/2026 11:59:00 PM');
  });

  it('SALIDA 12:00 AM del día mayor → 11:59 PM del día anterior (helper High Link)', () => {
    // Caso que no pasa por overnight (sin par ENTRADA previa que cruce medianoche).
    const result = svc.applyMidnightSalidaAdjustment({
      rows: [
        {
          CVE_EMPL: '9002',
          FECHA: '05/11/2026 08:00:00 AM',
          LUGAR: 'GENERAL',
          CVE_SUC: 'MAT',
          TIPO: 'ENTRADA',
        },
        {
          CVE_EMPL: '9002',
          FECHA: '05/11/2026 12:00:00 AM',
          LUGAR: 'GENERAL',
          CVE_SUC: 'MAT',
          TIPO: 'SALIDA',
        },
      ],
      issues: [],
      sourceRowCount: 1,
    });

    const salida = result.rows.find((r) => r.TIPO === 'SALIDA');
    expect(salida?.midnightAdjusted).toBe(true);
    expect(salida?.FECHA).toBe('04/11/2026 11:59:00 PM');
  });
});
