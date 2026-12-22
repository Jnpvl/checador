import { ExcelConverterService, TarjetaSheetView } from './excel-converter.service';

describe('ExcelConverterService · Tarjeta retardo y asistencia', () => {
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

  it('entrada >15 min tarde: exporta ENTRADA y SALIDA y crea incidencia 7', () => {
    const sheet = view([['701', '10/11/2026', '08:00', '16:00', '08:16', '16:00', '']]);
    const attendance = svc.convertTarjetaAttendance(sheet);
    const incidencias = svc.convertTarjetaIncidencias(sheet);

    expect(attendance.rows.map((r) => r.TIPO)).toEqual(['ENTRADA', 'SALIDA']);
    expect(attendance.rows[0].CVE_EMPL).toBe('701');
    expect(attendance.rows[0].FECHA).toContain('08:16:00 AM');
    expect(attendance.rows[1].FECHA).toContain('04:00:00 PM');
    expect(incidencias.filter((r) => r.clave === '7').length).toBe(1);
    expect(incidencias.find((r) => r.clave === '7')?.id).toBe('701');
  });

  it('entrada exactamente 15 min tarde: exporta asistencia y no crea incidencia 7', () => {
    const sheet = view([['702', '10/11/2026', '08:00', '16:00', '08:15', '16:00', '']]);
    const attendance = svc.convertTarjetaAttendance(sheet);
    const incidencias = svc.convertTarjetaIncidencias(sheet);

    expect(attendance.rows.map((r) => r.TIPO)).toEqual(['ENTRADA', 'SALIDA']);
    expect(incidencias.some((r) => r.clave === '7')).toBe(false);
  });

  it('retardo con solo entrada: rellena SALIDA y mantiene incidencia 7', () => {
    const sheet = view([['703', '10/11/2026', '08:00', '16:00', '08:20', '--', '']]);
    const attendance = svc.convertTarjetaAttendance(sheet);
    const incidencias = svc.convertTarjetaIncidencias(sheet);
    const origen = svc.buildTarjetaOrigenDisplay(sheet);

    expect(attendance.rows.map((r) => r.TIPO)).toEqual(['ENTRADA', 'SALIDA']);
    expect(attendance.rows[1].rellenado).toBe(true);
    expect(attendance.rows[1].FECHA).toContain('04:00:00 PM');
    expect(incidencias.filter((r) => r.clave === '7').length).toBe(1);
    expect(origen[0].filled[5]).toBe(true);
    expect(origen[0].cells[5]).toBe('16:00');
  });
});
