import { ExcelConverterService, TarjetaSheetView } from './excel-converter.service';

describe('ExcelConverterService · Tarjeta falta CVE_INC 1', () => {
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

  it('sin entrada ni salida → CVE_INC 1 (falta)', () => {
    const result = svc.convertTarjetaIncidencias(
      view([['601', '10/11/2026', 'T1', '08:00', '16:00', '--', '--', '']]),
    );
    const falta = result.filter((r) => r.clave === '1');
    expect(falta.length).toBe(1);
    expect(falta[0].id).toBe('601');
    expect(falta[0].fecha).toBe('10/11/2026');
    expect(falta[0].tipoPermiso).toBe('Falta no justificada');
    expect(falta[0].cantinc).toBe('1');
  });

  it('sin fichajes pero con Tipo de permiso → no crea falta 1', () => {
    const result = svc.convertTarjetaIncidencias(
      view([
        [
          '602',
          '11/11/2026',
          'T1',
          '08:00',
          '16:00',
          '--',
          '--',
          'Permiso con goce de sueldo',
        ],
      ]),
    );
    expect(result.some((r) => r.clave === '1')).toBe(false);
    expect(result.find((r) => r.clave === '3')).toBeTruthy();
  });

  it('Horario DESCANSO sin fichajes → solo clave 18, no falta 1', () => {
    const result = svc.convertTarjetaIncidencias(
      view([['605', '14/11/2026', 'DESCANSO', '', '', '--', '--', '']]),
    );
    expect(result.some((r) => r.clave === '1')).toBe(false);
    expect(result.filter((r) => r.clave === '18').length).toBe(1);
    expect(result.length).toBe(1);
  });

  it('con entrada o salida → no crea falta 1', () => {
    const soloEntrada = svc.convertTarjetaIncidencias(
      view([['603', '12/11/2026', 'T1', '08:00', '16:00', '08:00', '--', '']]),
    );
    const soloSalida = svc.convertTarjetaIncidencias(
      view([['604', '13/11/2026', 'T1', '08:00', '16:00', '--', '16:00', '']]),
    );
    expect(soloEntrada.some((r) => r.clave === '1')).toBe(false);
    expect(soloSalida.some((r) => r.clave === '1')).toBe(false);
  });
});
