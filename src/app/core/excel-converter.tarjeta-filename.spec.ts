import { ExcelConverterService, ErpRow, TarjetaSheetView } from './excel-converter.service';

describe('ExcelConverterService · nombre asistencia Tarjeta por fecha origen', () => {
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

  function erp(fecha: string, tipo: 'ENTRADA' | 'SALIDA' = 'ENTRADA'): ErpRow {
    return {
      CVE_EMPL: '601',
      FECHA: fecha,
      LUGAR: 'GENERAL',
      CVE_SUC: 'MAT',
      TIPO: tipo,
    };
  }

  it('usa Fecha origen menor aunque el día 16 no se exporte', () => {
    const origin = view([
      ['601', '16/11/2026', '', '', '', '--', '--', ''],
      ['601', '17/11/2026', 'T1', '08:00', '16:00', '08:00', '16:00', ''],
    ]);
    const exported = [
      erp('17/11/2026 08:00:00 AM', 'ENTRADA'),
      erp('17/11/2026 04:00:00 PM', 'SALIDA'),
    ];

    expect(svc.buildErpExportFilename(exported)).toBe(
      '17-11-2026-ASISTENCIA-PARA-ALPHAERP.xls',
    );
    expect(svc.buildErpExportFilename(exported, origin)).toBe(
      '16-11-2026-17-11-2026-ASISTENCIA-PARA-ALPHAERP.xls',
    );
  });

  it('usa Fecha origen mayor aunque el último día no se exporte', () => {
    const origin = view([
      ['601', '17/11/2026', 'T1', '08:00', '16:00', '08:00', '16:00', ''],
      ['601', '18/11/2026', '', '', '', '--', '--', ''],
    ]);
    const exported = [
      erp('17/11/2026 08:00:00 AM', 'ENTRADA'),
      erp('17/11/2026 04:00:00 PM', 'SALIDA'),
    ];

    expect(svc.buildErpExportFilename(exported, origin)).toBe(
      '17-11-2026-18-11-2026-ASISTENCIA-PARA-ALPHAERP.xls',
    );
  });

  it('sin vista origen sigue usando FECHA exportada', () => {
    const exported = [
      erp('17/11/2026 08:00:00 AM', 'ENTRADA'),
      erp('18/11/2026 04:00:00 PM', 'SALIDA'),
    ];
    expect(svc.buildErpExportFilename(exported)).toBe(
      '17-11-2026-18-11-2026-ASISTENCIA-PARA-ALPHAERP.xls',
    );
  });
});
