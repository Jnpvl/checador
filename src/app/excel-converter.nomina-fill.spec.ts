import { ExcelConverterService } from './excel-converter.service';

describe('ExcelConverterService · Checador viejo relleno', () => {
  const svc = new ExcelConverterService();

  function dayRow(
    label: string,
    ent: string | number | '' = '',
    sal: string | number | '' = '',
    c0: string | number = '',
  ): (string | number | null)[] {
    const row: (string | number | null)[] = Array(10).fill('');
    row[0] = c0;
    row[4] = label;
    row[5] = ent;
    row[8] = sal;
    return row;
  }

  function empRow(id: string, name: string): (string | number | null)[] {
    const row: (string | number | null)[] = Array(10).fill('');
    row[0] = '1';
    row[3] = id;
    row[4] = name;
    return row;
  }

  it('cerca de 8–9:00 → Sal. = 16:00 mismo día y marca usuario rellenado', () => {
    const result = svc.convertNominaMatrix([
      empRow('100', 'EMP TEST'),
      dayRow('Mi 25-Nov-26', '09:00', ''),
    ]);

    const preview = result.nominaPreview?.[0];
    expect(preview?.status).toBe('filled_salida');
    expect(preview?.salidaFilled).toBe(true);
    expect(preview?.entradaFilled).toBe(false);
    expect(preview?.shiftPattern).toBe('cerca_9');
    expect(preview?.salida).toContain('04:00:00 PM');
    expect(preview?.salida).toContain('25/11/2026');
    expect(preview?.nightShiftRolled).toBe(false);

    const salidaErp = result.rows.find((r) => r.TIPO === 'SALIDA');
    expect(salidaErp?.rellenado).toBe(true);
    const entradaErp = result.rows.find((r) => r.TIPO === 'ENTRADA');
    expect(entradaErp?.rellenado).toBeFalsy();
  });

  it('Ent. ~07:54 (bug reportado) → Sal. 16:00, no +16h', () => {
    const result = svc.convertNominaMatrix([
      empRow('466', 'MANANA'),
      dayRow('Ju 26-Nov-26', '07:54', ''),
    ]);

    const preview = result.nominaPreview?.[0];
    expect(preview?.status).toBe('filled_salida');
    expect(preview?.shiftPattern).toBe('cerca_9');
    expect(preview?.salida).toContain('26/11/2026');
    expect(preview?.salida).toContain('04:00:00 PM');
    expect(preview?.salida).not.toContain('11:54:00 PM');
  });

  it('cerca de 16:00 → Sal. = 23:30 mismo día', () => {
    const result = svc.convertNominaMatrix([
      empRow('101', 'TARDE'),
      dayRow('Mi 25-Nov-26', '16:05', ''),
    ]);

    const preview = result.nominaPreview?.[0];
    expect(preview?.status).toBe('filled_salida');
    expect(preview?.shiftPattern).toBe('cerca_16');
    expect(preview?.salida).toContain('25/11/2026');
    expect(preview?.salida).toContain('11:30:00 PM');
  });

  it('cerca de 20:00 → Sal. = 03:00 día siguiente', () => {
    const result = svc.convertNominaMatrix([
      empRow('102', 'NOCHE'),
      dayRow('Mi 25-Nov-26', '19:50', ''),
    ]);

    const preview = result.nominaPreview?.[0];
    expect(preview?.status).toBe('filled_salida');
    expect(preview?.shiftPattern).toBe('cerca_20');
    expect(preview?.nightShiftRolled).toBe(true);
    expect(preview?.salida).toContain('26/11/2026');
    expect(preview?.salida).toContain('03:00:00 AM');
  });

  it('hay Sal. cerca de 16:00 y falta Ent. → Ent. = 09:00', () => {
    const result = svc.convertNominaMatrix([
      empRow('105', 'REV 9'),
      dayRow('Mi 25-Nov-26', '', '16:00'),
    ]);

    const preview = result.nominaPreview?.[0];
    expect(preview?.status).toBe('filled_entrada');
    expect(preview?.shiftPattern).toBe('cerca_9');
    expect(preview?.entrada).toContain('09:00:00 AM');
    expect(preview?.entrada).toContain('25/11/2026');
    expect(result.rows.find((r) => r.TIPO === 'ENTRADA')?.rellenado).toBe(true);
  });

  it('hay Sal. cerca de 23:30 y falta Ent. → Ent. = 16:00', () => {
    const result = svc.convertNominaMatrix([
      empRow('103', 'REV 16'),
      dayRow('Mi 25-Nov-26', '', '23:30'),
    ]);

    const preview = result.nominaPreview?.[0];
    expect(preview?.status).toBe('filled_entrada');
    expect(preview?.entradaFilled).toBe(true);
    expect(preview?.shiftPattern).toBe('cerca_16');
    expect(preview?.entrada).toContain('04:00:00 PM');
    expect(result.rows.find((r) => r.TIPO === 'ENTRADA')?.rellenado).toBe(true);
  });

  it('hay Sal. cerca de 03:00 y falta Ent. → Ent. = 20:00', () => {
    const result = svc.convertNominaMatrix([
      empRow('104', 'REV 20'),
      dayRow('Mi 25-Nov-26', '', '03:00'),
    ]);

    const preview = result.nominaPreview?.[0];
    expect(preview?.status).toBe('filled_entrada');
    expect(preview?.shiftPattern).toBe('cerca_20');
    expect(preview?.entrada).toContain('08:00:00 PM');
    expect(preview?.nightShiftRolled).toBe(true);
  });

  it('Descanso sin Ent./Sal. no se rellena', () => {
    const result = svc.convertNominaMatrix([
      empRow('106', 'DESCANSO'),
      dayRow('Do 29-Nov-26', '', '', 'Descanso'),
      dayRow('Lu 30-Nov-26', '09:00', '17:00'),
    ]);

    const omitted = result.nominaPreview?.find((r) => r.dia.startsWith('Do'));
    expect(omitted?.status).toBe('omitted');
    expect(omitted?.incidencia).toBe('descanso');
    expect(result.rows.every((r) => !r.FECHA.includes('29/11/2026'))).toBe(true);
  });

  it('export BIFF5 sigue con solo columnas ERP (sin nota rellenado)', () => {
    const result = svc.convertNominaMatrix([
      empRow('107', 'EXPORT'),
      dayRow('Mi 25-Nov-26', '09:00', ''),
    ]);
    const wb = svc.buildErpWorkbook(result.rows);
    const sheet = wb.Sheets['Hoja1'];
    expect(sheet['A1']?.v).toBe('CVE_EMPL');
    expect(sheet['E1']?.v).toBe('TIPO');
    expect(sheet['F1']).toBeUndefined();
  });
});
