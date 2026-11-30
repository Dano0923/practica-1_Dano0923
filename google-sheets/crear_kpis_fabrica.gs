/**
 * Genera un libro de Google Sheets con datos ficticios de noviembre de 2026
 * para una fábrica de componentes mecatrónicos.
 * Ejecuta createFabricaMecatronicaSheet() y autoriza el acceso solicitado.
 */
function createFabricaMecatronicaSheet() {
  const ss = SpreadsheetApp.create('KPIs de planta - Componentes mecatrónicos - Noviembre 2026');
  ss.setSpreadsheetLocale('en_US');

  const dashboard = ss.getSheets()[0];
  dashboard.setName('Dashboard');
  const daily = ss.insertSheet('Produccion diaria');
  const catalog = ss.insertSheet('Catalogo y definiciones');

  const headers = [
    'Fecha', 'Turno', 'Línea', 'Producto', 'Tiempo programado (min)',
    'Paros planificados (min)', 'Tiempo producción planificado (min)',
    'Paros no planificados (min)', 'Tiempo operativo (min)',
    'Ciclo ideal (min/pza)', 'Piezas totales', 'Buenas a primera',
    'Retrabajo', 'Scrap', 'Disponibilidad', 'Rendimiento', 'Calidad',
    'OEE', 'FPY', 'Cumplimiento de producción'
  ];
  const rows = [headers];
  const products = ['Actuador MX-20', 'Sensor inductivo SI-8', 'Controlador MC-4'];
  const lines = ['Línea A', 'Línea B'];

  // Días laborables de noviembre de 2026; fines de semana sin turno programado.
  for (let day = 1; day <= 30; day++) {
    const date = new Date(2026, 10, day);
    const weekday = date.getDay();
    const isWorkday = weekday !== 0 && weekday !== 6;
    const planned = isWorkday ? 480 : 0;
    const plannedStops = isWorkday ? 30 : 0;
    const plannedProduction = planned - plannedStops;
    const unplannedStops = isWorkday ? 14 + ((day * 7) % 34) : 0;
    const runtime = plannedProduction - unplannedStops;
    const idealCycle = 0.8;
    const performanceFactor = 0.89 + ((day * 11) % 9) / 100;
    const total = isWorkday ? Math.floor(runtime / idealCycle * performanceFactor) : 0;
    const rework = isWorkday ? 5 + ((day * 3) % 10) : 0;
    const scrap = isWorkday ? 2 + ((day * 5) % 6) : 0;
    const good = total - rework - scrap;
    const product = products[(day - 1) % products.length];
    const line = lines[(day - 1) % lines.length];
    const r = day + 1;

    rows.push([
      date, isWorkday ? 'Turno 1' : 'Sin turno', line, product,
      planned, plannedStops, `=E${r}-F${r}`, unplannedStops,
      `=G${r}-H${r}`, idealCycle, total, good, rework, scrap,
      `=IFERROR(I${r}/G${r},0)`, `=IFERROR(J${r}*K${r}/I${r},0)`,
      `=IFERROR(L${r}/K${r},0)`, `=O${r}*P${r}*Q${r}`,
      `=IFERROR(L${r}/K${r},0)`, `=IFERROR(K${r}/(G${r}/J${r}),0)`
    ]);
  }
  daily.getRange(1, 1, rows.length, headers.length).setValues(rows);
  daily.setFrozenRows(1);
  daily.getRange(2, 1, 30, 1).setNumberFormat('dd/mm/yyyy');
  daily.getRange(2, 15, 30, 6).setNumberFormat('0.0%');
  daily.getRange(1, 1, 1, headers.length)
    .setBackground('#17365D').setFontColor('#FFFFFF').setFontWeight('bold').setWrap(true);
  daily.getRange(2, 1, 30, headers.length).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_BLUE);
  daily.autoResizeColumns(1, headers.length);
  daily.setColumnWidth(4, 190);
  daily.setColumnWidth(1, 105);
  daily.getRange(1, 1, rows.length, headers.length).createFilter();

  const dashboardRows = [
    ['Indicador mensual', 'Resultado', 'Referencia / meta'],
    ['Mes', 'Noviembre 2026', 'Datos ficticios; turnos de lunes a viernes'],
    ['Piezas totales producidas', "=SUM('Produccion diaria'!K2:K31)", 'Buenas + retrabajo + scrap'],
    ['Piezas buenas a primera', "=SUM('Produccion diaria'!L2:L31)", 'Sin retrabajo'],
    ['Piezas a retrabajar', "=SUM('Produccion diaria'!M2:M31)", 'Recuperables; no contar como buenas hasta reinspección'],
    ['Piezas scrap', "=SUM('Produccion diaria'!N2:N31)", 'No recuperables'],
    ['Tiempo producción planificado (min)', "=SUM('Produccion diaria'!G2:G31)", 'Tiempo programado menos paros planificados'],
    ['Tiempo operativo (min)', "=SUM('Produccion diaria'!I2:I31)", 'Planificado menos paros no planificados'],
    ['Paros no planificados (min)', "=SUM('Produccion diaria'!H2:H31)", 'Pérdida de disponibilidad'],
    ['Disponibilidad', "=IFERROR(B8/B7,0)", 'Meta referencial ≥ 90%'],
    ['Rendimiento', "=IFERROR(SUMPRODUCT('Produccion diaria'!J2:J31,'Produccion diaria'!K2:K31)/B8,0)", 'Meta referencial ≥ 95%'],
    ['Calidad', "=IFERROR(B4/B3,0)", 'Buenas a primera / piezas totales; meta ≥ 99%'],
    ['OEE', '=B10*B11*B12', 'Disponibilidad × Rendimiento × Calidad; meta ≥ 85%'],
    ['FPY (rendimiento a la primera)', "=IFERROR(B4/B3,0)", 'Piezas buenas a primera / piezas totales'],
    ['Tasa de retrabajo', "=IFERROR(B5/B3,0)", 'Meta referencial ≤ 3%'],
    ['Tasa de scrap', "=IFERROR(B6/B3,0)", 'Meta referencial ≤ 1.5%'],
    ['Cumplimiento de capacidad teórica', "=IFERROR(B3/SUMPRODUCT('Produccion diaria'!G2:G31,1/'Produccion diaria'!J2:J31),0)", 'Producción real / capacidad teórica programada']
  ];
  dashboard.getRange(1, 1, dashboardRows.length, 3).setValues(dashboardRows);
  dashboard.setFrozenRows(1);
  dashboard.getRange('A1:C1').setBackground('#17365D').setFontColor('#FFFFFF').setFontWeight('bold');
  dashboard.getRange('A2:C17').applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_BLUE);
  dashboard.getRange('B10:B17').setNumberFormat('0.0%');
  dashboard.getRange('B3:B9').setNumberFormat('#,##0.0');
  dashboard.getRange('B13').setNumberFormat('0.0%');
  dashboard.getRange('A13:B13').setBackground('#D9EAD3').setFontWeight('bold');
  dashboard.setColumnWidth(1, 280);
  dashboard.setColumnWidth(2, 180);
  dashboard.setColumnWidth(3, 440);
  dashboard.getRange('A19:C19').merge().setValue('Interpretación: el OEE mensual se calcula con los tiempos y piezas agregados del mes (promedio ponderado), no como promedio simple de los OEE diarios.');
  dashboard.getRange('A19:C19').setWrap(true).setBackground('#FFF2CC');
  dashboard.setRowHeight(19, 42);

  const definitions = [
    ['Campo / KPI', 'Definición'],
    ['Disponibilidad', 'Tiempo operativo ÷ tiempo de producción planificado. Los paros planificados se excluyen del denominador.'],
    ['Rendimiento', '(Ciclo ideal × piezas totales) ÷ tiempo operativo. Puede superar 100% si los datos reales exceden la capacidad nominal.'],
    ['Calidad', 'Piezas buenas a primera ÷ piezas totales. Las piezas de retrabajo no se consideran buenas a primera.'],
    ['OEE', 'Disponibilidad × Rendimiento × Calidad. Se calcula como KPI ponderado a partir de los totales mensuales.'],
    ['FPY', 'First Pass Yield: piezas buenas a primera ÷ piezas totales. En este ejemplo coincide con Calidad.'],
    ['Retrabajo', 'Piezas que requieren corrección o una operación adicional antes de poder liberarse. No se suman a buenas a primera.'],
    ['Scrap', 'Piezas no conformes que se consideran no recuperables.'],
    ['Cumplimiento de producción', 'Piezas totales ÷ capacidad teórica del tiempo planificado, donde capacidad teórica = minutos planificados ÷ ciclo ideal.'],
    ['Supuestos', 'Ejemplo didáctico ficticio. Una línea, un turno diario de lunes a viernes, 480 min programados, 30 min de paros planificados y ciclo ideal de 0.8 min/pieza. No representa registros reales.'],
    ['Uso', 'En Produccion diaria se pueden reemplazar las cifras por datos reales; no sobrescribas las celdas que empiezan con = porque contienen fórmulas.']
  ];
  catalog.getRange(1, 1, definitions.length, 2).setValues(definitions);
  catalog.setFrozenRows(1);
  catalog.getRange('A1:B1').setBackground('#17365D').setFontColor('#FFFFFF').setFontWeight('bold');
  catalog.getRange(2, 1, definitions.length - 1, 2).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_BLUE);
  catalog.setColumnWidth(1, 230);
  catalog.setColumnWidth(2, 850);
  catalog.getRange(1, 1, definitions.length, 2).setWrap(true);
  catalog.setRowHeights(2, definitions.length - 1, 48);

  Logger.log('Hoja creada: ' + ss.getUrl());
  return ss.getUrl();
}
