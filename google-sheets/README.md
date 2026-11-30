# KPIs de fábrica mecatrónica para Google Sheets

Este proyecto incluye un generador de una hoja de cálculo con datos ficticios diarios para noviembre de 2026. Crea pestañas de **Dashboard**, **Produccion diaria** y **Catalogo y definiciones**, con indicadores de OEE, disponibilidad, rendimiento, calidad, FPY, piezas buenas a primera, retrabajo, scrap y paros.

## Crear la hoja en tu Google Drive

1. Abre [script.google.com](https://script.google.com/) e inicia sesión.
2. Crea un proyecto nuevo y pega el contenido de `google-sheets/crear_kpis_fabrica.gs` en el editor.
3. Guarda el proyecto y ejecuta `createFabricaMecatronicaSheet`.
4. Acepta los permisos que solicita Google Apps Script para crear una hoja de cálculo.
5. En el registro de ejecución, abre el enlace que empieza por **Hoja creada:**.

El script crea un Google Sheets nuevo en tu Drive cada vez que se ejecuta. Los datos son de ejemplo, no registros de una fábrica real. La operación se supone de lunes a viernes, con un turno de 480 minutos y 30 minutos de paros planificados. Las fórmulas del dashboard agregan los datos del mes y calculan el OEE ponderado.
