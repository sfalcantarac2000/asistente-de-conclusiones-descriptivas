# Asistente de Conclusiones Descriptivas

Aplicación web para el registro dinámico de notas, conclusiones descriptivas y generación del consolidado trimestral en Word para Educación Inicial (SIAGIE).

## Funcionalidades
- Carga dinámica de registros SIAGIE en Excel (`.xlsx`) con soporte para cualquier cantidad de alumnos.
- Llenado guiado libro por libro estilo Excel manteniendo las columnas protegidas intactas.
- Autoguardado automático en el navegador (`localStorage`), sin consumir espacio en servidor ni en Google Drive.
- Dashboard dinámico con filtros por Área y Competencia, análisis transversal por alumno y desplegables interactivos por calificación (`AD`, `A`, `B`, `C`).
- Dos entregables descargables:
  1. **Excel base de datos lleno (`.xlsx`)** conservando el nombre exacto del archivo subido.
  2. **Consolidación de Evaluación en Word (`.docx`)** (`CONSOLIDACIÓN DE EVALUACIÓN _ TRIMESTRE.docx`) con las 3 tablas del modelo oficial.

## Despliegue
Preparado para desplegarse directamente en **Vercel** (Python + Flask serverless) desde **GitHub**.
