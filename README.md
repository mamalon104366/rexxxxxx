# Informe de instalación de React Native — Grupo Debian (UNIPAZ)

Informe de práctica de la Unidad 1 de Desarrollo de Aplicaciones Móviles,
Escuela de Ciencias, Ingeniería Informática, Instituto Universitario de la Paz.

## Contenido del repositorio

| Ruta | Descripción |
|---|---|
| `Informe_Instalacion_ReactNative_GrupoDebian.docx` | Documento final (31 páginas, 13 figuras, 8 tablas). |
| `evidencias/` | Capturas de pantalla y salidas de terminal usadas en el informe. |
| `proyecto/` | Archivos del proyecto Expo generado durante la práctica. |
| `generar_informe.js` | Script que produce el documento a partir de las evidencias. |
| `toc.json` | Números de página del índice, calculados sobre el documento renderizado. |

## Regenerar el documento

    npm install docx
    node generar_informe.js pasada1   # borrador, para recalcular la paginación
    node generar_informe.js pasada2   # documento final con el índice ajustado

## Entorno de verificación

Ubuntu 24.04.4 LTS · Node.js v22.22.2 · npm 10.9.7 · Expo CLI 57.0.26
Expo SDK 57.0.24 · React Native 0.86.3 · React 19.2.3
