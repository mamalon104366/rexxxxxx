/**
 * Generador del informe de práctica:
 * "Instalación y verificación del entorno de desarrollo React Native con Expo SDK 57"
 * Grupo Debian — Ingeniería Informática — UNIPAZ
 */
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, WidthType, BorderStyle, ShadingType, VerticalAlign,
  PageBreak, Footer, PageNumber, LevelFormat, Tab, TabStopType, TabStopPosition,
} = require('docx');

const EV = path.join(__dirname, 'evidencias');
const CONTENT_W = 9360;              // 12240 - 2*1440 (carta, márgenes de 1")
const SERIF = 'Times New Roman';
const MONO = 'Consolas';
const AZUL = '1F3864';
const GRIS = '44546A';

// ---------- utilidades ----------
function pngSize(file) {
  const b = fs.readFileSync(file);
  return { w: b.readUInt32BE(16), h: b.readUInt32BE(20) };
}

const tocEntries = [];
let figN = 0, tabN = 0;

function p(text, opts = {}) {
  const {
    size = 24, bold = false, italics = false, align = AlignmentType.JUSTIFIED,
    before = 0, after = 120, line = 360, font = SERIF, color, indent,
  } = opts;
  return new Paragraph({
    alignment: align,
    spacing: { before, after, line },
    indent,
    children: [new TextRun({ text, size, bold, italics, font, color })],
  });
}

// Párrafo con fragmentos mixtos: ['texto', {t:'code', c:true}, ...]
function pr(parts, opts = {}) {
  const { align = AlignmentType.JUSTIFIED, before = 0, after = 120, line = 360, indent } = opts;
  return new Paragraph({
    alignment: align,
    spacing: { before, after, line },
    indent,
    children: parts.map((x) =>
      typeof x === 'string'
        ? new TextRun({ text: x, size: 24, font: SERIF })
        : new TextRun({
            text: x.t, size: x.c ? 20 : 24, font: x.c ? MONO : SERIF,
            bold: !!x.b, italics: !!x.i, color: x.color,
          })
    ),
  });
}

function h1(num, text, saltoAntes = false) {
  tocEntries.push({ lvl: 1, text: `${num}. ${text}` });
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    pageBreakBefore: saltoAntes,
    spacing: { before: saltoAntes ? 0 : 360, after: 180, line: 360, lineRule: 'auto' },
    children: [new TextRun({ text: `${num}. ${text.toUpperCase()}`, size: 26, bold: true, font: SERIF, color: AZUL })],
  });
}

function h2(num, text) {
  tocEntries.push({ lvl: 2, text: `${num} ${text}` });
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 280, after: 140, line: 360, lineRule: 'auto' },
    children: [new TextRun({ text: `${num} ${text}`, size: 24, bold: true, font: SERIF, color: AZUL })],
  });
}

function h3(num, text) {
  tocEntries.push({ lvl: 3, text: `${num} ${text}` });
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 240, after: 120, line: 360, lineRule: 'auto' },
    children: [new TextRun({ text: `${num} ${text}`, size: 24, bold: true, italics: true, font: SERIF, color: GRIS })],
  });
}

function figura(file, caption, maxW = 600) {
  figN += 1;
  const { w, h } = pngSize(path.join(EV, file));
  const width = Math.min(maxW, w);
  const height = Math.round((h / w) * width);
  return [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 200, after: 80 },
      children: [new ImageRun({ type: 'png', data: fs.readFileSync(path.join(EV, file)), transformation: { width, height } })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 240, line: 240, lineRule: 'auto' },
      children: [
        new TextRun({ text: `Figura ${figN}. `, size: 20, bold: true, font: SERIF }),
        new TextRun({ text: caption, size: 20, font: SERIF }),
      ],
    }),
  ];
}

// Dos figuras lado a lado
function figuraDoble(f1, c1, f2, c2, caption, colW = 250) {
  figN += 1;
  const mk = (f) => {
    const { w, h } = pngSize(path.join(EV, f));
    return new ImageRun({ type: 'png', data: fs.readFileSync(path.join(EV, f)),
      transformation: { width: colW, height: Math.round((h / w) * colW) } });
  };
  const cell = (f, sub) => new TableCell({
    width: { size: CONTENT_W / 2, type: WidthType.DXA },
    margins: { top: 80, bottom: 80, left: 80, right: 80 },
    borders: noBorders(),
    children: [
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [mk(f)] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0, line: 240, lineRule: 'auto' },
        children: [new TextRun({ text: sub, size: 18, italics: true, font: SERIF })] }),
    ],
  });
  return [
    new Table({
      columnWidths: [CONTENT_W / 2, CONTENT_W / 2],
      width: { size: CONTENT_W, type: WidthType.DXA },
      borders: noBorders(),
      rows: [new TableRow({ children: [cell(f1, c1), cell(f2, c2)] })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 100, after: 240, line: 240, lineRule: 'auto' },
      children: [
        new TextRun({ text: `Figura ${figN}. `, size: 20, bold: true, font: SERIF }),
        new TextRun({ text: caption, size: 20, font: SERIF }),
      ],
    }),
  ];
}

function noBorders() {
  const n = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  return { top: n, bottom: n, left: n, right: n, insideHorizontal: n, insideVertical: n };
}

function tablaTitulo(caption) {
  tabN += 1;
  return new Paragraph({
    spacing: { before: 240, after: 100, line: 240, lineRule: 'auto' },
    children: [
      new TextRun({ text: `Tabla ${tabN}. `, size: 20, bold: true, font: SERIF }),
      new TextRun({ text: caption, size: 20, font: SERIF }),
    ],
  });
}

/** filas: [[c1,c2,...], ...]; la primera es encabezado */
function tabla(caption, widths, filas, opts = {}) {
  const { fontSize = 20, monoCols = [] } = opts;
  const total = widths.reduce((a, b) => a + b, 0);
  const cols = widths.map((x) => Math.round((x / total) * CONTENT_W));
  const borde = { style: BorderStyle.SINGLE, size: 4, color: 'AAB2C0' };

  const rows = filas.map((fila, ri) =>
    new TableRow({
      tableHeader: ri === 0,
      cantSplit: true,
      children: fila.map((celda, ci) =>
        new TableCell({
          width: { size: cols[ci], type: WidthType.DXA },
          margins: { top: 70, bottom: 70, left: 100, right: 100 },
          verticalAlign: VerticalAlign.CENTER,
          shading: ri === 0
            ? { type: ShadingType.CLEAR, fill: 'E7EBF2', color: 'auto' }
            : (ri % 2 === 0 ? { type: ShadingType.CLEAR, fill: 'F6F8FB', color: 'auto' } : undefined),
          children: String(celda).split('\n').map((linea, li, arr) =>
            new Paragraph({
              spacing: { before: 0, after: li === arr.length - 1 ? 0 : 40, line: 240, lineRule: 'auto' },
              alignment: AlignmentType.LEFT,
              children: [new TextRun({
                text: linea,
                size: monoCols.includes(ci) && ri > 0 ? fontSize - 2 : fontSize,
                bold: ri === 0,
                font: monoCols.includes(ci) && ri > 0 ? MONO : SERIF,
              })],
            })
          ),
        })
      ),
    })
  );

  return [tablaTitulo(caption), new Table({
    columnWidths: cols,
    width: { size: CONTENT_W, type: WidthType.DXA },
    borders: {
      top: borde, bottom: borde, left: borde, right: borde,
      insideHorizontal: borde, insideVertical: borde,
    },
    rows,
  }), new Paragraph({ spacing: { after: 160 }, children: [] })];
}

/** Bloque de comandos con fondo gris */
function codigo(lineas, titulo) {
  const borde = { style: BorderStyle.SINGLE, size: 4, color: 'C9D2DF' };
  const hijos = [];
  if (titulo) {
    hijos.push(new Paragraph({
      spacing: { before: 0, after: 80, line: 240, lineRule: 'auto' },
      children: [new TextRun({ text: titulo, size: 18, bold: true, font: SERIF, color: GRIS })],
    }));
  }
  lineas.forEach((l) => {
    const coment = l.trimStart().startsWith('#');
    hijos.push(new Paragraph({
      spacing: { before: 0, after: 0, line: 240, lineRule: 'auto' },
      children: [new TextRun({ text: l === '' ? ' ' : l, size: 17, font: MONO, color: coment ? '6B7280' : '1B1F27' })],
    }));
  });
  return [new Table({
    columnWidths: [CONTENT_W],
    width: { size: CONTENT_W, type: WidthType.DXA },
    borders: { top: borde, bottom: borde, left: borde, right: borde, insideHorizontal: borde, insideVertical: borde },
    rows: [new TableRow({
      cantSplit: true,
      children: [new TableCell({
        width: { size: CONTENT_W, type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, fill: 'F4F6F9', color: 'auto' },
        margins: { top: 140, bottom: 140, left: 180, right: 140 },
        children: hijos,
      })],
    })],
  }), new Paragraph({ spacing: { after: 160, line: 240, lineRule: 'auto' }, children: [] })];
}

function espacio(after = 160) {
  return new Paragraph({ spacing: { after }, children: [] });
}

function vinheta(texto, nivel = 0) {
  return new Paragraph({
    numbering: { reference: 'lista-vinetas', level: nivel },
    spacing: { after: 80, line: 340, lineRule: 'auto' },
    alignment: AlignmentType.JUSTIFIED,
    children: [new TextRun({ text: texto, size: 24, font: SERIF })],
  });
}

function vinhetaMix(parts, nivel = 0) {
  return new Paragraph({
    numbering: { reference: 'lista-vinetas', level: nivel },
    spacing: { after: 80, line: 340, lineRule: 'auto' },
    alignment: AlignmentType.JUSTIFIED,
    children: parts.map((x) => typeof x === 'string'
      ? new TextRun({ text: x, size: 24, font: SERIF })
      : new TextRun({ text: x.t, size: x.c ? 20 : 24, font: x.c ? MONO : SERIF, bold: !!x.b, italics: !!x.i })),
  });
}

function numerado(texto, ref = 'lista-numerada') {
  return new Paragraph({
    numbering: { reference: ref, level: 0 },
    spacing: { after: 80, line: 340, lineRule: 'auto' },
    alignment: AlignmentType.JUSTIFIED,
    children: [new TextRun({ text: texto, size: 24, font: SERIF })],
  });
}

function numeradoMix(parts, ref = 'lista-numerada') {
  return new Paragraph({
    numbering: { reference: ref, level: 0 },
    spacing: { after: 80, line: 340, lineRule: 'auto' },
    alignment: AlignmentType.JUSTIFIED,
    children: parts.map((x) => typeof x === 'string'
      ? new TextRun({ text: x, size: 24, font: SERIF })
      : new TextRun({ text: x.t, size: x.c ? 20 : 24, font: x.c ? MONO : SERIF, bold: !!x.b, italics: !!x.i })),
  });
}

// ---------------------------------------------------------------- PORTADA
function portada() {
  const c = (t, o = {}) => new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: o.after ?? 120, before: o.before ?? 0, line: 300, lineRule: 'auto' },
    children: [new TextRun({
      text: t, size: o.size ?? 24, bold: o.bold ?? false, font: SERIF,
      color: o.color, allCaps: o.caps ?? false, italics: o.italics ?? false,
    })],
  });

  const linea = new Paragraph({
    spacing: { before: 200, after: 200 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: AZUL, space: 6 } },
    children: [],
  });

  return [
    c('INSTITUTO UNIVERSITARIO DE LA PAZ', { size: 30, bold: true, color: AZUL, before: 1100, after: 60 }),
    c('UNIPAZ', { size: 24, bold: true, color: GRIS, after: 40 }),
    c('Escuela de Ciencias', { size: 24, after: 40 }),
    c('Programa de Ingeniería Informática', { size: 24, after: 0 }),
    linea,
    c('Instalación y verificación del entorno de desarrollo', { size: 32, bold: true, before: 500, after: 60 }),
    c('para React Native con Expo SDK 57', { size: 32, bold: true, after: 200 }),
    c('Informe de práctica de la Unidad 1', { size: 24, italics: true, color: GRIS, after: 1500 }),

    c('Presentado por:', { size: 24, bold: true, after: 120 }),
    c('Esteban Merlano', { size: 24, after: 50 }),
    c('Keyner Trujillo', { size: 24, after: 50 }),
    c('Andrés Rangel', { size: 24, after: 300 }),
    c('Grupo: Debian', { size: 24, bold: true, after: 1400 }),

    c('Asignatura:', { size: 24, bold: true, after: 60 }),
    c('Desarrollo de Aplicaciones Móviles', { size: 24, after: 560 }),

    c('Barrancabermeja, Santander', { size: 24, after: 50 }),
    c('23 de septiembre de 2026', { size: 24, after: 0 }),
    new Paragraph({ children: [new PageBreak()] }),
  ];
}

// ---------------------------------------------------------------- CONTENIDO (2.ª pasada)
function contenido(paginas) {
  if (!paginas) paginas = tocEntries.map((e) => ({ ...e, page: 0 }));
  const items = paginas.map((e) => new Paragraph({
    spacing: { after: 40, line: 300, lineRule: 'auto' },
    indent: { left: e.lvl === 1 ? 0 : (e.lvl === 2 ? 340 : 680) },
    tabStops: [{ type: TabStopType.RIGHT, position: CONTENT_W, leader: 'dot' }],
    children: [
      new TextRun({ text: e.text, size: 22, bold: e.lvl === 1, font: SERIF }),
      new TextRun({ children: [new Tab(), String(e.page)], size: 22, font: SERIF }),
    ],
  }));
  return [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 280, before: 160 },
      children: [new TextRun({ text: 'CONTENIDO', size: 28, bold: true, font: SERIF, color: AZUL })],
    }),
    ...items,
  ];
}

// ---------------------------------------------------------------- CUERPO
function cuerpo() {
  const b = [];

  // ===== 1. INTRODUCCIÓN =====
  b.push(h1(1, 'Introducción', true));
  b.push(p('El desarrollo de aplicaciones móviles multiplataforma con React Native exige, antes de escribir la primera línea de código, un entorno de trabajo correctamente configurado. A diferencia de otros lenguajes en los que basta con un compilador, aquí intervienen varias herramientas encadenadas: un motor de JavaScript, un gestor de paquetes, un empaquetador, un conjunto de herramientas de compilación nativa y, opcionalmente, un servicio de compilación remota. Cuando una de esas piezas falta o queda mal enlazada, el error que aparece rara vez señala la causa real, y el tiempo se pierde en reinstalaciones a ciegas.'));
  b.push(p('Este informe documenta la instalación y la verificación del entorno propuesto en la guía de la Unidad 1 de la asignatura, siguiendo los siete pasos allí definidos. No se limita a repetir las instrucciones: cada paso se ejecutó sobre un equipo real, se registró la salida obtenida y se contrastó con la salida esperada por la guía. Cuando hubo diferencias, se dejaron consignadas.'));
  b.push(p('El trabajo se complementó con cinco pruebas funcionales sobre el proyecto recién creado, entre ellas la comprobación del mecanismo de recarga en caliente y la reproducción controlada del error más frecuente en quienes vienen de desarrollo web. El resultado es un registro reproducible que puede servir de referencia al resto del grupo durante el semestre.'));

  b.push(h2('1.1', 'Objetivo general'));
  b.push(p('Instalar, configurar y verificar un entorno funcional de desarrollo para React Native basado en Expo SDK 57, dejando constancia documental de cada paso y de su comprobación.'));

  b.push(h2('1.2', 'Objetivos específicos'));
  b.push(vinheta('Instalar la versión de soporte extendido de Node.js exigida por Expo SDK 57 y confirmar la disponibilidad de npm y npx.'));
  b.push(vinhetaMix(['Generar un proyecto con ', { t: 'create-expo-app', c: true }, ' y verificar que las versiones de React Native y React correspondan a las fijadas por el SDK.']));
  b.push(vinheta('Levantar el servidor de desarrollo y comprobar la carga de la aplicación mediante el código QR de Expo Go.'));
  b.push(vinhetaMix(['Ejecutar el diagnóstico ', { t: 'expo-doctor', c: true }, ' e interpretar cada comprobación que no resulte satisfactoria.']));
  b.push(vinheta('Someter el proyecto a un conjunto de pruebas funcionales que evidencien el estado de React, la recarga en caliente y el manejo de errores.'));
  b.push(vinheta('Documentar las diferencias observadas entre la guía y el comportamiento real de las herramientas en su versión actual.'));

  b.push(h2('1.3', 'Alcance y limitaciones'));
  b.push(p('Se ejecutaron y evidenciaron por completo los pasos 1, 2, 3 y 7, además de las pruebas funcionales y el desarrollo de la primera pantalla. Los pasos 4, 5 y 6 dependen de Android Studio, del SDK de Android y de un emulador; en el equipo de verificación no fue posible descargar esos componentes porque el repositorio de distribución de Google no resultó alcanzable desde la red utilizada. Para esos tres pasos se documenta el procedimiento completo y el criterio de comprobación correspondiente, pero se advierte expresamente que no cuentan con evidencia de ejecución propia. La sección 8, relativa a la compilación en la nube con EAS, se documenta con el mismo criterio, ya que requiere una cuenta registrada en el servicio.'));

  // ===== 2. MARCO DE REFERENCIA =====
  b.push(h1(2, 'Marco de referencia', true));
  b.push(p('Antes de describir el procedimiento conviene precisar qué se instala y por qué. La confusión más común consiste en tratar React Native como si fuera un programa único; en realidad es un conjunto de componentes que colaboran, y solo dos de ellos resultan indispensables en todos los casos.'));

  b.push(h2('2.1', 'Componentes del entorno'));
  b.push(...tabla('Componentes del entorno de desarrollo y su función.',
    [22, 46, 17, 15],
    [
      ['Componente', 'Función', 'Obligatorio', 'Tamaño aprox.'],
      ['Node.js 22 LTS\n(con npm y npx)', 'Motor de JavaScript fuera del navegador. Ejecuta las herramientas de Expo, descarga paquetes y lanza comandos.', 'Sí', '120 MB'],
      ['Expo CLI y SDK', 'Genera el proyecto, levanta el servidor de desarrollo y aporta los módulos de acceso al dispositivo. Viaja dentro del proyecto y se invoca con npx.', 'Sí', 'Incluido en el proyecto'],
      ['Expo Go', 'Aplicación para el teléfono que carga el proyecto sin compilar. Se sincroniza mediante un código QR.', 'Recomendable', '90 MB en el móvil'],
      ['Android Studio', 'Aporta el SDK de Android, el JDK, el emulador y la herramienta adb. Necesario para la compilación nativa local.', 'Solo compilación local', '9 GB'],
      ['EAS', 'Servicio de compilación remota de Expo. Produce el binario de Android y el de iOS sin requerir un equipo macOS.', 'Solo distribución', 'En la nube'],
    ]));

  b.push(p('La cadena de compilación para Android encadena esos elementos en el siguiente orden: el código en JavaScript y TypeScript se empaqueta con Metro; Gradle, apoyado en el JDK, invoca las herramientas del SDK de Android; el resultado es un archivo APK que adb instala en el dispositivo. Al trabajar con Expo Go esa cadena se omite casi por completo, porque el JavaScript viaja al teléfono y lo interpreta la aplicación acompañante. Solo el uso de código nativo propio o la necesidad de un binario distribuible obligan a recorrerla entera.'));

  b.push(h2('2.2', 'Rutas de instalación'));
  b.push(p('La guía plantea tres recorridos posibles según lo que se necesite resolver. El grupo adoptó la ruta A como base de esta práctica y dejó documentada la ruta B para la fase del emulador.'));
  b.push(...tabla('Rutas de instalación previstas en la guía.',
    [14, 22, 14, 50],
    [
      ['Ruta', 'Alcance', 'Pasos', 'Observación'],
      ['A', 'Solo Expo Go', '1, 2 y 3', 'Permite escribir y probar toda la interfaz en un teléfono real. No genera APK ni admite módulos nativos ajenos al SDK de Expo.'],
      ['B', 'Android completa', '1 a 7', 'Añade emulador, compilación local y depuración sobre una aplicación instalada. Requiere unos 12 GB de disco.'],
      ['C', 'iOS con EAS', '1, 2 y EAS', 'Compila para iOS desde Windows sin equipo macOS. Instalar el binario en un iPhone físico exige cuenta de desarrollador de Apple.'],
    ]));

  b.push(h2('2.3', 'Precisión sobre las versiones'));
  b.push(pr(['Circulan dos numeraciones de React Native que conviene no confundir. La versión estable publicada de forma independiente es la 0.87, que sería la instalada por la interfaz de línea de comandos de la comunidad. Expo SDK 57, en cambio, fija React Native 0.86 y React 19.2.3, apoyándose en una combinación ya probada. La asignatura trabaja sobre lo que instala Expo, de modo que no corresponde actualizar a la 0.87 durante el semestre: hacerlo rompería la homogeneidad del grupo y dejaría el proyecto en un estado distinto al de los compañeros.']));

  // ===== 3. METODOLOGÍA =====
  b.push(h1(3, 'Metodología', true));
  b.push(p('El procedimiento se ejecutó de forma secuencial, dando por sentado en cada paso que el anterior había superado su comprobación. Se adoptó la siguiente regla de trabajo: ningún paso se daba por concluido sin una salida de terminal que lo confirmara, y esa salida se conservó como evidencia. Las figuras que acompañan a este informe reproducen las salidas obtenidas durante la ejecución y las capturas de la aplicación en funcionamiento.'));

  b.push(h2('3.1', 'Equipo de verificación'));
  b.push(p('La guía está redactada para Windows, que es el sistema mayoritario en el aula. La verificación documentada aquí se realizó sobre una distribución GNU/Linux, coherente con el nombre del grupo, dado que las herramientas de Expo son idénticas en ambos sistemas: los comandos invocados con npx no varían. Las únicas diferencias reales aparecen en la instalación de Node.js y en la definición de variables de entorno, y en ambos casos se consignan las dos variantes.'));
  b.push(...tabla('Características del equipo empleado en la verificación.',
    [34, 66],
    [
      ['Elemento', 'Valor registrado'],
      ['Sistema operativo', 'Ubuntu 24.04.4 LTS (x86_64), núcleo 6.18'],
      ['Procesador', 'Intel Xeon a 2,10 GHz, 4 núcleos'],
      ['Memoria RAM', '15 GB'],
      ['Espacio libre en disco', '29 GB'],
      ['Node.js', 'v22.22.2 (soporte extendido)'],
      ['npm / npx', '10.9.7'],
      ['Interfaz de línea de comandos de Expo', '57.0.26'],
      ['Fecha de ejecución', '23 de septiembre de 2026'],
    ]));

  b.push(h2('3.2', 'Criterio de aceptación'));
  b.push(p('Cada paso se consideró superado cuando su comando de comprobación devolvió la salida prevista por la guía. Cuando la salida difirió, se registró la diferencia, se determinó si obedecía a una causa del entorno o a una desactualización de la guía, y se documentó en la sección 7. Las pruebas funcionales de la sección 5 se definieron con un resultado esperado explícito, de modo que su superación no dependiera de una apreciación subjetiva.'));

  // ===== 4. DESARROLLO =====
  b.push(h1(4, 'Desarrollo de la instalación', true));

  // --- Paso 1 ---
  b.push(h2('4.1', 'Paso 1. Instalación de Node.js'));
  b.push(p('Node.js es la única instalación obligatoria en todos los escenarios. Ejecuta las herramientas de Expo, descarga las dependencias mediante npm y lanza los comandos con npx. Expo SDK 57 exige como mínimo la versión 20; la asignatura estandariza la 22 de soporte extendido.'));
  b.push(p('Debe evitarse la rama denominada «Current». Las versiones impares incorporan cambios que algunas dependencias nativas todavía no acompañan, y el problema se manifiesta más tarde, durante la compilación, donde resulta mucho más difícil de atribuir.'));
  b.push(...codigo([
    '# Windows: descargar el instalador LTS desde nodejs.org y ejecutarlo',
    '# con las opciones por defecto (añade Node y npm al PATH).',
    '',
    '# Linux (Debian/Ubuntu), alternativa equivalente:',
    'curl -fsSL https://deb.nodesource.com/setup_22.x | sudo -E bash -',
    'sudo apt-get install -y nodejs',
  ], 'Instalación'));
  b.push(espacio(120));
  b.push(p('Terminada la instalación es indispensable cerrar todas las terminales abiertas, incluida la integrada del editor, ya que la variable PATH solo se actualiza en las ventanas creadas después. Omitir este detalle produce el falso negativo más frecuente de todo el procedimiento.'));
  b.push(...codigo(['node --version', 'npm --version', 'npx --version'], 'Comprobación'));
  b.push(...figura('fig_paso1_node.png', 'Salida de los tres comandos de verificación de Node.js, npm y npx.', 470));
  b.push(pr(['Los tres comandos respondieron. La versión obtenida, ', { t: 'v22.22.2', c: true }, ', pertenece a la rama de soporte extendido, por lo que el paso se dio por superado. Si el intérprete respondiera que ', { t: 'node', c: true }, ' no se reconoce como comando, la causa casi siempre es una terminal abierta antes de la instalación; de persistir tras reiniciar el equipo, correspondería reinstalar verificando que la casilla de incorporación al PATH quedara marcada.']));

  // --- Paso 2 ---
  b.push(h2('4.2', 'Paso 2. Creación del proyecto con Expo'));
  b.push(pr(['Un único comando genera el proyecto completo con React Native, Expo, TypeScript y navegación basada en archivos mediante ', { t: 'expo-router', c: true }, '. Expo no se instala por separado: nace dentro del proyecto y se invoca con npx, que usa la copia local. Por ese motivo la guía advierte que no debe instalarse el antiguo paquete global ', { t: 'expo-cli', c: true }, ', hoy descontinuado.']));
  b.push(p('La ruta del proyecto debe carecer de espacios, tildes y eñes, y quedar fuera de carpetas sincronizadas en la nube. Gradle traslada esa ruta a herramientas nativas que no la interpretan correctamente cuando contiene espacios, y los clientes de sincronización bloquean archivos mientras la compilación los escribe.'));
  b.push(...codigo([
    '# 1. Situarse en la carpeta de proyectos',
    'cd ~/proyectos                 # Windows: cd $env:USERPROFILE\\proyectos',
    '',
    '# 2. Generar el proyecto',
    'npx create-expo-app@latest eco-reporte',
    '',
    '# 3. Entrar en la carpeta creada',
    'cd eco-reporte',
  ], 'Comandos'));
  b.push(...figura('fig_paso2_create.png', 'Generación del proyecto. La plantilla por defecto instaló 607 paquetes en 44 segundos.', 520));
  b.push(pr(['La operación resolvió 607 paquetes y ocupó 583 MB en ', { t: 'node_modules', c: true }, '. La primera vez que se invoca, npx solicita confirmación para descargar el generador; basta responder afirmativamente. Conviene advertir que si la descarga se interrumpe, la carpeta resultante queda inservible: el generador no reanuda instalaciones incompletas, de modo que hay que borrarla por completo y repetir el comando.']));
  b.push(...codigo(['npx expo --version', 'grep -E \'"(expo|react|react-native|expo-router)"\' package.json'], 'Comprobación'));
  b.push(...figura('fig_paso2_version.png', 'Versiones fijadas por la plantilla: Expo 57.0.24, React Native 0.86.3 y React 19.2.3.', 600));
  b.push(p('Las versiones coinciden con las previstas por la guía para Expo SDK 57. La estructura generada, en cambio, no coincide, y esa diferencia se analiza en la sección 7.'));
  b.push(...figura('fig_estructura.png', 'Estructura de carpetas creada por la plantilla expo-template-default.', 540));
  b.push(pr(['Cada archivo situado bajo ', { t: 'src/app/', c: true }, ' se convierte automáticamente en una ruta de navegación. El archivo ', { t: '_layout.tsx', c: true }, ' actúa como contenedor y define cómo se relacionan esas rutas entre sí, mientras que ', { t: 'app.json', c: true }, ' concentra la configuración de Expo: nombre de la aplicación, iconos e identificadores.']));

  // --- Paso 3 ---
  b.push(h2('4.3', 'Paso 3. Servidor de desarrollo y Expo Go'));
  b.push(p('Este paso produce el primer resultado visible. El servidor de desarrollo publica el proyecto en la red local y muestra un código QR; la aplicación Expo Go, instalada desde la tienda correspondiente, lo lee y carga el proyecto en el teléfono sin compilar nada. El teléfono y el computador deben encontrarse en la misma red y poder comunicarse entre sí.'));
  b.push(...codigo(['npx expo start'], 'Comando'));
  b.push(...figura('fig_paso3_qr.png', 'Servidor de desarrollo en ejecución, con el código QR y el menú de teclas de Metro.', 400));
  b.push(pr(['Metro quedó escuchando y publicó la dirección ', { t: 'exp://192.168.1.14:8081', c: true }, ' junto con el código QR. La terminal permanece atenta al teclado: la tecla ', { t: 'w', c: true }, ' abre la aplicación en el navegador, ', { t: 'j', c: true }, ' lanza las herramientas de depuración, ', { t: 'r', c: true }, ' fuerza una recarga y ', { t: '?', c: true }, ' despliega el listado completo de atajos.']));
  b.push(p('El inconveniente más frecuente en el aula es que el teléfono no encuentre el computador, porque muchas redes institucionales aíslan a los clientes entre sí. La respuesta es levantar el servidor en modo túnel, que enruta la conexión a través de un servidor intermedio, o bien recurrir a una red privada o al punto de acceso del propio teléfono.'));
  b.push(...codigo(['npx expo start --tunnel'], 'Alternativa cuando la red aísla los dispositivos'));
  b.push(espacio(120));
  b.push(p('En el equipo de verificación no se disponía de un teléfono asociado, de modo que la comprobación se realizó sobre el destino web del mismo servidor, que ejecuta el proyecto mediante React Native for Web y comparte con el teléfono el empaquetador, el código y el mecanismo de recarga. El primer empaquetado resolvió 1 280 módulos en 15,3 segundos; los posteriores, ya con caché, bajaron a 5,9 segundos.'));
  b.push(...figura('fig_app_plantilla.png', 'Aplicación de ejemplo de la plantilla en ejecución, con el indicador de versión 57.0.24.', 230));

  // --- Paso 4 ---
  b.push(h2('4.4', 'Paso 4. Android Studio y el SDK'));
  b.push(p('A partir de aquí comienza la ruta B. Android Studio no se instala para programar, sino para disponer de tres elementos: el emulador, el conjunto de herramientas que produce el APK y el puente adb que comunica con el dispositivo. Constituye la descarga más voluminosa de todo el procedimiento, entre 8 y 9 GB.'));
  b.push(p('La instalación se realiza con el asistente en su modalidad estándar. En la primera apertura, el asistente descarga el SDK, una imagen de sistema y el emulador, y solicita la aceptación de las licencias. No debe cerrarse la ventana mientras los componentes se descargan. Android Studio incorpora su propio JDK 17, de modo que no es necesario instalar Java por separado.'));
  b.push(p('Concluida la instalación se abre el administrador del SDK y se verifica la presencia de los componentes listados a continuación, activando previamente la opción que muestra el detalle de cada paquete.'));
  b.push(...tabla('Componentes del SDK de Android requeridos.',
    [38, 24, 38],
    [
      ['Componente', 'Pestaña', 'Función'],
      ['Android 16 · API 36 (SDK Platform)', 'SDK Platforms', 'Nivel de API exigido por la tienda de aplicaciones desde 2026; es el objetivo de compilación.'],
      ['Android SDK Build-Tools', 'SDK Tools', 'Herramientas que ensamblan el archivo APK.'],
      ['Android SDK Platform-Tools', 'SDK Tools', 'Contiene adb, el puente de comunicación con el dispositivo.'],
      ['Android Emulator', 'SDK Tools', 'Ejecuta un dispositivo virtual sobre el computador.'],
      ['Imagen de sistema x86_64 con Google APIs', 'SDK Platforms (detalle)', 'Sistema operativo que ejecuta el emulador; debe corresponder a la API 36.'],
    ]));
  b.push(pr(['La comprobación de este paso consiste en localizar, en la parte superior del administrador del SDK, la ruta de instalación, que en Windows suele ser ', { t: 'C:\\Users\\usuario\\AppData\\Local\\Android\\Sdk', c: true }, '. Esa ruta debe copiarse, porque el paso siguiente la necesita. Si no aparece, la instalación del SDK no llegó a completarse.']));
  b.push(p('Conviene añadir a las exclusiones del antivirus tanto la carpeta de proyectos como la del SDK. El análisis en tiempo real de cada archivo generado durante la compilación multiplica los tiempos y en ocasiones interrumpe el proceso de Gradle.'));
  b.push(p('Advertencia: este paso no pudo ejecutarse en el equipo de verificación, por lo que carece de evidencia propia. El procedimiento descrito corresponde al de la guía y su criterio de comprobación queda enunciado para ser aplicado por cada integrante en su equipo.', { italics: true }));

  // --- Paso 5 ---
  b.push(h2('4.5', 'Paso 5. Variables de entorno'));
  b.push(pr(['Este es el paso que con más frecuencia se omite y el que origina buena parte de los errores de compilación. Expo y Gradle necesitan localizar el SDK y poder invocar ', { t: 'adb', c: true }, ' y el emulador desde cualquier carpeta, lo que se consigue definiendo la variable ', { t: 'ANDROID_HOME', c: true }, ' y ampliando la variable PATH.']));
  b.push(...codigo([
    '# Ruta del SDK (ajustar si difiere)',
    '$sdk = "$env:LOCALAPPDATA\\Android\\Sdk"',
    '',
    '# 1. Variable ANDROID_HOME, permanente, para el usuario actual',
    'setx ANDROID_HOME $sdk',
    '',
    '# 2. Añadir platform-tools y emulator al PATH del usuario',
    '$actual = [Environment]::GetEnvironmentVariable(\'Path\', \'User\')',
    '$nuevo  = "$actual;$sdk\\platform-tools;$sdk\\emulator"',
    'setx Path $nuevo',
  ], 'Windows (PowerShell, sin privilegios de administrador)'));
  b.push(espacio(100));
  b.push(...codigo([
    '# Añadir al final de ~/.bashrc y volver a abrir la terminal',
    'export ANDROID_HOME="$HOME/Android/Sdk"',
    'export PATH="$PATH:$ANDROID_HOME/platform-tools:$ANDROID_HOME/emulator"',
  ], 'Equivalente en GNU/Linux'));
  b.push(espacio(120));
  b.push(pr(['La instrucción ', { t: 'setx', c: true }, ' escribe la variable, pero solo surte efecto en terminales abiertas con posterioridad. Debe cerrarse la ventana actual, junto con el editor y cualquier otra terminal, antes de comprobar; de lo contrario las variables aparecerán vacías aunque estén correctamente guardadas.']));
  b.push(...codigo(['echo $env:ANDROID_HOME    # Linux: echo $ANDROID_HOME', 'adb --version'], 'Comprobación'));
  b.push(espacio(120));
  b.push(pr(['El paso se considera superado cuando la variable imprime la ruta del SDK y ', { t: 'adb --version', c: true }, ' responde con su número de versión. Si ambas condiciones se cumplen, el entorno de Android queda listo para compilar. Este paso tampoco cuenta con evidencia propia, por depender del SDK instalado en el paso anterior.']));

  // --- Paso 6 ---
  b.push(h2('4.6', 'Paso 6. Emulador y compilación de desarrollo'));
  b.push(p('Hasta este punto la aplicación se ejecuta dentro de Expo Go. Una compilación de desarrollo, en cambio, produce la aplicación propia con su código nativo incorporado: es lo que se requiere para bibliotecas ajenas al SDK de Expo y lo que más se aproxima al binario final.'));
  b.push(p('El emulador se crea desde el administrador de dispositivos de Android Studio, seleccionando un modelo de referencia y la imagen de sistema de API 36 descargada en el paso 4. También puede listarse y lanzarse desde la terminal una vez configurado el PATH, o bien pulsando la tecla correspondiente mientras el servidor de desarrollo está activo.'));
  b.push(...codigo([
    '# Listar y lanzar emuladores desde la terminal',
    'emulator -list-avds',
    'emulator -avd NOMBRE_DEL_DISPOSITIVO',
    '',
    '# Compilar e instalar la aplicación de desarrollo',
    'npx expo run:android',
  ], 'Comandos'));
  b.push(espacio(120));
  b.push(p('La primera compilación descarga las dependencias de Gradle y construye el proyecto nativo completo, lo que puede tomar entre cinco y quince minutos según el equipo. Las siguientes son considerablemente más rápidas gracias a la caché. Conviene insistir en que esa primera ejecución no debe interrumpirse.'));
  b.push(pr(['La comprobación consiste en que la aplicación se instale y se abra por sí sola en el emulador o en el teléfono conectado, y en que la terminal quede atenta a los cambios. Dos errores son característicos: ', { t: 'SDK location not found', c: true }, ' indica que el paso 5 quedó incompleto, mientras que ', { t: 'Failed to install the app', c: true }, ' suele significar que no hay ningún dispositivo escuchando, lo que se verifica con ', { t: 'adb devices', c: true }, ' antes de reintentar.']));
  b.push(p('Como los dos pasos anteriores, este quedó sin evidencia de ejecución propia: la compilación nativa exige el SDK de Android, y el emulador requiere además la imagen de sistema descargada en el paso 4.', { italics: true }));

  // --- Paso 7 ---
  b.push(h2('4.7', 'Paso 7. Diagnóstico con expo-doctor'));
  b.push(pr(['Un único comando revisa que las versiones de los paquetes instalados encajen con las que el SDK espera y que la configuración del proyecto sea coherente. Es la primera medida ante cualquier fallo de origen incierto, y su salida resulta mucho más útil que una descripción verbal del problema.']));
  b.push(...codigo(['npx expo-doctor'], 'Comando'));
  b.push(...figura('fig_paso7_doctor.png', 'Resultado del diagnóstico: 19 de 21 comprobaciones superadas.', 500));
  b.push(p('El diagnóstico ejecutó 21 comprobaciones y superó 19. Las dos restantes fallaron por la misma causa, ajena al proyecto: ambas requieren consultar servicios externos que no eran alcanzables desde la red del equipo de verificación. La primera valida el esquema de configuración contra un servicio de Expo; la segunda contrasta las dependencias con el directorio de bibliotecas de React Native. El propio mensaje lo indica al informar de una respuesta inesperada del servidor.'));
  b.push(p('La interpretación de la salida sigue tres criterios. Si todas las comprobaciones se superan, el entorno y las versiones son coherentes. Un aviso sobre versiones que no encajan indica que algún paquete quedó en una versión distinta a la del SDK, situación que se corrige indicando a Expo que ajuste las dependencias. Un error de configuración, en cambio, señala habitualmente el archivo y la línea responsables.'));
  b.push(...codigo([
    '# Ajustar las dependencias a las versiones que el SDK espera',
    'npx expo install --check',
  ], 'Corrección de versiones desalineadas'));
  b.push(espacio(140));
  b.push(pr(['Cabe señalar que este comando también requiere conexión con los servicios de Expo, por lo que no pudo ejecutarse en el equipo de verificación. La regla práctica que se desprende es instalar siempre las dependencias con ', { t: 'npx expo install', c: true }, ' en lugar de ', { t: 'npm install', c: true }, ', puesto que la primera forma selecciona la versión compatible con el SDK en uso y evita de raíz esta clase de avisos.']));

  // ===== 5. PRUEBAS =====
  b.push(h1(5, 'Pruebas funcionales', true));
  b.push(p('Con el entorno instalado se definió un conjunto de cinco pruebas para comprobar que el proyecto no solo se ejecutaba, sino que se comportaba como corresponde. Cada una se formuló con un resultado esperado explícito, verificable sin ambigüedad. Las pruebas se realizaron sobre la pantalla desarrollada en el apartado siguiente.'));

  b.push(h2('5.1', 'Desarrollo de la primera pantalla'));
  b.push(pr(['Se reemplazó el contenido de ', { t: 'src/app/index.tsx', c: true }, ' por una pantalla mínima con estado, tomada de la guía. El componente mantiene un contador de reportes y un botón que lo incrementa.']));
  b.push(...codigo([
    "import { useState } from 'react';",
    "import { View, Text, Pressable, StyleSheet } from 'react-native';",
    '',
    'export default function Home() {',
    '  const [reportes, setReportes] = useState(0);',
    '',
    '  return (',
    '    <View style={styles.container}>',
    '      <Text style={styles.title}>EcoReporte</Text>',
    '      <Text style={styles.count}>Reportes registrados: {reportes}</Text>',
    '      <Pressable style={styles.btn} onPress={() => setReportes(reportes + 1)}>',
    '        <Text style={styles.btnText}>Registrar reporte</Text>',
    '      </Pressable>',
    '    </View>',
    '  );',
    '}',
    '',
    'const styles = StyleSheet.create({',
    '  container: {',
    '    flex: 1,',
    "    alignItems: 'center',",
    "    justifyContent: 'center',",
    '    gap: 16,',
    '  },',
    "  title: { fontSize: 28, fontWeight: '700' },",
    '  count: { fontSize: 16, opacity: 0.7 },',
    '  btn: {',
    "    backgroundColor: '#61dafb',",
    '    paddingVertical: 12,',
    '    paddingHorizontal: 24,',
    '    borderRadius: 10,',
    '  },',
    "  btnText: { color: '#0e1621', fontWeight: '600' },",
    '});',
  ], 'src/app/index.tsx'));
  b.push(espacio(160));
  b.push(p('Tres diferencias respecto del desarrollo web merecen destacarse. No existen etiquetas genéricas: la caja es un componente y el texto es otro. Los estilos se declaran en objetos, sin unidades y sin cascada. Y la disposición se resuelve íntegramente con Flexbox, cuyo eje por defecto es la columna, al contrario de lo que ocurre en el navegador.'));

  b.push(h2('5.2', 'Prueba 1. Estado del componente'));
  b.push(p('La primera prueba verifica que el estado de React se actualice y que la interfaz vuelva a dibujarse en consecuencia. Se pulsó el botón cinco veces sobre la aplicación en ejecución y se comprobó el valor mostrado.'));
  b.push(...figura('fig_contador.png', 'Contador tras cinco pulsaciones consecutivas del botón.', 250));
  b.push(pr(['El contador registró las cinco pulsaciones. El valor no se guarda en el documento ni en una variable global, sino en una variable de estado creada con ', { t: 'useState', c: true }, '; cada modificación provoca que React redibuje únicamente la porción de la interfaz que depende de ella. Resultado: superada.']));

  b.push(h2('5.3', 'Prueba 2. Recarga en caliente con conservación del estado'));
  b.push(p('La segunda prueba es la más ilustrativa del conjunto. Con el contador en cinco y sin cerrar ni recargar la aplicación, se modificó el archivo fuente para cambiar el título de la pantalla, y se observó el comportamiento del mecanismo de recarga en caliente.'));
  b.push(...figuraDoble(
    'fig_contador.png', 'Antes: título original, contador en 5',
    'fig_fastrefresh.png', 'Después: título modificado, contador intacto',
    'Comprobación de la recarga en caliente. El título se actualizó sin reiniciar el estado del componente.', 235));
  b.push(pr(['El título pasó de «EcoReporte» a «EcoReporte UNIPAZ» y el contador conservó el valor 5. Este comportamiento es el que distingue a la recarga en caliente de una recarga completa: el módulo se reevalúa y el componente se vuelve a dibujar, pero su estado se preserva mientras la edición afecte únicamente al cuerpo del componente y a sus estilos. Resultado: superada.']));

  b.push(h2('5.4', 'Prueba 3. Reproducción controlada de un error'));
  b.push(pr(['La tercera prueba consistió en provocar deliberadamente el error más habitual entre quienes provienen del desarrollo web: escribir texto suelto dentro de un contenedor, sin envolverlo en un componente de texto. Se insertó la línea ', { t: 'Texto suelto fuera de Text', c: true }, ' como hijo directo del contenedor y se guardó el archivo.']));
  b.push(...figura('fig_error_consola.png', 'Diagnóstico del empaquetador, con la línea exacta señalada y la pila de llamadas.', 540));
  b.push(p('El empaquetador identificó el archivo, la línea y la posición del problema, y acompañó el diagnóstico con la pila de componentes afectados. La aplicación mostró además un aviso emergente con el mismo mensaje.'));
  b.push(...figura('fig_error_text.png', 'Aviso de error mostrado en la aplicación durante la reproducción controlada.', 240));
  b.push(p('Un matiz que conviene registrar: el mensaje obtenido no coincide literalmente con el que enuncia la guía. En el destino web, React Native for Web informa de un nodo de texto inesperado que no puede ser hijo de un contenedor, mientras que en un dispositivo la ejecución se detiene con un mensaje que exige que las cadenas se representen dentro de un componente de texto. La causa es idéntica y la corrección también; lo que varía es la redacción, y saberlo evita descartar el diagnóstico por no reconocer el texto exacto. Resultado: superada.'));

  b.push(h2('5.5', 'Prueba 4. Disposición en fila y reinicio del estado'));
  b.push(pr(['La cuarta prueba desarrolla el ejercicio propuesto al final de la guía. Se añadió una función que devuelve el contador a cero, un segundo botón que la invoca y un contenedor con ', { t: "flexDirection: 'row'", c: true }, ' que envuelve a ambos.']));
  b.push(...codigo([
    'const reiniciar = () => setReportes(0);',
    '',
    "<View style={{ flexDirection: 'row', gap: 12 }}>",
    '  <Pressable style={styles.btn} onPress={() => setReportes(reportes + 1)}>',
    '    <Text style={styles.btnText}>Registrar reporte</Text>',
    '  </Pressable>',
    '',
    '  <Pressable style={[styles.btn, styles.btnAlt]} onPress={reiniciar}>',
    '    <Text style={styles.btnText}>Reiniciar</Text>',
    '  </Pressable>',
    '</View>',
  ], 'Fragmento añadido'));
  b.push(...figuraDoble(
    'fig_ejercicio4.png', 'Tras tres pulsaciones de «Registrar reporte»',
    'fig_ejercicio4_reset.png', 'Tras pulsar «Reiniciar»',
    'Los dos botones dispuestos en fila y el reinicio del contador.', 235));
  b.push(pr(['Los botones quedaron uno al lado del otro y el reinicio devolvió el contador a cero. La disposición horizontal se explica por el contenedor que los envuelve: en React Native todo se resuelve con Flexbox y el eje principal por defecto es la columna, de modo que sin declarar ', { t: "flexDirection: 'row'", c: true }, ' los elementos se apilarían verticalmente. La propiedad ', { t: 'gap', c: true }, ' establece la separación entre ambos. El cambio se reflejó sin volver a ejecutar ningún comando. Resultado: superada.']));

  b.push(h2('5.6', 'Prueba 5. Verificación de tipos'));
  b.push(p('La última prueba comprueba que el proyecto sea consistente desde el punto de vista del sistema de tipos. La plantilla incorpora TypeScript ya configurado, de modo que basta invocar el compilador en modo de verificación, sin generación de archivos.'));
  b.push(...codigo(['npx tsc --noEmit'], 'Comando'));
  b.push(...figura('fig_tsc.png', 'El compilador de TypeScript no reportó errores en el proyecto.', 470));
  b.push(p('El compilador terminó sin producir salida, lo que en esta herramienta equivale a la ausencia de errores. Resultado: superada.'));

  b.push(h2('5.7', 'Resumen de resultados'));
  b.push(...tabla('Síntesis de las pruebas funcionales ejecutadas.',
    [8, 34, 38, 20],
    [
      ['N.º', 'Prueba', 'Resultado esperado', 'Resultado'],
      ['1', 'Estado del componente', 'El contador refleja cada pulsación', 'Superada'],
      ['2', 'Recarga en caliente', 'El título cambia y el estado se conserva', 'Superada'],
      ['3', 'Reproducción de error', 'El empaquetador señala archivo y línea', 'Superada'],
      ['4', 'Disposición en fila y reinicio', 'Botones en línea; el contador vuelve a cero', 'Superada'],
      ['5', 'Verificación de tipos', 'El compilador no reporta errores', 'Superada'],
    ]));

  // ===== 6. ERRORES =====
  b.push(h1(6, 'Errores frecuentes y su tratamiento', true));
  b.push(p('La guía recopila los fallos que aparecen con mayor frecuencia durante las primeras sesiones. Se reproducen a continuación junto con su causa y su corrección, ordenados por el texto del mensaje, que es como suelen buscarse.'));
  b.push(...tabla('Errores frecuentes, causa probable y corrección.',
    [30, 33, 37],
    [
      ['Mensaje', 'Causa', 'Corrección'],
      ['\'node\' no se reconoce como un comando', 'La terminal se abrió antes de instalar Node.js y conserva el PATH anterior.', 'Cerrar todas las terminales y el editor, y abrir una ventana nueva.'],
      ['Something went wrong. No usable data found', 'El teléfono no alcanza al computador; la red aísla a los clientes entre sí.', 'Levantar el servidor con la opción --⁠tunnel, o usar una red privada.'],
      ['EMFILE: too many open files, watch', 'El empaquetador vigila demasiados archivos.', 'Cerrar programas pesados y mover el proyecto fuera de carpetas sincronizadas.'],
      ['SDK location not found. Define ANDROID_HOME', 'El paso 5 quedó incompleto o se comprobó en una terminal anterior.', 'Definir la variable, abrir una terminal nueva y repetir el comando.'],
      ['Unable to load script. Could not connect to development server', 'La aplicación compilada no encuentra al empaquetador.', 'Mantener el servidor activo y enlazar los puertos con adb reverse tcp:8081 tcp:8081.'],
      ['Un cambio no aparece o la aplicación se comporta de forma extraña', 'La caché del empaquetador quedó desactualizada.', 'Reiniciar el servidor con la opción --⁠clear.'],
      ['Avisos de versiones tras instalar un paquete', 'Se utilizó npm install en lugar de npx expo install.', 'Ejecutar npx expo install --⁠check y usar en adelante npx expo install.'],
    ]));

  // ===== 7. DISCREPANCIAS =====
  b.push(h1(7, 'Diferencias observadas respecto de la guía'));
  b.push(p('La ejecución real puso de manifiesto tres diferencias entre lo descrito en la guía y el comportamiento actual de las herramientas. Ninguna impide completar el procedimiento, pero conviene conocerlas para no interpretarlas como fallos propios.'));
  b.push(...tabla('Diferencias detectadas entre la guía y la ejecución.',
    [24, 26, 26, 24],
    [
      ['Aspecto', 'Según la guía', 'Observado', 'Consecuencia'],
      ['Ubicación de las pantallas', 'Carpeta app/ con un grupo (tabs)', 'Carpeta src/app/, sin grupo de pestañas', 'La ruta a editar es src/app/index.tsx; el resto del procedimiento no cambia.'],
      ['Versión de la interfaz de línea de comandos', 'npx expo --version devuelve 0.24.x', 'Devuelve 57.0.26, alineada con el SDK', 'La comprobación sigue siendo válida; solo cambia la numeración esperada.'],
      ['Número de comprobaciones del diagnóstico', '15 comprobaciones', '21 comprobaciones', 'La herramienta amplió su cobertura; el criterio de lectura es el mismo.'],
    ]));
  b.push(pr(['La primera diferencia es la de mayor incidencia práctica, porque la guía indica editar ', { t: 'app/(tabs)/index.tsx', c: true }, ' y esa ruta no existe en la plantilla actual. La pantalla de inicio de la propia plantilla lo señala, al mostrar en su cuerpo la indicación de editar ', { t: 'src/app/index.tsx', c: true }, ', tal como se aprecia en la figura 6. Se sugiere corregir ese punto en la próxima revisión del material.']));

  // ===== 8. EAS =====
  b.push(h1(8, 'Compilación en la nube con EAS'));
  b.push(p('El servicio de compilación de Expo responde a la limitación que condiciona a otros entornos de desarrollo multiplataforma: la necesidad de un equipo macOS para producir binarios de iOS. EAS compila en servidores remotos y devuelve tanto el APK de Android como el binario de iOS, sin requerir ninguno de los componentes de los pasos 4 a 6.'));
  b.push(...codigo([
    '# 1. Instalar la interfaz de línea de comandos (una sola vez)',
    'npm install -g eas-cli',
    '',
    '# 2. Iniciar sesión con la cuenta de Expo',
    'eas login',
    '',
    '# 3. Generar la configuración de compilación',
    'eas build:configure',
  ], 'Preparación'));
  b.push(espacio(100));
  b.push(...codigo([
    '# APK de Android para distribuir e instalar manualmente',
    'eas build -p android --profile preview',
    '',
    '# Binario de iOS, compilado en la nube, sin equipo macOS',
    'eas build -p ios --profile preview',
  ], 'Compilación'));
  b.push(espacio(140));
  b.push(p('Cada comando envía el proyecto, lo compila en un servidor y entrega un enlace de descarga o un código QR de instalación. El plan gratuito incluye un cupo mensual de compilaciones de baja prioridad, suficiente para los hitos de la asignatura; agotado el cupo, las compilaciones esperan turno sin generar cobro.'));
  b.push(pr(['Persiste un matiz relativo a iOS. La compilación desde Windows no presenta dificultad, pero instalar el binario resultante en un iPhone físico o publicarlo en la tienda sigue requiriendo una cuenta de desarrollador de Apple de pago. Para los fines del curso basta con compilar y probar en el simulador. Conviene mencionar, por último, que los cambios que afectan únicamente al JavaScript pueden enviarse a las aplicaciones ya instaladas con ', { t: 'eas update', c: true }, ', sin recompilar ni pasar por la tienda.']));
  b.push(p('Esta sección no cuenta con evidencia de ejecución, ya que el servicio exige una cuenta registrada y conexión con los servidores de Expo.', { italics: true }));

  // ===== 9. CONCLUSIONES =====
  b.push(h1(9, 'Conclusiones', true));
  b.push(numerado('El entorno mínimo para desarrollar con React Native quedó instalado y verificado con dos componentes: Node.js en su versión de soporte extendido y el proyecto generado por Expo. Desde ese punto, y sin instalar nada más, fue posible ejecutar la aplicación y programar la interfaz completa. La percepción extendida de que React Native exige una instalación pesada corresponde en realidad a Android Studio y su SDK, que solo intervienen en la compilación nativa local.'));
  b.push(numerado('La comprobación sistemática después de cada paso resultó determinante. Varios de los fallos que la guía anticipa no son fallos de instalación sino de contexto: una terminal abierta antes de tiempo o una red que aísla los dispositivos. Verificar con un comando concreto, en lugar de suponer que el paso salió bien, permite localizar la causa en el momento en que se produce.'));
  b.push(numerado('La prueba de recarga en caliente confirmó el comportamiento que hace productivo este entorno. Que el contador conservara su valor mientras el código cambiaba no es un detalle menor: significa que puede modificarse la interfaz sin perder el estado alcanzado durante la prueba, lo que acorta de manera apreciable el ciclo de trabajo.'));
  b.push(numerado('La herramienta de diagnóstico demostró su utilidad justamente al fallar. Sus dos comprobaciones no superadas señalaron una restricción de red del equipo y no un defecto del proyecto, y lo hicieron con un mensaje suficientemente explícito para distinguir ambas situaciones. Conviene ejecutarla antes de solicitar ayuda sobre cualquier fallo de compilación.'));
  b.push(numerado('Se detectaron tres diferencias entre la guía y el comportamiento actual de las herramientas, la más relevante de ellas en la ubicación de las pantallas dentro del proyecto. Se recomienda actualizar ese punto del material, pues induce a buscar una carpeta que la plantilla vigente ya no genera.'));
  b.push(numerado('Quedan pendientes de verificación los pasos 4 a 6 y la compilación en la nube, por depender de componentes que no pudieron obtenerse en el equipo empleado. Cada integrante del grupo los completará en su propio equipo siguiendo el procedimiento aquí documentado, y sus comprobaciones se incorporarán al informe del siguiente hito.'));

  // ===== 10. REFERENCIAS =====
  b.push(h1(10, 'Referencias'));
  const ref = (t) => new Paragraph({
    spacing: { after: 140, line: 300, lineRule: 'auto' },
    indent: { left: 567, hanging: 567 },
    alignment: AlignmentType.LEFT,
    children: [new TextRun({ text: t, size: 24, font: SERIF })],
  });
  b.push(ref('Expo. (2026). Expo SDK 57 documentation. https://docs.expo.dev'));
  b.push(ref('Expo. (2026). EAS Build documentation. https://docs.expo.dev/build/introduction/'));
  b.push(ref('Google. (2026). Install Android Studio. https://developer.android.com/studio'));
  b.push(ref('Meta Platforms. (2026). React Native documentation. https://reactnative.dev'));
  b.push(ref('Node.js Foundation. (2026). Node.js 22 LTS releases. https://nodejs.org'));
  b.push(ref('Instituto Universitario de la Paz. (2026). Guía de instalación de React Native. Unidad 1, Desarrollo de Aplicaciones Móviles. Escuela de Ciencias, Ingeniería Informática.'));

  // ===== ANEXO A =====
  b.push(h1('Anexo A', 'Comandos de uso frecuente', true));
  b.push(p('Los comandos que se emplean de forma habitual durante el semestre se recogen a continuación, para consulta puntual y no para memorización.'));
  b.push(...tabla('Comandos de uso frecuente en el trabajo diario.',
    [32, 38, 30],
    [
      ['Comando', 'Función', 'Momento de uso'],
      ['npx expo start', 'Levanta el servidor de desarrollo y muestra el código QR.', 'Al comenzar cada sesión de trabajo.'],
      ['npx expo start --⁠tunnel', 'Igual que el anterior, atravesando redes que aíslan a los clientes.', 'Cuando el teléfono no encuentra el computador.'],
      ['npx expo start --⁠clear', 'Arranca limpiando la caché del empaquetador.', 'Cuando un cambio no se refleja.'],
      ['npx expo install paquete', 'Instala una dependencia en la versión compatible con el SDK.', 'Siempre, en lugar de npm install.'],
      ['npx expo run:android', 'Compila e instala la aplicación de desarrollo.', 'Cuando se requiere código nativo propio.'],
      ['npx expo-doctor', 'Revisa versiones y estado del proyecto.', 'Ante cualquier fallo de origen incierto.'],
      ['npx tsc --⁠noEmit', 'Verifica los tipos sin generar archivos.', 'Antes de entregar o al integrar cambios.'],
      ['adb devices', 'Lista los emuladores y teléfonos conectados.', 'Antes de compilar, para confirmar el destino.'],
      ['eas build -p android', 'Compila el binario en la nube.', 'Para generar el APK del hito.'],
      ['eas update', 'Envía cambios de JavaScript sin recompilar.', 'Para una corrección posterior a la entrega.'],
    ], { monoCols: [0] }));

  b.push(h1('Anexo B', 'Código final de la pantalla'));
  b.push(pr(['Versión de ', { t: 'src/app/index.tsx', c: true }, ' resultante tras incorporar el ejercicio de la sección 5.5.']));
  b.push(...codigo([
    "import { useState } from 'react';",
    "import { View, Text, Pressable, StyleSheet } from 'react-native';",
    '',
    'export default function Home() {',
    '  const [reportes, setReportes] = useState(0);',
    '',
    '  const reiniciar = () => setReportes(0);',
    '',
    '  return (',
    '    <View style={styles.container}>',
    '      <Text style={styles.title}>EcoReporte UNIPAZ</Text>',
    '      <Text style={styles.count}>Reportes registrados: {reportes}</Text>',
    '',
    "      <View style={{ flexDirection: 'row', gap: 12 }}>",
    '        <Pressable style={styles.btn} onPress={() => setReportes(reportes + 1)}>',
    '          <Text style={styles.btnText}>Registrar reporte</Text>',
    '        </Pressable>',
    '',
    '        <Pressable style={[styles.btn, styles.btnAlt]} onPress={reiniciar}>',
    '          <Text style={styles.btnText}>Reiniciar</Text>',
    '        </Pressable>',
    '      </View>',
    '    </View>',
    '  );',
    '}',
    '',
    'const styles = StyleSheet.create({',
    '  container: {',
    '    flex: 1,',
    "    alignItems: 'center',",
    "    justifyContent: 'center',",
    '    gap: 16,',
    '  },',
    "  title: { fontSize: 28, fontWeight: '700' },",
    '  count: { fontSize: 16, opacity: 0.7 },',
    '  btn: {',
    "    backgroundColor: '#61dafb',",
    '    paddingVertical: 12,',
    '    paddingHorizontal: 24,',
    '    borderRadius: 10,',
    '  },',
    "  btnAlt: { backgroundColor: '#e3e7ea' },",
    "  btnText: { color: '#0e1621', fontWeight: '600' },",
    '});',
  ], 'src/app/index.tsx'));

  return b;
}

// ---------------------------------------------------------------- DOCUMENTO
function construir(paginasToc) {
  figN = 0; tabN = 0; tocEntries.length = 0;
  const body = cuerpo();          // llena tocEntries
  const toc = contenido(paginasToc);

  return {
    doc: new Document({
      creator: 'Grupo Debian — Ingeniería Informática, UNIPAZ',
      title: 'Instalación y verificación del entorno de desarrollo para React Native con Expo SDK 57',
      description: 'Informe de práctica de la Unidad 1 — Desarrollo de Aplicaciones Móviles',
      styles: {
        default: {
          document: { run: { font: SERIF, size: 24 }, paragraph: { spacing: { line: 360, lineRule: 'auto' } } },
        },
      },
      numbering: {
        config: [
          {
            reference: 'lista-vinetas',
            levels: [{
              level: 0, format: LevelFormat.BULLET, text: '\u2022', alignment: AlignmentType.LEFT,
              style: { paragraph: { indent: { left: 567, hanging: 283 } } },
            }],
          },
          {
            reference: 'lista-numerada',
            levels: [{
              level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT,
              style: { paragraph: { indent: { left: 567, hanging: 283 } } },
            }],
          },
        ],
      },
      sections: [
        {
          properties: {
            page: {
              size: { width: 12240, height: 15840 },
              margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
            },
            titlePage: true,
          },
          footers: {
            default: new Footer({
              children: [new Paragraph({
                alignment: AlignmentType.CENTER,
                spacing: { before: 160 },
                children: [new TextRun({ children: [PageNumber.CURRENT], size: 20, font: SERIF })],
              })],
            }),
            first: new Footer({ children: [new Paragraph({ children: [] })] }),
          },
          children: [...portada(), ...toc, ...body],
        },
      ],
    }),
    toc: [...tocEntries],
  };
}

// ---------------------------------------------------------------- MAIN
(async () => {
  const modo = process.argv[2] || 'pasada1';
  let paginas = null;
  if (modo === 'pasada2') {
    paginas = JSON.parse(fs.readFileSync(path.join(__dirname, 'toc.json'), 'utf8'));
  }
  const { doc, toc } = construir(paginas);
  const buf = await Packer.toBuffer(doc);
  const salida = path.join(__dirname, modo === 'pasada2'
    ? 'Informe_Instalacion_ReactNative_GrupoDebian.docx'
    : 'borrador_sin_contenido.docx');
  fs.writeFileSync(salida, buf);
  if (modo === 'pasada1') {
    fs.writeFileSync(path.join(__dirname, 'toc_titulos.json'), JSON.stringify(toc, null, 2));
  }
  console.log(`Generado: ${salida}`);
  console.log(`Figuras: ${figN}  ·  Tablas: ${tabN}  ·  Entradas de contenido: ${toc.length}`);
})();
