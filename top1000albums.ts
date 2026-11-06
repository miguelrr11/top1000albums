// @ts-nocheck
/**
 * Script TypeScript para Excel - Automatización de listado de álbumes
 *
 * Este script:
 * 1. Busca todas las celdas que comienzan con '*' (marcador de álbumes)
 * 2. Para cada álbum, extrae las notas de las canciones siguientes
 * 3. Calcula estadísticas: media, desviación típica, notas ≥10, etc.
 * 4. Lista los álbumes ordenados por media en columnas a la derecha
 *
 * INSTRUCCIONES DE USO:
 * 1. Marca cada título de álbum con '*' al inicio (ejemplo: *TOOL - Lateralus)
 * 2. Asegúrate de que el formato sea: artista - álbum (con guion '-')
 * 3. Las canciones deben estar en filas consecutivas debajo del título
 * 4. Las notas van en la columna inmediatamente a la derecha del nombre de canción
 * 5. Los interludios son canciones sin nota (celda vacía o sin número válido)
 * 6. Opcional: en la celda vacía tras la última canción escribe la línea de info
 *       <año>, <subgéneros separados por comas>, <duración>
 *    (ej: 2001, progressive metal, art rock, 1h 18m). El script rellena Año, Subgéneros
 *    y Duración en "Tabla Albums", pone la fecha de review de hoy (si no tenía) y vacía
 *    la celda. Si falta alguna de las tres partes, no rellena nada, deja la celda y avisa.
 * 7. Copia y pega este código en Excel: Automatizar > Nuevo script
 *
 * NOTA: El comentario @ts-nocheck es solo para evitar errores en editores locales.
 *       Excel proporciona automáticamente las definiciones de ExcelScript.
 *
 * ──────────────────────────────────────────────────────────────────────────────
 * CÓMO AÑADIR UNA NUEVA COLUMNA A LA TABLA DE ÁLBUMES
 * ──────────────────────────────────────────────────────────────────────────────
 * Solo necesitas hacer DOS cambios:
 *
 * 1. Añadir el campo a la interfaz AlbumInfo (al principio de main):
 *       dateOfReview: string;
 *
 * 2. Añadir una entrada al array COLUMNS (sección "COLUMN DEFINITIONS"):
 *       {
 *         header: 'Fecha Reseña',     // Texto del encabezado
 *         property: 'dateOfReview',   // Nombre del campo en AlbumInfo
 *         persistent: true,           // true = el usuario lo rellena manualmente en Excel
 *         align: 'center',            // Alineación opcional
 *       }
 *
 * ¡Eso es todo! Headers, filas de datos, formato y persistencia son automáticos.
 * ──────────────────────────────────────────────────────────────────────────────
 */

function main(workbook: ExcelScript.Workbook) {
  const albumsSheet = workbook.getWorksheet('Albums'); // Hoja Albums: fuente de datos
  const tablaAlbumsSheet = workbook.getWorksheet('Tabla Albums');
  const tablasTopSheet = workbook.getWorksheet('Tablas TOP');
  const resumenSheet = workbook.getWorksheet('Resumen');
  const topCancionesSheet = workbook.getWorksheet('TOP Canciones');
  const mapeoGenerosSheet = workbook.getWorksheet('Mapeo Generos');
  const topGenerosSheet = workbook.getWorksheet('TOP Generos');
  const usedRange = albumsSheet.getUsedRange();

  if (!usedRange) {
    console.log("No hay datos en la hoja");
    return;
  }

  // =================== INTERFACES ===================

  // Tipo de álbum. Un álbum es un LP normal salvo que su título lleve cualquier
  // etiqueta entre corchetes ([EP], [LIVE], [SINGLE], [MIXTAPE]...), que lo marca
  // como OTRO. Los OTRO se listan en algunas tablas pero NO cuentan para
  // estadísticas, gráficos ni rankings.
  type AlbumTipo = 'LP' | 'OTRO';

  interface AlbumInfo {
    titulo: string;
    artista: string;
    album: string;
    tipo: AlbumTipo;
    media: number;
    mediana: number;
    desviacionTipica: number;
    notasMayoresIgual10: number;
    totalCanciones: number;
    notaCancionesFull: number[];  //no rellena inteludios
    notaCancionesFullFull: (number | null)[]; //incluye null para interludios
    interludios: number;
    fila: number;
    subgeneros: string;
    num105: number;
    thirdEyeScore: number;
    year: number;
    duration: string;
    durationMinutes: number;
    dateOfReview: string;
    dateOfReviewTimestamp: number;
  }

  interface ArtistaStats {
    artista: string;
    numAlbumes: number;
    media: number;
    thirdEyeScore: number;
    mediana: number;
    desviacionTipica: number;
    notasMayoresIgual10: number;
    totalCanciones: number;
    interludios: number;
    subgeneros?: string[];
    yearRange: string;
    avgDuration: string;
  }

  interface CancionInfo {
    titulo: string;
    artista: string;
    albumTitulo: string;
    genero: string;
    albumThirdEyeScore: number;
    nota: number;
  }

  // Línea de info válida encontrada al final de un álbum en la hoja Albums
  interface LineaInfo {
    album: AlbumInfo;
    fila: number;     // índices relativos a usedRange de la hoja Albums
    columna: number;
    year: number;
    subgeneros: string;
    duration: string;
  }

  /**
   * Describes a single column in the albums table.
   *
   * Fields:
   *   header            - Header text shown in the table.
   *   property          - AlbumInfo field key, or '#' for the 1-based rank number.
   *   persistent        - true = the user fills this in Excel manually;
   *                       the script reads it back before clearing so the data survives re-runs.
   *   sortProperty      - AlbumInfo key used for sorting (defaults to `property`).
   *                       Useful when the stored field differs from the sort field,
   *                       e.g. 'duration' is stored as a string but we sort by 'durationMinutes'.
   *   align             - Cell alignment: 'center' | 'left' | 'right'.
   *   bold              - Whether the column uses bold text.
   *   colorFn           - Returns a background color hex string given the cell's numeric value.
   *   artistHeader      - Override the header text in the artist summary table.
   *   artistValue       - How to compute the cell value in the artist summary table.
   *                       Defaults to stats[property] if not provided.
   *   artistSortProperty - ArtistaStats key used to sort the artist table (defaults to `property`).
   *   parseValue        - How to parse the raw Excel cell value when reading back persistent data.
   *                       Return null to skip storing the value.
   *   postAssign        - Called on the album after its persistent value is set.
   *                       Use this to update derived fields (e.g., compute durationMinutes from duration).
   */
  interface ColumnDef {
    header: string;
    numberFormat?: string;
    property: keyof AlbumInfo | '#';
    persistent: boolean;
    sortProperty?: keyof AlbumInfo;
    align?: 'center' | 'left' | 'right';
    artistAlign?: 'center' | 'left' | 'right';
    bold?: boolean;
    colorFn?: (value: number) => string;
    artistHeader?: string;
    artistValue?: (stats: ArtistaStats, index: number) => string | number;
    artistSortProperty?: keyof ArtistaStats;
    parseValue?: (raw: string | number | boolean) => string | number | null;
    postAssign?: (album: AlbumInfo) => void;
  }

  // =================== HELPER FUNCTIONS ===================

  function getColorForScore(score: number): string {
    const lerp = (start: number, end: number, factor: number) =>
      Math.round(start + (end - start) * factor);

    const colorRojo = [255, 73, 77];
    const colorAmarillo = [255, 245, 67];
    const colorAzul = [0, 176, 240];

    let r: number, g: number, b: number;

    if (score <= 5) {
      [r, g, b] = colorRojo;
    } else if (score <= 7) {
      const f = (score - 5) / 2;
      r = lerp(colorRojo[0], colorAmarillo[0], f);
      g = lerp(colorRojo[1], colorAmarillo[1], f);
      b = lerp(colorRojo[2], colorAmarillo[2], f);
    } else if (score <= 10) {
      const f = (score - 7) / 3;
      r = lerp(colorAmarillo[0], colorAzul[0], f);
      g = lerp(colorAmarillo[1], colorAzul[1], f);
      b = lerp(colorAmarillo[2], colorAzul[2], f);
    } else {
      [r, g, b] = colorAzul;
    }

    const toHex = (n: number) => n.toString(16).padStart(2, '0');
    return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
  }

  function getRankingColor(rank: number): string {
    if (rank === 1) return '#FFD700';
    if (rank === 2) return '#C0C0C0';
    if (rank === 3) return '#CD7F32';
    return '#E8E8E8';
  }

  function parseDurationToMinutes(dur: string): number {
    const hMatch = dur.match(/(\d+)h/);
    const mMatch = dur.match(/(\d+)m/);
    return (hMatch ? parseInt(hMatch[1]) : 0) * 60 + (mMatch ? parseInt(mMatch[1]) : 0);
  }

  function getAlignmentEnum(align: string) {
    if (align === 'center') return ExcelScript.HorizontalAlignment.center;
    if (align === 'right') return ExcelScript.HorizontalAlignment.right;
    return ExcelScript.HorizontalAlignment.left;
  }

  // Coeficiente de correlación de Pearson (−1 negativa · 0 nula · +1 positiva).
  // Lo usan tanto la hoja "Resumen" como el gráfico de correlaciones.
  function pearsonCorr(xs: number[], ys: number[]): number {
    const nn = xs.length;
    if (nn < 3) return 0;
    const mx = xs.reduce((s, v) => s + v, 0) / nn;
    const my = ys.reduce((s, v) => s + v, 0) / nn;
    const num = xs.reduce((s, v, i) => s + (v - mx) * (ys[i] - my), 0);
    const dx = Math.sqrt(xs.reduce((s, v) => s + Math.pow(v - mx, 2), 0));
    const dy = Math.sqrt(ys.reduce((s, v) => s + Math.pow(v - my, 2), 0));
    if (dx === 0 || dy === 0) return 0;
    return Math.round((num / (dx * dy)) * 1000) / 1000;
  }

  // =================== TIPO DE ÁLBUM ===================
  //
  // Cualquier texto entre corchetes en el nombre del álbum lo marca como OTRO
  // (no hace falta registrar etiquetas: [EP], [LIVE], [LO QUE SEA]...).
  //   - detectarTipo(): deduce el tipo a partir del nombre del álbum.
  //   - contabiliza():  true solo para LP → decide qué álbumes entran en
  //                     estadísticas, gráficos y rankings. Los OTRO se
  //                     listan pero no se computan.

  const RE_ETIQUETA_TIPO = /\[[^\]]+\]/;

  function detectarTipo(album: string): AlbumTipo {
    return RE_ETIQUETA_TIPO.test(album) ? 'OTRO' : 'LP';
  }

  // ¿Este álbum cuenta para estadísticas, gráficos y rankings? Solo los LP.
  function contabiliza(album: AlbumInfo): boolean {
    return album.tipo === 'LP';
  }

  // Etiqueta de tipo de un álbum OTRO, normalizada ("[ep]" → "[EP]"). '' si es LP.
  function etiquetaTipo(album: AlbumInfo): string {
    const m = album.album.match(RE_ETIQUETA_TIPO);
    return m ? m[0].toUpperCase() : '';
  }

  // =================== COLUMN DEFINITIONS ===================
  //
  // This is the ONLY place you need to touch to add a new column.
  // See the file header comment for step-by-step instructions.

  const COLUMNS: ColumnDef[] = [
    {
      header: '#',
      property: '#',
      persistent: false,
      align: 'center',
      bold: true,
    },
    {
      header: 'Artista',
      property: 'artista',
      persistent: false,
    },
    {
      header: 'Álbum',
      property: 'album',
      persistent: false,
      artistHeader: 'Álbumes',
      artistAlign: 'center',
      artistValue: (stats) => stats.numAlbumes,
      artistSortProperty: 'numAlbumes',
    },
    {
      header: 'Media',
      property: 'media',
      persistent: false,
      align: 'center',
    },
    {
      header: '3rd EYE SCORE',
      property: 'thirdEyeScore',
      persistent: false,
      align: 'center',
      bold: true,
      colorFn: (v) => getColorForScore(v),
    },
    {
      header: 'Mediana',
      property: 'mediana',
      persistent: false,
      align: 'center',
    },
    {
      header: 'Desv. Típica',
      property: 'desviacionTipica',
      persistent: false,
      align: 'center',
    },
    {
      header: 'Notas ≥10',
      property: 'notasMayoresIgual10',
      persistent: false,
      align: 'center',
    },
    {
      header: 'Total Canciones',
      property: 'totalCanciones',
      persistent: false,
      align: 'center',
    },
    {
      header: 'Interludios',
      property: 'interludios',
      persistent: false,
      align: 'center',
    },
    {
      header: 'Subgéneros',
      property: 'subgeneros',
      persistent: true,
      artistHeader: 'Subgéneros',
      artistValue: (stats) => stats.subgeneros ? stats.subgeneros.join(', ') : '',
    },
    {
      header: 'Año',
      property: 'year',
      persistent: true,
      align: 'center',
      parseValue: (raw) => {
        const n = typeof raw === 'number' ? raw : parseInt((raw?.toString() || ''));
        return (!isNaN(n) && n > 1900 && n < 2100) ? n : null;
      },
      artistValue: (stats) => stats.yearRange,
      artistSortProperty: 'yearRange',
    },
    {
      header: 'Duración',
      property: 'duration',
      persistent: true,
      align: 'center',
      sortProperty: 'durationMinutes',
      parseValue: (raw) => {
        const s: string = raw.toString().trim() || '';
        return (s && s !== '0') ? s : null;
      },
      postAssign: (album) => {
        album.durationMinutes = album.duration ? parseDurationToMinutes(album.duration) : 0;
      },
      artistValue: (stats) => stats.avgDuration,
      artistSortProperty: 'avgDuration',
    },
    {
      header: 'Fecha de review',
      numberFormat: '@',
      property: 'dateOfReview',
      persistent: true,
      align: 'center',
      sortProperty: 'dateOfReviewTimestamp',
      parseValue: (raw) => {
        if (typeof raw === 'number' && raw > 0) {
          const serial = Math.floor(raw);
          const date = new Date((serial - 25569) * 86400000);
          const d = date.getUTCDate().toString().padStart(2, '0');
          const mo = (date.getUTCMonth() + 1).toString().padStart(2, '0');
          const y = date.getUTCFullYear().toString();
          return `${d}/${mo}/${y}`;
        }

        const s = raw.toString().trim();
        if (!s) return null;

        // Normalizar string a DD/MM/YYYY
        // Excel suele mandar M/D/YYYY o D/M/YYYY sin ceros — reconstruimos con padding
        const parts = s.split('/');
        if (parts.length === 3) {
          const [p0, p1, p2] = parts.map(p => p.trim());
          const d = p0.padStart(2, '0');   // día
          const mo = p1.padStart(2, '0');  // mes
          const y = p2.length === 2 ? `20${p2}` : p2; // "26" → "2026"
          return `${d}/${mo}/${y}`;
        }

        return s;
      },
      postAssign: (album) => {
        if (album.dateOfReview) {
          const parts = album.dateOfReview.split('/');
          if (parts.length === 3) {
            album.dateOfReviewTimestamp = Date.UTC(
              parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0])
            );
          }
        }
      },
      artistValue: (stats) => '-', // No tiene sentido mostrar esta columna en el resumen de artistas
    }
  ];

  // =================== DERIVED CONFIGURATION ===================

  // Base headers array (without sort asterisk) — derived from COLUMNS
  const headersBase: string[] = COLUMNS.map(col => col.header);

  // Maps header text → AlbumInfo sort property, for detecting which column has the * sort marker
  const headerToProperty: { [key: string]: keyof AlbumInfo } = {};
  for (const col of COLUMNS) {
    if (col.property === '#') continue;
    const sortProp = (col.sortProperty ?? col.property) as keyof AlbumInfo;
    headerToProperty[col.header] = sortProp;
    if (col.artistHeader) headerToProperty[col.artistHeader] = sortProp;
  }

  // =================== LÍNEA DE INFO (hoja Albums) ===================
  //
  // La celda que cierra un álbum (antes siempre vacía) puede llevar:
  //     <año>, <subgéneros separados por comas>, <duración>
  // p. ej. "1972, progressive rock, art rock, 1h 2m".
  //
  // pareceLineaInfo() decide si la celda ES la línea de info (y no una canción);
  // parseLineaInfo() decide si está COMPLETA. Una línea que lo parece pero está
  // incompleta no cuenta como canción, no se aplica y se queda en su celda.

  const RE_DURACION = /^\d+h(\s*\d+m)?$|^\d+m$/;

  // ¿Esta celda cierra el álbum? (vacía o título del siguiente álbum)
  function esFinDeBloque(valor: string | number | boolean): boolean {
    return !valor || (typeof valor === 'string' && valor.startsWith('*'));
  }

  // Tiene comas y empieza por un año o acaba en una duración. Así un título de
  // canción con comas ("Goodbye, Farewell") no se confunde con la línea de info.
  function pareceLineaInfo(texto: string): boolean {
    if (!texto.includes(',')) return false;
    const partes = texto.split(',').map(p => p.trim());
    return /^\d{4}$/.test(partes[0]) || RE_DURACION.test(partes[partes.length - 1]);
  }

  // Devuelve null si falta alguna de las tres partes. Subgéneros en minúsculas.
  function parseLineaInfo(texto: string): { year: number; subgeneros: string; duration: string } | null {
    const partes = texto.split(',').map(p => p.trim()).filter(p => p);
    if (partes.length < 3) return null;

    const year = parseInt(partes[0]);
    const duration = partes[partes.length - 1];
    if (!/^\d{4}$/.test(partes[0]) || year <= 1900 || year >= 2100) return null;
    if (!RE_DURACION.test(duration)) return null;

    const subgeneros = partes.slice(1, -1).map(g => g.toLowerCase()).join(', ');
    return { year, subgeneros, duration };
  }

  // =================== SCAN SPREADSHEET FOR ALBUMS ===================

  const artistasMap: { [artista: string]: AlbumInfo[] } = {};
  const albums: AlbumInfo[] = [];
  const todasLasNotas: number[] = [];
  const cancionesConNota: CancionInfo[] = [];
  const lineasInfo: LineaInfo[] = [];
  const values = usedRange.getValues();
  const numRows = values.length;
  const numCols = values[0].length;

  for (let row = 0; row < numRows; row++) {
    for (let col = 0; col < numCols; col++) {
      const cellValue = values[row][col];

      if (typeof cellValue === 'string' && cellValue.startsWith('*')) {
        const tituloCompleto = cellValue.substring(1).trim();

        const primerGuionIndex = tituloCompleto.indexOf('-');
        let artista = tituloCompleto;
        let album = '';

        if (primerGuionIndex !== -1) {
          artista = tituloCompleto.substring(0, primerGuionIndex).trim();
          album = tituloCompleto.substring(primerGuionIndex + 1).trim();
        }

        const notas: number[] = [];
        const notasFull: (number | null)[] = [];
        let totalCanciones = 0;
        let interludios = 0;
        let currentRow = row + 1;
        let filaLineaInfo = -1;

        while (currentRow < numRows) {
          const cancionNombre = values[currentRow][col];
          const notaValue = values[currentRow][col + 1];

          if (esFinDeBloque(cancionNombre)) {
            break;
          }

          // Última celda del bloque, sin nota y con forma de línea de info → cierra el álbum
          const esUltimaCelda = currentRow + 1 >= numRows || esFinDeBloque(values[currentRow + 1][col]);
          if (esUltimaCelda && typeof notaValue !== 'number' &&
            typeof cancionNombre === 'string' && pareceLineaInfo(cancionNombre)) {
            filaLineaInfo = currentRow;
            break;
          }

          totalCanciones++;

          notasFull.push(typeof notaValue === 'number' ? notaValue : null);

          if (typeof notaValue === 'number' && notaValue >= 0 && notaValue <= 10.5) {
            notas.push(notaValue);
            todasLasNotas.push(notaValue);
            cancionesConNota.push({
              titulo: cancionNombre.toString(),
              artista,
              albumTitulo: album,
              genero: '',
              albumThirdEyeScore: 0,
              nota: notaValue,
            });
          } else {
            interludios++;
          }

          currentRow++;
        }

        if (notas.length > 0) {
          const media = notas.reduce((sum, nota) => sum + nota, 0) / notas.length;

          const notasOrdenadas = [...notas].sort((a, b) => a - b);
          const mitad = Math.floor(notasOrdenadas.length / 2);
          const mediana = notasOrdenadas.length % 2 === 0
            ? (notasOrdenadas[mitad - 1] + notasOrdenadas[mitad]) / 2
            : notasOrdenadas[mitad];

          const varianza = notas.reduce((sum, nota) => sum + Math.pow(nota - media, 2), 0) / notas.length;
          const desviacionTipica = Math.sqrt(varianza);

          const notasMayoresIgual10 = notas.filter(nota => nota >= 10).length;
          const num105 = notas.filter(nota => nota === 10.5).length;

          const thirdEyeScoreRaw =
            media -
            (desviacionTipica * 0.125) +
            ((mediana - media) * 0.2) +
            (num105 * 0.15) +
            ((notasMayoresIgual10 / totalCanciones) * 0.2);

          const thirdEyeScore = Math.round(thirdEyeScoreRaw * 100) / 100;

          const albumInfo: AlbumInfo = {
            titulo: tituloCompleto,
            artista,
            album,
            tipo: detectarTipo(album),
            media: Math.round(media * 100) / 100,
            mediana: Math.round(mediana * 100) / 100,
            desviacionTipica: Math.round(desviacionTipica * 100) / 100,
            notasMayoresIgual10,
            totalCanciones,
            notaCancionesFull: notas,
            notaCancionesFullFull: notasFull,
            interludios,
            fila: row + 1,
            subgeneros: '',
            num105,
            thirdEyeScore,
            year: 0,
            duration: '',
            durationMinutes: 0,
            dateOfReview: '',
            dateOfReviewTimestamp: 0,
          };
          albums.push(albumInfo);

          if (filaLineaInfo !== -1) {
            const texto = values[filaLineaInfo][col] as string;
            const info = parseLineaInfo(texto);
            if (info) {
              lineasInfo.push({ album: albumInfo, fila: filaLineaInfo, columna: col, ...info });
            } else {
              console.log(`AVISO: línea de info incompleta en "${tituloCompleto}" → "${texto}". ` +
                `Formato: <año>, <subgéneros>, <duración> (ej: 1972, art rock, 1h 2m). No se ha aplicado.`);
            }
          }
        }
      }
    }
  }

  // =================== TABLE LAYOUT CONSTANTS ===================

  const columnaRanking = 0; // Column A — the '#' column
  const columnaInicio = 1;  // Column B — data columns start here
  const startRow = 0;

  // =================== PRE-CLEAR: READ HEADERS & PERSISTENT DATA ===================
  // We read headers and user-entered data BEFORE clearing the area, so the values survive re-runs.

  // Lee cabeceras de "Tabla Albums" (fila 1 = cabeceras, tras el título en fila 0)
  const headerRowRange = tablaAlbumsSheet.getRangeByIndexes(1, 0, 1, headersBase.length);
  const currentHeaders = headerRowRange.getValues()[0];

  // Lee cabeceras de artistas desde "Tablas TOP" (fila 1 = cabeceras de RESUMEN ARTISTAS)
  const artistasHeaderRowRangePreClear = tablasTopSheet.getRangeByIndexes(1, 0, 1, headersBase.length);
  const currentArtistasHeaders = artistasHeaderRowRangePreClear.getValues()[0];

  // Build a lookup: clean header text → column index in the current table
  const currentHeaderIndex: { [header: string]: number } = {};
  for (let i = 0; i < currentHeaders.length; i++) {
    const h = currentHeaders[i]?.toString().replace(/\*/g, '').trim();
    if (h) currentHeaderIndex[h] = i;
  }

  const artistaColIdx = currentHeaderIndex['Artista'] ?? -1;
  const albumColIdx = currentHeaderIndex['Álbum'] ?? -1;

  // One store per persistent column: { albumKey → value }
  const persistentData: { [colHeader: string]: { [albumKey: string]: string | number } } = {};
  for (const col of COLUMNS) {
    if (col.persistent) persistentData[col.header] = {};
  }

  if (artistaColIdx !== -1 && albumColIdx !== -1) {
    const dataReadRange = tablaAlbumsSheet.getRangeByIndexes(2, 0, 1000, currentHeaders.length);
    const dataReadValues = dataReadRange.getValues();

    for (let i = 0; i < dataReadValues.length; i++) {
      const art = dataReadValues[i][artistaColIdx]?.toString().trim();
      const alb = dataReadValues[i][albumColIdx]?.toString().trim();

      if (!art && !alb) break;
      if (!art || !alb) continue;

      const key = `${art}|${alb}`;

      for (const col of COLUMNS) {
        if (!col.persistent) continue;
        const colIdx = currentHeaderIndex[col.header];
        if (colIdx === undefined) continue;

        const raw = dataReadValues[i][colIdx];
        const parsed = col.parseValue ? col.parseValue(raw) : (raw?.toString().trim() || null);

        if (parsed !== null && parsed !== undefined && parsed !== '') {
          persistentData[col.header][key] = parsed;
        }
      }
    }

    const summary = COLUMNS
      .filter(c => c.persistent)
      .map(c => `${c.header}: ${Object.keys(persistentData[c.header]).length}`)
      .join(', ');
    console.log(`Datos persistentes leídos → ${summary}`);
  } else {
    console.log(`AVISO: No se pudieron leer datos persistentes (artistaColIdx=${artistaColIdx}, albumColIdx=${albumColIdx}). ¿Es la primera ejecución?`);
  }

  // Assign persistent values to album objects, then run postAssign hooks
  for (const album of albums) {
    const key = `${album.artista}|${album.album}`;
    for (const col of COLUMNS) {
      if (!col.persistent) continue;
      const val = persistentData[col.header][key];
      if (val !== undefined) {
        Object.assign(album, { [col.property as string]: val });
        if (col.postAssign) col.postAssign(album);
      }
    }
  }

  // =================== APLICA LÍNEAS DE INFO ===================
  // Después de los datos persistentes, para sobrescribir Año, Subgéneros y Duración.
  // La fecha de review (hoy, DD/MM/YYYY) solo se pone si el álbum aún no tenía una.

  const hoy = new Date();
  const fechaHoy = `${hoy.getDate().toString().padStart(2, '0')}/${(hoy.getMonth() + 1).toString().padStart(2, '0')}/${hoy.getFullYear()}`;

  for (const info of lineasInfo) {
    const album = info.album;
    album.year = info.year;
    album.subgeneros = info.subgeneros;
    album.duration = info.duration;
    const fechaNueva = !album.dateOfReview;
    if (fechaNueva) album.dateOfReview = fechaHoy;
    for (const col of COLUMNS) {
      if (col.postAssign) col.postAssign(album);
    }
    console.log(`Línea de info aplicada → ${album.titulo}: ${info.year} · ${info.subgeneros} · ${info.duration}` +
      (fechaNueva ? ` · review ${fechaHoy}` : ` · review ya tenía fecha (${album.dateOfReview})`));
  }

  // Enriquecer canciones con género y thirdEyeScore del álbum (disponibles tras asignar persistentes)
  const albumPorClave: { [key: string]: AlbumInfo } = {};
  for (const album of albums) albumPorClave[`${album.artista}|${album.album}`] = album;
  for (const cancion of cancionesConNota) {
    const matchingAlbum = albumPorClave[`${cancion.artista}|${cancion.albumTitulo}`];
    if (matchingAlbum) {
      cancion.genero = matchingAlbum.subgeneros;
      cancion.albumThirdEyeScore = matchingAlbum.thirdEyeScore;
    }
  }

  // =================== LEE AJUSTES DE "TOP Canciones" (antes de limpiar) ===================
  // Bloque de ajustes en columnas G:H (fila 1 en adelante) de "TOP Canciones".
  // El usuario los edita a mano; el script los lee aquí para que sobrevivan al clear().

  const AJUSTES_COL = 6; // columna G

  let ajustesTotalCanciones = 100;
  let ajustesPorAlbum = 0; // 0 = sin límite
  let ajustesPorArtista = 0; // 0 = sin límite
  let ajustesRandomizar = true;
  let ajustesIncluirGeneros = ''; // lista separada por comas; MAYÚSCULAS = género padre, minúsculas = subgénero
  let ajustesExcluirSubgeneros = ''; // misma convención que arriba

  {
    const ajustesValues = topCancionesSheet.getRangeByIndexes(1, AJUSTES_COL, 6, 2).getValues();

    const parseIntPositivo = (raw: string | number | boolean, def: number): number => {
      const n = typeof raw === 'number' ? raw : parseInt((raw?.toString() || '').trim());
      return (!isNaN(n) && n > 0) ? n : def;
    };

    ajustesTotalCanciones = parseIntPositivo(ajustesValues[0][1], 100);
    ajustesPorAlbum = parseIntPositivo(ajustesValues[1][1], 0);
    ajustesPorArtista = parseIntPositivo(ajustesValues[2][1], 0);

    const rawRandomizar = ajustesValues[3][1]?.toString().trim().toUpperCase();
    ajustesRandomizar = rawRandomizar !== 'NO'; // por defecto SI, salvo que ponga explícitamente NO

    ajustesIncluirGeneros = ajustesValues[4][1]?.toString().trim() || '';
    ajustesExcluirSubgeneros = ajustesValues[5][1]?.toString().trim() || '';
  }

  // =================== CLEAR TABLE AREA ===================

  tablaAlbumsSheet.getUsedRange()?.clear(ExcelScript.ClearApplyTo.all);
  tablasTopSheet.getUsedRange()?.clear(ExcelScript.ClearApplyTo.all);
  resumenSheet.getUsedRange()?.clear(ExcelScript.ClearApplyTo.all);
  topCancionesSheet.getUsedRange()?.clear(ExcelScript.ClearApplyTo.all);
  topGenerosSheet?.getUsedRange()?.clear(ExcelScript.ClearApplyTo.all);
  // NOTA: "Mapeo Generos" NO se limpia: contiene el mapeo subgénero→padre que rellenas a mano.

  // =================== SORT DETECTION — MAIN ALBUMS TABLE ===================
  // Whichever header has a '*' suffix in the existing table becomes the sort column.
  // If none (or more than one), defaults to '3rd EYE SCORE'.

  let sortBy: keyof AlbumInfo = 'thirdEyeScore';
  let headerWithAsterisk: string | null = null;
  let asteriskCount = 0;

  for (let i = 0; i < currentHeaders.length; i++) {
    const headerValue = currentHeaders[i]?.toString().trim();
    if (headerValue && headerValue.includes('*')) {
      asteriskCount++;
      const cleanHeader = headerValue.replace(/\*/g, '').trim();
      if (headerToProperty[cleanHeader]) {
        headerWithAsterisk = cleanHeader;
        sortBy = headerToProperty[cleanHeader];
      }
    }
  }

  if (asteriskCount !== 1) {
    sortBy = 'thirdEyeScore';
    headerWithAsterisk = '3rd EYE SCORE';
  }

  console.log(`Ordenando tabla principal por: ${sortBy} (header con asterisco: "${headerWithAsterisk}")`);

  const headers = headersBase.map(h => h === headerWithAsterisk ? `${h} *` : h);

  // Copia para la tabla principal: NO mutamos `albums`. Si se ordenara in-place,
  // el orden elegido aquí (vía el asterisco) se filtraría a los TOP/rankings de
  // más abajo, que usan Array.sort (estable) sobre `albums` y pueden tener empates
  // de thirdEyeScore — el orden de esos empates dependería entonces de este sort.
  const albumsOrdenados: AlbumInfo[] = albums.slice().sort((a, b) => {
    const valueA = a[sortBy];
    const valueB = b[sortBy];
    if (typeof valueA === 'number' && typeof valueB === 'number') return valueB - valueA;
    if (typeof valueA === 'string' && typeof valueB === 'string') {
      const cmp = valueA.localeCompare(valueB);
      return cmp !== 0 ? cmp : b.media - a.media;
    }
    return 0;
  });

  // =================== WRITE MAIN ALBUMS TABLE ===================

  // Title
  const mainTituloRange = tablaAlbumsSheet.getRangeByIndexes(startRow, columnaRanking, 1, headers.length);
  mainTituloRange.merge();
  tablaAlbumsSheet.getCell(startRow, columnaRanking).setValue('ÁLBUMES');
  mainTituloRange.getFormat().getFont().setBold(true);
  mainTituloRange.getFormat().getFont().setSize(13);
  mainTituloRange.getFormat().getFill().setColor('#1A252F');
  mainTituloRange.getFormat().getFont().setColor('#FFFFFF');
  mainTituloRange.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

  // Headers
  const headerRange = tablaAlbumsSheet.getRangeByIndexes(startRow + 1, columnaRanking, 1, headers.length);
  headerRange.setValues([headers]);
  headerRange.getFormat().getFont().setBold(true);
  headerRange.getFormat().getFill().setColor('#2C3E50');
  headerRange.getFormat().getFont().setColor('#FFFFFF');
  headerRange.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

  // Data rows — built from COLUMNS, no hardcoded field list
  const dataRows: (string | number)[][] = albumsOrdenados.map((album, index) =>
    COLUMNS.map(col => {
      if (col.property === '#') return index + 1;
      const val = album[col.property as keyof AlbumInfo];
      // Treat 0 as empty for persistent columns (e.g. year=0 means "not set")
      if (val === null || val === undefined || val === '' || (col.persistent && val === 0)) return '';
      return val as string | number;
    })
  );

  if (dataRows.length > 0) {
    for (let colIdx = 0; colIdx < COLUMNS.length; colIdx++) {
      const col = COLUMNS[colIdx];
      const colRange = tablaAlbumsSheet.getRangeByIndexes(startRow + 2, columnaRanking + colIdx, dataRows.length, 1);
      if (col.numberFormat) colRange.setNumberFormatLocal(col.numberFormat);
    }

    tablaAlbumsSheet.getRangeByIndexes(startRow + 2, columnaRanking, dataRows.length, headers.length)
      .setValues(dataRows);

    // Column formats derived from COLUMNS
    for (let colIdx = 0; colIdx < COLUMNS.length; colIdx++) {
      const col = COLUMNS[colIdx];
      const colRange = tablaAlbumsSheet.getRangeByIndexes(startRow + 2, columnaRanking + colIdx, dataRows.length, 1);
      if (col.bold) colRange.getFormat().getFont().setBold(true);
      if (col.colorFn) colRange.getFormat().getFont().setColor('#000000');
      if (col.align) colRange.getFormat().setHorizontalAlignment(getAlignmentEnum(col.align));
      if (col.artistAlign) colRange.getFormat().setHorizontalAlignment(getAlignmentEnum(col.artistAlign));
      if (col.numberFormat) colRange.setNumberFormatLocal(col.numberFormat);
    }

    // Alternating row background (skip the # column)
    for (let i = 0; i < albumsOrdenados.length; i++) {
      tablaAlbumsSheet.getRangeByIndexes(startRow + 2 + i, columnaInicio, 1, headers.length - 1)
        .getFormat().getFill().setColor(i % 2 === 0 ? '#F5F5F5' : '#FFFFFF');
    }

    // Per-cell colors: ranking medals and colorFn columns
    for (let i = 0; i < albumsOrdenados.length; i++) {
      const row = startRow + 2 + i;

      // # column: gold / silver / bronze / grey
      tablaAlbumsSheet.getCell(row, columnaRanking).getFormat().getFill().setColor(getRankingColor(i + 1));

      // Gradient columns (e.g. 3rd EYE SCORE)
      for (let colIdx = 0; colIdx < COLUMNS.length; colIdx++) {
        const col = COLUMNS[colIdx];
        if (col.colorFn) {
          const val = albumsOrdenados[i][col.property as keyof AlbumInfo] as number;
          tablaAlbumsSheet.getCell(row, columnaRanking + colIdx).getFormat().getFill().setColor(col.colorFn(val));
        }
      }
    }
  }

  tablaAlbumsSheet.getRangeByIndexes(startRow, columnaRanking, albumsOrdenados.length + 2, headers.length + 1)
    .getFormat().autofitColumns();

  console.log(`Procesados ${albums.length} álbumes y ordenados por ${sortBy}.`);

  // =================== BUILD ARTIST STATS ===================

  for (const album of albums) {
    if (!artistasMap[album.artista]) artistasMap[album.artista] = [];
    artistasMap[album.artista].push(album);
  }

  const artistasRepetidos = Object.keys(artistasMap).filter(a => artistasMap[a].length > 1);
  let artistasStats: ArtistaStats[] = [];

  if (artistasRepetidos.length > 0) {
    artistasStats = artistasRepetidos.map(artista => {
      const albumesArtista = artistasMap[artista];
      const numAlbumes = albumesArtista.length;
      const avgThirdEye = albumesArtista.reduce((sum, a) => sum + a.thirdEyeScore, 0) / numAlbumes;

      const anosConDato = albumesArtista.filter(a => a.year > 0).map(a => a.year);
      let yearRange = '';
      if (anosConDato.length > 0) {
        const anoMin = Math.min(...anosConDato);
        const anoMax = Math.max(...anosConDato);
        yearRange = anoMin === anoMax ? `${anoMin}` : `${anoMin} - ${anoMax}`;
      }

      const albumsConDurArtista = albumesArtista.filter(a => a.durationMinutes > 0);
      let avgDuration = '';
      if (albumsConDurArtista.length > 0) {
        const avgMin = Math.round(albumsConDurArtista.reduce((s, a) => s + a.durationMinutes, 0) / albumsConDurArtista.length);
        const h = Math.floor(avgMin / 60);
        const m = avgMin % 60;
        avgDuration = h > 0 ? `${h}h ${m}m` : `${m}m`;
      }

      return {
        artista,
        numAlbumes,
        media: Math.round((albumesArtista.reduce((sum, a) => sum + a.media, 0) / numAlbumes) * 100) / 100,
        mediana: Math.round((albumesArtista.reduce((sum, a) => sum + a.mediana, 0) / numAlbumes) * 100) / 100,
        desviacionTipica: Math.round((albumesArtista.reduce((sum, a) => sum + a.desviacionTipica, 0) / numAlbumes) * 100) / 100,
        notasMayoresIgual10: albumesArtista.reduce((sum, a) => sum + a.notasMayoresIgual10, 0),
        totalCanciones: albumesArtista.reduce((sum, a) => sum + a.totalCanciones, 0),
        interludios: albumesArtista.reduce((sum, a) => sum + a.interludios, 0),
        thirdEyeScore: Math.round(avgThirdEye * 100) / 100,
        yearRange,
        avgDuration,
      };
    });

    // Compute unique subgenres per artist
    for (const artistaStat of artistasStats) {
      const allSubgenres: string[] = artistasMap[artistaStat.artista]
        .flatMap(a => a.subgeneros.split(',').map(g => g.trim()));
      artistaStat.subgeneros = Array.from(new Set(allSubgenres.filter(g => g)));
    }

    // =================== SORT DETECTION — ARTIST TABLE ===================

    const artistasStartRow = 0; // Empieza en la primera fila de "Tablas TOP"

    let artistasSortBy: keyof ArtistaStats = 'thirdEyeScore';
    let artistasHeaderWithAsterisk: string | null = null;
    let artistasAsteriskCount = 0;

    for (let i = 0; i < currentArtistasHeaders.length; i++) {
      const headerValue = currentArtistasHeaders[i]?.toString().trim();
      if (headerValue && headerValue.includes('*')) {
        artistasAsteriskCount++;
        const cleanHeader = headerValue.replace(/\*/g, '').trim();

        // Find the matching column by header or artistHeader
        const matchingCol = COLUMNS.find(c =>
          (c.artistHeader ?? c.header) === cleanHeader || c.header === cleanHeader
        );
        if (matchingCol) {
          artistasHeaderWithAsterisk = matchingCol.artistHeader ?? matchingCol.header;
          artistasSortBy = (
            matchingCol.artistSortProperty ??
            matchingCol.sortProperty ??
            matchingCol.property
          ) as keyof ArtistaStats;
        }
      }
    }

    if (artistasAsteriskCount !== 1) {
      artistasSortBy = 'thirdEyeScore';
      artistasHeaderWithAsterisk = '3rd EYE SCORE';
    }

    console.log(`Ordenando tabla artistas por: ${artistasSortBy} (header con asterisco: "${artistasHeaderWithAsterisk}")`);

    artistasStats.sort((a, b) => {
      const valueA = a[artistasSortBy];
      const valueB = b[artistasSortBy];
      if (typeof valueA === 'number' && typeof valueB === 'number') return valueB - valueA;
      if (typeof valueA === 'string' && typeof valueB === 'string') {
        const cmp = valueA.localeCompare(valueB);
        return cmp !== 0 ? cmp : b.media - a.media;
      }
      return 0;
    });

    // Artist table headers — use artistHeader overrides, apply asterisk
    const artistasHeadersBase = COLUMNS.map(col => col.artistHeader ?? col.header);
    const artistasHeaders = artistasHeadersBase.map(h =>
      h === artistasHeaderWithAsterisk ? `${h} *` : h
    );

    // Title
    const artistasTituloRange = tablasTopSheet.getRangeByIndexes(artistasStartRow, columnaRanking, 1, artistasHeaders.length);
    artistasTituloRange.merge();
    tablasTopSheet.getCell(artistasStartRow, columnaRanking).setValue('RESUMEN ARTISTAS REPETIDOS');
    artistasTituloRange.getFormat().getFont().setBold(true);
    artistasTituloRange.getFormat().getFont().setSize(13);
    artistasTituloRange.getFormat().getFill().setColor('#1A252F');
    artistasTituloRange.getFormat().getFont().setColor('#FFFFFF');
    artistasTituloRange.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    // Headers
    const artistasHeaderRange = tablasTopSheet.getRangeByIndexes(artistasStartRow + 1, columnaRanking, 1, artistasHeaders.length);
    artistasHeaderRange.setValues([artistasHeaders]);
    artistasHeaderRange.getFormat().getFont().setBold(true);
    artistasHeaderRange.getFormat().getFill().setColor('#2C3E50');
    artistasHeaderRange.getFormat().getFont().setColor('#FFFFFF');
    artistasHeaderRange.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    // Data rows — built from COLUMNS, no hardcoded field list
    const artistasDataRows: (string | number)[][] = artistasStats.map((stats, index) =>
      COLUMNS.map(col => {
        if (col.property === '#') return index + 1;
        if (col.artistValue) return col.artistValue(stats, index);
        const val: string | number = (stats as Record<string, string | number>)[col.property as string];
        if (val === null || val === undefined || val === '') return '';
        return val;
      })
    );

    tablasTopSheet.getRangeByIndexes(artistasStartRow + 2, columnaRanking, artistasDataRows.length, artistasHeaders.length)
      .setValues(artistasDataRows);

    // Column formats derived from COLUMNS
    for (let colIdx = 0; colIdx < COLUMNS.length; colIdx++) {
      const col = COLUMNS[colIdx];
      const colRange = tablasTopSheet.getRangeByIndexes(artistasStartRow + 2, columnaRanking + colIdx, artistasDataRows.length, 1);
      if (col.bold) colRange.getFormat().getFont().setBold(true);
      if (col.colorFn) colRange.getFormat().getFont().setColor('#000000');
      if (col.align) colRange.getFormat().setHorizontalAlignment(getAlignmentEnum(col.align));
      if (col.artistAlign) colRange.getFormat().setHorizontalAlignment(getAlignmentEnum(col.artistAlign));
      if (col.numberFormat) colRange.setNumberFormatLocal(col.numberFormat);
    }

    // Alternating row background (skip the # column)
    for (let i = 0; i < artistasStats.length; i++) {
      tablasTopSheet.getRangeByIndexes(artistasStartRow + 2 + i, columnaInicio, 1, artistasHeaders.length - 1)
        .getFormat().getFill().setColor(i % 2 === 0 ? '#F5F5F5' : '#FFFFFF');
    }

    // Per-cell colors: ranking medals and colorFn columns
    for (let i = 0; i < artistasStats.length; i++) {
      const row = artistasStartRow + 2 + i;

      tablasTopSheet.getCell(row, columnaRanking).getFormat().getFill().setColor(getRankingColor(i + 1));

      for (let colIdx = 0; colIdx < COLUMNS.length; colIdx++) {
        const col = COLUMNS[colIdx];
        if (col.colorFn) {
          const val: number = (artistasStats[i] as Record<string, number>)[col.property as string];
          tablasTopSheet.getCell(row, columnaRanking + colIdx).getFormat().getFill().setColor(col.colorFn(val));
        }
      }
    }

    tablasTopSheet.getRangeByIndexes(artistasStartRow, columnaRanking, artistasStats.length + 2, artistasHeaders.length + 1)
      .getFormat().autofitColumns();

    console.log(`Procesados ${artistasStats.length} artistas con múltiples álbumes.`);
  }

  // funcion que hace tablas top de artistas
  function renderRankingTable(
    sheet: ExcelScript.Worksheet,
    ranking: AlbumInfo[], // ya filtrado, ordenado y recortado
    titulo: string,
    startRow: number,
    startCol: number,
    getRankingColor: (pos: number) => string,
    getColorForScore: (score: number) => string,
  ): void {
    const headers = ['#', 'Artista', 'Álbum', 'Media', '3rd EYE SCORE'];
    const numCols = headers.length;

    // Título
    const tituloRange = sheet.getRangeByIndexes(startRow, startCol, 1, numCols);
    tituloRange.merge();
    sheet.getCell(startRow, startCol).setValue(titulo);
    tituloRange.getFormat().getFont().setBold(true);
    tituloRange.getFormat().getFont().setSize(13);
    tituloRange.getFormat().getFill().setColor('#1A252F');
    tituloRange.getFormat().getFont().setColor('#FFFFFF');
    tituloRange.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    // Cabeceras
    const headerRange = sheet.getRangeByIndexes(startRow + 1, startCol, 1, numCols);
    headerRange.setValues([headers]);
    headerRange.getFormat().getFont().setBold(true);
    headerRange.getFormat().getFill().setColor('#2C3E50');
    headerRange.getFormat().getFont().setColor('#FFFFFF');
    headerRange.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    // Datos
    const dataRows: (string | number)[][] = ranking.map((album, index) => [
      index + 1,
      album.artista,
      album.album,
      album.media,
      album.thirdEyeScore,
    ]);

    if (dataRows.length === 0) return;

    const dataStartRow = startRow + 2;

    sheet.getRangeByIndexes(dataStartRow, startCol, dataRows.length, numCols)
      .setValues(dataRows);

    // Columna # (negrita, centrada)
    const colNumero = sheet.getRangeByIndexes(dataStartRow, startCol, dataRows.length, 1);
    colNumero.getFormat().getFont().setBold(true);
    colNumero.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    // Columna 3rd EYE SCORE (índice 4)
    const colScore = sheet.getRangeByIndexes(dataStartRow, startCol + 4, dataRows.length, 1);
    colScore.getFormat().getFont().setBold(true);
    colScore.getFormat().getFont().setColor('#000000');
    colScore.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    // Columna Media (índice 3)
    sheet.getRangeByIndexes(dataStartRow, startCol + 3, dataRows.length, 1)
      .getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    // Filas alternadas (de la columna 1 a la 3, dejando # y score con su color propio)
    for (let i = 0; i < ranking.length; i++) {
      sheet.getRangeByIndexes(dataStartRow + i, startCol + 1, 1, numCols - 2)
        .getFormat().getFill().setColor(i % 2 === 0 ? '#F5F5F5' : '#FFFFFF');
    }

    // Colores por posición y por score
    for (let i = 0; i < ranking.length; i++) {
      const row = dataStartRow + i;
      sheet.getCell(row, startCol).getFormat().getFill().setColor(getRankingColor(i + 1));
      sheet.getCell(row, startCol + 4).getFormat().getFill()
        .setColor(getColorForScore(ranking[i].thirdEyeScore));
    }

    sheet.getRangeByIndexes(startRow, startCol, ranking.length + 2, numCols + 1)
      .getFormat().autofitColumns();
  }

  // En "Tablas TOP": empieza tras RESUMEN ARTISTAS (si existe) o desde el principio
  const top20StartRow: number = artistasRepetidos.length > 0 ? artistasStats.length + 3 : 0;

  const nRows: number = 25;

  // Tabla 1: top 25 sin repetir artistas y solo LP (excluye los que llevan [etiqueta])
  const rankingSinRepetir: AlbumInfo[] = albums
    .filter(a => contabiliza(a))
    .filter((album, index, arr) => index === arr.findIndex(a => a.artista === album.artista))
    .sort((a, b) => b.thirdEyeScore - a.thirdEyeScore)
    .slice(0, nRows);

  renderRankingTable(
    tablasTopSheet,
    rankingSinRepetir,
    'TOP 25 (sin repetir artistas y solo LPs)',
    top20StartRow,
    columnaRanking,
    getRankingColor,
    getColorForScore,
  );

  // Tabla 2: top 25 sin filtros, justo debajo
  const rankingSinReglas: AlbumInfo[] = albums
    .slice() // copia para no mutar el original al ordenar
    .sort((a, b) => b.thirdEyeScore - a.thirdEyeScore)
    .slice(0, nRows);

  renderRankingTable(
    tablasTopSheet,
    rankingSinReglas,
    'TOP 25 (sin reglas)',
    top20StartRow + nRows + 3,
    columnaRanking,
    getRankingColor,
    getColorForScore,
  );

  function renderTablasPorGenero(
    sheet: ExcelScript.Worksheet,
    albums: AlbumInfo[],
    startRow: number,
    startCol: number,
    getRankingColor: (pos: number) => string,
    getColorForScore: (score: number) => string,
  ): number {
    const MIN_APARICIONES = 5;
    const TOP_N = 5;
    const FILAS_POR_TABLA = TOP_N + 3;
    const SEPARACION = 0;
    const TABLAS_POR_FILA = 1;
    const ANCHO_TABLA = 6;

    // 1. Contar apariciones de cada subgénero
    const conteo: { [subgenero: string]: number } = {};
    for (const album of albums) {
      if (!album.subgeneros) continue;
      const subgeneros = album.subgeneros.split(',').map(g => g.trim()).filter(g => g.length > 0);
      for (const g of subgeneros) {
        conteo[g] = (conteo[g] || 0) + 1;
      }
    }

    // 2. Filtrar subgéneros con >= MIN_APARICIONES y ordenar por frecuencia descendente
    const generosValidos: string[] = Object.keys(conteo)
      .filter(g => conteo[g] >= MIN_APARICIONES)
      .sort((a, b) => conteo[b] - conteo[a]);

    // 3. Por cada subgénero, construir el top fusionando artistas repetidos
    let tablasRenderizadas = 0;
    let filaActual = startRow;
    let ultimaFilaUsada = startRow;

    for (const genero of generosValidos) {
      const candidatos: AlbumInfo[] = albums
        .filter(a => {
          if (!a.subgeneros) return false;
          const subgeneros = a.subgeneros.split(',').map(g => g.trim());
          return subgeneros.indexOf(genero) !== -1;
        })
        .slice()
        .sort((a, b) => b.thirdEyeScore - a.thirdEyeScore);

      const topFusionado = construirTopFusionado(candidatos, TOP_N);

      const columnaTabla = startCol + (tablasRenderizadas % TABLAS_POR_FILA) * ANCHO_TABLA;
      const filaTabla = filaActual;
      const generoCapitalizado = genero.split(' ')
        .map(w => w.charAt(0).toUpperCase() + w.slice(1)).join(' ');

      renderRankingTable(
        sheet,
        topFusionado,
        `TOP  ${generoCapitalizado} (${conteo[genero]} álbumes)`,
        filaTabla,
        columnaTabla,
        getRankingColor,
        getColorForScore,
      );

      const filaFinTabla = filaTabla + FILAS_POR_TABLA - 1;
      if (filaFinTabla > ultimaFilaUsada) ultimaFilaUsada = filaFinTabla;
      tablasRenderizadas++;

      if (tablasRenderizadas % TABLAS_POR_FILA === 0) {
        filaActual = ultimaFilaUsada + SEPARACION + 1;
      }
    }

    return ultimaFilaUsada;
  }

  /**
   * Recorre los candidatos ya ordenados por thirdEyeScore desc y construye
   * un top de hasta `topN` entradas. Si un artista ya está en el top, sus
   * álbumes adicionales se fusionan en la entrada existente (álbumes
   * concatenados, media y thirdEyeScore promediados). Como cada fusión
   * libera un hueco, sigue avanzando hasta llenar topN entradas únicas.
   */
  function construirTopFusionado(candidatos: AlbumInfo[], topN: number): AlbumInfo[] {
    const top: AlbumInfo[] = [];
    // Mantenemos arrays paralelos con los valores originales de cada entrada
    // fusionada para poder recalcular promedios correctamente al añadir más.
    const mediasPorEntrada: number[][] = [];
    const scoresPorEntrada: number[][] = [];

    for (const album of candidatos) {
      const idx = top.findIndex(a => a.artista === album.artista);

      if (idx === -1) {
        // Nuevo artista: entra como fila propia
        if (top.length >= topN) break;
        top.push({ ...album }); // copia para no mutar el original
        mediasPorEntrada.push([album.media]);
        scoresPorEntrada.push([album.thirdEyeScore]);
      } else {
        // Artista ya presente: fusionamos en la entrada existente
        top[idx].album = `${top[idx].album}, ${album.album}`;
        mediasPorEntrada[idx].push(album.media);
        scoresPorEntrada[idx].push(album.thirdEyeScore);
        top[idx].media = promedio(mediasPorEntrada[idx]);
        top[idx].thirdEyeScore = promedio(scoresPorEntrada[idx]);
        // Importante: NO incrementamos el "tamaño" del top, así que el siguiente
        // candidato podrá llenar el hueco hasta llegar a topN entradas únicas.
      }
    }

    return top;
  }

  function promedio(nums: number[]): number {
    let suma = 0;
    for (const n of nums) suma += n;
    let media = suma / nums.length;
    let rounded = Math.round(media * 100) / 100;
    return rounded
  }

  // Tablas 3..N: un TOP por cada tipo OTRO ([EP], [LIVE]...), debajo de "sin reglas".
  // Sin reglas (artistas repetidos permitidos), 3rd EYE SCORE desc, máximo nRows.
  // Los tipos se ordenan por nº de álbumes desc (igual que "ÁLBUMES POR TIPO" en Resumen).
  // Cada tabla ocupa título(1) + cabecera(1) + datos(n) + 1 fila de margen.
  let filaSiguienteTop: number = top20StartRow + (nRows + 3) * 2;

  const albumsPorTipo: { [etiqueta: string]: AlbumInfo[] } = {};
  for (const album of albums) {
    if (contabiliza(album)) continue;
    const etiqueta = etiquetaTipo(album);
    if (!albumsPorTipo[etiqueta]) albumsPorTipo[etiqueta] = [];
    albumsPorTipo[etiqueta].push(album);
  }
  const etiquetasTipo = Object.keys(albumsPorTipo)
    .sort((a, b) => albumsPorTipo[b].length - albumsPorTipo[a].length);

  for (const etiqueta of etiquetasTipo) {
    const rankingTipo: AlbumInfo[] = albumsPorTipo[etiqueta]
      .slice()
      .sort((a, b) => b.thirdEyeScore - a.thirdEyeScore)
      .slice(0, nRows);

    renderRankingTable(
      tablasTopSheet,
      rankingTipo,
      `TOP ${etiqueta} (${albumsPorTipo[etiqueta].length} álbumes)`,
      filaSiguienteTop,
      columnaRanking,
      getRankingColor,
      getColorForScore,
    );

    filaSiguienteTop += rankingTipo.length + 3;
  }

  // +3 de margen antes de las tablas por subgénero
  const filaInicioGeneros: number = filaSiguienteTop + 3;

  renderTablasPorGenero(
    tablasTopSheet,
    albums,
    filaInicioGeneros,
    columnaRanking,
    getRankingColor,
    getColorForScore,
  );

  // =================== MAPEO SUBGÉNERO → GÉNERO PADRE ===================
  // La hoja "Mapeo Generos" la rellena el usuario a mano:
  //   Col A "Subgénero" · Col B "Género Padre" · Col C "Géneros Únicos" (la genera el script).
  // El script: (1) lee el mapeo existente, (2) añade los subgéneros usados que falten
  // (con padre vacío para que el usuario los complete), (3) reescribe la lista de géneros únicos.

  // Todos los subgéneros realmente usados en los álbumes
  const subgenerosUsados = new Set<string>();
  for (const album of albums) {
    if (!album.subgeneros) continue;
    for (const s of album.subgeneros.split(',').map(g => g.trim()).filter(g => g)) {
      subgenerosUsados.add(s);
    }
  }

  // Mapa subgénero → género padre, leído de la hoja
  const subgenreToParent: { [sub: string]: string } = {};

  if (mapeoGenerosSheet) {
    const mapeoUsed = mapeoGenerosSheet.getUsedRange();
    const existingSubs: string[] = []; // subgéneros ya presentes en col A
    let mapeoRowCount = 1; // nº de filas usadas (mínimo: la cabecera)

    if (mapeoUsed) {
      const mv = mapeoUsed.getValues();
      mapeoRowCount = mv.length;
      for (let r = 1; r < mv.length; r++) { // fila 0 = cabeceras
        const sub = mv[r][0]?.toString().trim();
        const parent = mv[r][1]?.toString().trim();
        if (!sub) continue;
        existingSubs.push(sub);
        if (parent) subgenreToParent[sub] = parent;
      }
    }

    // Subgéneros usados que faltan en la hoja → se añaden bajo la última fila usada, con padre vacío
    const existingSet = new Set(existingSubs);
    const faltantes = Array.from(subgenerosUsados).filter(s => !existingSet.has(s)).sort();

    if (faltantes.length > 0) {
      const startAppendRow = mapeoRowCount; // primera fila libre tras lo ya escrito
      mapeoGenerosSheet.getRangeByIndexes(startAppendRow, 0, faltantes.length, 2)
        .setValues(faltantes.map(s => [s, '']));
      console.log(`Mapeo Generos: añadidos ${faltantes.length} subgéneros nuevos sin padre → ${faltantes.join(', ')}`);
    }

    // Aviso de subgéneros usados que aún no tienen género padre asignado
    const sinPadre = Array.from(subgenerosUsados).filter(s => !subgenreToParent[s]).sort();
    if (sinPadre.length > 0) {
      console.log(`AVISO: ${sinPadre.length} subgéneros sin género padre (rellénalos en 'Mapeo Generos'): ${sinPadre.join(', ')}`);
    }

    // Col C "Géneros Únicos": géneros padre distintos (orden alfabético)
    const padresUnicos = Array.from(new Set(Object.values(subgenreToParent))).filter(p => p).sort();
    const filasALimpiar = mapeoRowCount + faltantes.length + 10;
    mapeoGenerosSheet.getRangeByIndexes(1, 2, filasALimpiar, 1).clear(ExcelScript.ClearApplyTo.contents);
    if (padresUnicos.length > 0) {
      mapeoGenerosSheet.getRangeByIndexes(1, 2, padresUnicos.length, 1)
        .setValues(padresUnicos.map(p => [p]));
    }
  } else {
    console.log("AVISO: no existe la hoja 'Mapeo Generos'; se omiten géneros padre.");
  }

  // Devuelve los géneros padre a partir de una lista de subgéneros separada por comas
  // (sin duplicar si dos subgéneros comparten padre)
  function getGenerosPadreDeSubgeneros(subgenerosStr: string): string[] {
    if (!subgenerosStr) return [];
    const parents = new Set<string>();
    for (const sub of subgenerosStr.split(',').map(g => g.trim()).filter(g => g)) {
      const parent = subgenreToParent[sub];
      if (parent) parents.add(parent);
    }
    return Array.from(parents);
  }

  // Devuelve los géneros padre de un álbum (sin duplicar si dos subgéneros comparten padre)
  function getGenerosPadre(album: AlbumInfo): string[] {
    return getGenerosPadreDeSubgeneros(album.subgeneros);
  }

  // ¿Alguno de los tokens de `lista` (separados por comas) coincide con los subgéneros/géneros
  // padre de `subgenerosStr`? Un token en MAYÚSCULAS se busca entre los géneros padre;
  // un token en minúsculas (o mixto) se busca entre los subgéneros. Comparación sin distinguir mayúsculas.
  function coincideConLista(subgenerosStr: string, lista: string): boolean {
    const tokens = lista.split(',').map(t => t.trim()).filter(t => t);
    if (tokens.length === 0) return false;

    const subgenerosPropios = subgenerosStr
      ? subgenerosStr.split(',').map(g => g.trim()).filter(g => g)
      : [];
    const generosPadrePropios = getGenerosPadreDeSubgeneros(subgenerosStr);

    return tokens.some(token => {
      if (token === token.toUpperCase()) {
        return generosPadrePropios.some(p => p.toUpperCase() === token.toUpperCase());
      }
      return subgenerosPropios.some(s => s.toLowerCase() === token.toLowerCase());
    });
  }

  // Agrupa álbumes por género padre (cada álbum cuenta una sola vez por género)
  const generosPadreMap: { [parent: string]: AlbumInfo[] } = {};
  for (const album of albums) {
    for (const parent of getGenerosPadre(album)) {
      if (!generosPadreMap[parent]) generosPadreMap[parent] = [];
      generosPadreMap[parent].push(album);
    }
  }

  // =================== ÁLBUMES COMPUTABLES (solo LP) ===================
  // Fuente única para todo lo que "cuenta": la hoja Resumen y los Gráficos usan
  // estas versiones filtradas para que los OTRO ([EP], [LIVE]...) no entren en los cálculos.
  // (La tabla principal, los TOP por género, la "TOP 25 sin reglas" y los TOP
  //  por tipo siguen mostrando TODOS los álbumes, incluidos los especiales.)
  const albumsComp: AlbumInfo[] = albums.filter(a => contabiliza(a));
  const todasLasNotasComp: number[] = albumsComp.flatMap(a => a.notaCancionesFull);
  const generosPadreMapComp: { [parent: string]: AlbumInfo[] } = {};
  for (const album of albumsComp) {
    for (const parent of getGenerosPadre(album)) {
      if (!generosPadreMapComp[parent]) generosPadreMapComp[parent] = [];
      generosPadreMapComp[parent].push(album);
    }
  }

  // =================== TOP GÉNEROS PADRE (hoja "TOP Generos") ===================
  // Una tabla por género padre con TODOS sus álbumes (una fila por álbum), 3rd EYE SCORE desc.

  if (topGenerosSheet) {
    const parentsByCount = Object.keys(generosPadreMap)
      .sort((a, b) => generosPadreMap[b].length - generosPadreMap[a].length);

    let filaGenero = 0;
    for (const parent of parentsByCount) {
      const ranking = generosPadreMap[parent]
        .slice()
        .sort((a, b) => b.thirdEyeScore - a.thirdEyeScore);

      const parentCap = parent.split(' ')
        .map(w => w.charAt(0).toUpperCase() + w.slice(1)).join(' ');

      renderRankingTable(
        topGenerosSheet,
        ranking,
        `TOP ${parentCap} (${ranking.length} álbumes)`,
        filaGenero,
        columnaRanking,
        getRankingColor,
        getColorForScore,
      );

      // título(1) + cabecera(1) + datos(n) + 1 fila de margen
      filaGenero += ranking.length + 3;
    }
    console.log(`TOP Generos: ${parentsByCount.length} géneros padre renderizados.`);
  }

  function pickRandom<T>(arr: T[], n: number): T[] {
    const copy = arr.slice();
    for (let i = copy.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [copy[i], copy[j]] = [copy[j], copy[i]];
    }
    return copy.slice(0, n);
  }

  // =================== TOP CANCIONES ===================

  function renderTopCanciones(
    sheet: ExcelScript.Worksheet,
    canciones: CancionInfo[],
    maxRows: number,
    maxPerAlbum: number, // 0 = sin límite
    maxPerArtista: number, // 0 = sin límite
    randomizar: boolean,
    incluirGeneros: string, // tokens separados por comas; sólo para reescribir el bloque de ajustes
    excluirSubgeneros: string, // ídem
  ): void {
    const headers = ['#', 'Canción', 'Álbum', 'Artista', 'Subgénero'];
    const numColsTabla = headers.length;

    // Se recorren los niveles de nota de mayor a menor (10.5, 10, 9.5, ...) y dentro de cada
    // nivel los álbumes por thirdEyeScore desc, hasta llegar a maxRows. Los cupos por álbum
    // y por artista son acumulados entre niveles.
    const cancionesPorNota: { [nota: string]: CancionInfo[] } = {};
    for (const c of canciones) {
      const k = c.nota.toString();
      if (!cancionesPorNota[k]) cancionesPorNota[k] = [];
      cancionesPorNota[k].push(c);
    }
    const nivelesNota = Object.keys(cancionesPorNota).sort((a, b) => parseFloat(b) - parseFloat(a));

    const result: CancionInfo[] = [];
    const albumCount: { [key: string]: number } = {};
    const artistaCount: { [artista: string]: number } = {};
    const conteoPorNota: { [nota: string]: number } = {};
    const cupoAlbumMax = maxPerAlbum > 0 ? maxPerAlbum : Infinity;
    const cupoArtistaMax = maxPerArtista > 0 ? maxPerArtista : Infinity;

    // Elige `n` canciones de `songs`: al azar si randomizar=true, si no las primeras n en orden.
    function pickSongs(songs: CancionInfo[], n: number): CancionInfo[] {
      if (n <= 0) return [];
      return randomizar ? pickRandom(songs, n) : songs.slice(0, n);
    }

    for (const nivel of nivelesNota) {
      if (result.length >= maxRows) break;

      const songsByAlbum: { [key: string]: CancionInfo[] } = {};
      for (const c of cancionesPorNota[nivel]) {
        const key = `${c.artista}|${c.albumTitulo}`;
        if (!songsByAlbum[key]) songsByAlbum[key] = [];
        songsByAlbum[key].push(c);
      }
      const albumKeys = Object.keys(songsByAlbum)
        .sort((a, b) => songsByAlbum[b][0].albumThirdEyeScore - songsByAlbum[a][0].albumThirdEyeScore);

      for (const key of albumKeys) {
        if (result.length >= maxRows) break;
        const songs = songsByAlbum[key];
        const artista = songs[0].artista;
        const cupo = Math.min(
          cupoAlbumMax - (albumCount[key] || 0),
          cupoArtistaMax - (artistaCount[artista] || 0),
          maxRows - result.length,
        );
        if (cupo <= 0) continue;
        const toAdd = pickSongs(songs, cupo);
        for (const s of toAdd) result.push(s);
        albumCount[key] = (albumCount[key] || 0) + toAdd.length;
        artistaCount[artista] = (artistaCount[artista] || 0) + toAdd.length;
        conteoPorNota[nivel] = (conteoPorNota[nivel] || 0) + toAdd.length;
      }
    }

    // Bloque de ajustes (columnas G:H) — se reescribe con los valores ya normalizados
    const ajustesTituloRange = sheet.getRangeByIndexes(0, AJUSTES_COL, 1, 2);
    ajustesTituloRange.merge();
    sheet.getCell(0, AJUSTES_COL).setValue('AJUSTES');
    ajustesTituloRange.getFormat().getFont().setBold(true);
    ajustesTituloRange.getFormat().getFont().setSize(13);
    ajustesTituloRange.getFormat().getFill().setColor('#1A252F');
    ajustesTituloRange.getFormat().getFont().setColor('#FFFFFF');
    ajustesTituloRange.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    const ajustesRows: (string | number)[][] = [
      ['Canciones totales', maxRows],
      ['Canciones por álbum', maxPerAlbum > 0 ? maxPerAlbum : ''],
      ['Canciones por artista', maxPerArtista > 0 ? maxPerArtista : ''],
      ['Randomizar en empate', randomizar ? 'SI' : 'NO'],
      ['Incluir Géneros', incluirGeneros],
      ['Excluir Subgéneros', excluirSubgeneros],
    ];
    const ajustesDataRange = sheet.getRangeByIndexes(1, AJUSTES_COL, ajustesRows.length, 2);
    ajustesDataRange.setValues(ajustesRows);
    sheet.getRangeByIndexes(1, AJUSTES_COL, ajustesRows.length, 1).getFormat().getFont().setBold(true);
    sheet.getRangeByIndexes(0, AJUSTES_COL, ajustesRows.length + 1, 2).getFormat().autofitColumns();

    // Nota de ayuda bajo los ajustes (fuera del autofit para no ensanchar la columna)
    const ayuda = [
      ['Géneros: separados por comas'],
      ['MAYÚSCULAS = género padre (ej: METAL)'],
      ['minúsculas = subgénero (ej: thrash metal)'],
    ];
    const ayudaRange = sheet.getRangeByIndexes(ajustesRows.length + 2, AJUSTES_COL, ayuda.length, 1);
    ayudaRange.setValues(ayuda);
    ayudaRange.getFormat().getFont().setItalic(true);
    ayudaRange.getFormat().getFont().setColor('#7F8C8D');

    // Título
    const desglose = nivelesNota
      .filter(n => conteoPorNota[n] > 0)
      .map(n => `${n}: ${conteoPorNota[n]}`)
      .join(' · ');
    const limiteAlbumTxt = maxPerAlbum > 0 ? `máx. ${maxPerAlbum} por álbum` : '';
    const limiteArtistaTxt = maxPerArtista > 0 ? `máx. ${maxPerArtista} por artista` : '';
    const limites = limiteAlbumTxt && limiteArtistaTxt
      ? `${limiteAlbumTxt}, ${limiteArtistaTxt}`
      : (limiteAlbumTxt || limiteArtistaTxt || 'sin límites por álbum/artista');
    const titulo = desglose
      ? `TOP ${result.length} CANCIONES [${desglose}] (${limites})`
      : `TOP 0 CANCIONES (${limites})`;
    const tituloRange = sheet.getRangeByIndexes(0, 0, 1, numColsTabla);
    tituloRange.merge();
    sheet.getCell(0, 0).setValue(titulo);
    tituloRange.getFormat().getFont().setBold(true);
    tituloRange.getFormat().getFont().setSize(13);
    tituloRange.getFormat().getFill().setColor('#1A252F');
    tituloRange.getFormat().getFont().setColor('#FFFFFF');
    tituloRange.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    // Cabeceras
    const headerRange = sheet.getRangeByIndexes(1, 0, 1, numColsTabla);
    headerRange.setValues([headers]);
    headerRange.getFormat().getFont().setBold(true);
    headerRange.getFormat().getFill().setColor('#2C3E50');
    headerRange.getFormat().getFont().setColor('#FFFFFF');
    headerRange.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    if (result.length === 0) return;

    // Forzar formato texto en Canción para que nombres numéricos no se conviertan a número
    sheet.getRangeByIndexes(2, 1, result.length, 1).setNumberFormatLocal('@');

    // Forzar tambien a album
    sheet.getRangeByIndexes(2, 2, result.length, 1).setNumberFormatLocal('@');

    // Datos
    const dataRows: (string | number)[][] = result.map((c, i) => [
      i + 1,
      c.titulo,
      c.albumTitulo,
      c.artista,
      c.genero,
    ]);

    sheet.getRangeByIndexes(2, 0, dataRows.length, numColsTabla).setValues(dataRows);

    // Columna # (negrita, centrada)
    const colNum = sheet.getRangeByIndexes(2, 0, dataRows.length, 1);
    colNum.getFormat().getFont().setBold(true);
    colNum.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    // Filas alternadas (columnas 1-4, dejando # con su color propio)
    for (let i = 0; i < result.length; i++) {
      sheet.getRangeByIndexes(2 + i, 1, 1, numColsTabla - 1)
        .getFormat().getFill().setColor(i % 2 === 0 ? '#F5F5F5' : '#FFFFFF');
    }

    // Colores medalla en columna #
    for (let i = 0; i < result.length; i++) {
      sheet.getCell(2 + i, 0).getFormat().getFill().setColor(getRankingColor(i + 1));
    }

    // Columna #: autofit; columnas de texto: anchos fijos generosos; Subgénero: autofit
    sheet.getRangeByIndexes(0, 0, dataRows.length + 2, 1).getFormat().autofitColumns(); // #
    sheet.getRangeByIndexes(0, 1, 1, 1).getFormat().setColumnWidth(220); // Canción
    sheet.getRangeByIndexes(0, 2, 1, 1).getFormat().setColumnWidth(200); // Álbum
    sheet.getRangeByIndexes(0, 3, 1, 1).getFormat().setColumnWidth(150); // Artista
    sheet.getRangeByIndexes(0, 4, dataRows.length + 2, 1).getFormat().autofitColumns(); // Subgénero

    console.log(`TOP Canciones: ${result.length} canciones generadas.`);
  }

  // Filtro por géneros: un token en MAYÚSCULAS compara contra géneros padre,
  // en minúsculas contra subgéneros (ver coincideConLista).
  function pasaFiltroGeneros(cancion: CancionInfo): boolean {
    if (ajustesIncluirGeneros && !coincideConLista(cancion.genero, ajustesIncluirGeneros)) return false;
    if (ajustesExcluirSubgeneros && coincideConLista(cancion.genero, ajustesExcluirSubgeneros)) return false;
    return true;
  }

  const cancionesFiltradas = cancionesConNota.filter(c => pasaFiltroGeneros(c));

  renderTopCanciones(
    topCancionesSheet,
    cancionesFiltradas,
    ajustesTotalCanciones,
    ajustesPorAlbum,
    ajustesPorArtista,
    ajustesRandomizar,
    ajustesIncluirGeneros,
    ajustesExcluirSubgeneros,
  );

  // =================== TABLA RESUMEN: ESTADÍSTICAS GLOBALES ===================
  // Recibe SOLO los álbumes computables (LP): los OTRO no cuentan aquí.

  function renderResumen(
    albums: AlbumInfo[],
    todasLasNotas: number[],
    generosPadreMap: { [parent: string]: AlbumInfo[] },
  ) {
    if (todasLasNotas.length > 0 && albums.length > 0) {
      const resumenCol = 0; // Empieza en la primera columna de "Resumen"
      const resumenStartRow = 0;

      const notasOrd = [...todasLasNotas].sort((a, b) => a - b);
      const n = notasOrd.length;
      const totalCancionesGlobal = albums.reduce((s, a) => s + a.totalCanciones, 0);
      const totalInterludiosGlobal = albums.reduce((s, a) => s + a.interludios, 0);
      const artistasUnicos = new Set(albums.map(a => a.artista)).size;

      const mediaGlobal = todasLasNotas.reduce((s, v) => s + v, 0) / n;

      const medianaGlobal = n % 2 === 0
        ? (notasOrd[n / 2 - 1] + notasOrd[n / 2]) / 2
        : notasOrd[Math.floor(n / 2)];

      const varianzaGlobal = todasLasNotas.reduce((s, v) => s + Math.pow(v - mediaGlobal, 2), 0) / n;
      const desvGlobal = Math.sqrt(varianzaGlobal);

      const coefVariacion = (desvGlobal / mediaGlobal) * 100;

      const q1Index = Math.floor(n * 0.25);
      const q3Index = Math.floor(n * 0.75);
      const q1 = notasOrd[q1Index];
      const q3 = notasOrd[q3Index];
      const iqr = q3 - q1;

      const skewness = todasLasNotas.reduce((s, v) => s + Math.pow((v - mediaGlobal) / desvGlobal, 3), 0) / n;
      const kurtosis = (todasLasNotas.reduce((s, v) => s + Math.pow((v - mediaGlobal) / desvGlobal, 4), 0) / n) - 3;

      const notaMax = notasOrd[n - 1];
      const notaMin = notasOrd[0];
      const rango = notaMax - notaMin;

      const notasGe10 = todasLasNotas.filter(v => v >= 10).length;
      const pctGe10 = (notasGe10 / n) * 100;
      const pctInterludios = (totalInterludiosGlobal / totalCancionesGlobal) * 100;
      const cancionesPorAlbum = totalCancionesGlobal / albums.length;

      const albumsValidos = albums.filter(a => a.totalCanciones >= 2);
      const albumMasConsistente = [...albumsValidos].sort((a, b) => a.desviacionTipica - b.desviacionTipica)[0];
      const albumMenosConsistente = [...albumsValidos].sort((a, b) => b.desviacionTipica - a.desviacionTipica)[0];
      const albumMejor = [...albums].sort((a, b) => b.media - a.media)[0];
      const albumPeor = [...albums].sort((a, b) => a.media - b.media)[0];

      const frecuencias: { [nota: string]: number } = {};
      for (const nota of todasLasNotas) {
        const key = nota.toString();
        frecuencias[key] = (frecuencias[key] || 0) + 1;
      }
      let moda = todasLasNotas[0];
      let maxFreq = 0;
      for (const [nota, freq] of Object.entries(frecuencias)) {
        if (freq > maxFreq) { maxFreq = freq; moda = parseFloat(nota); }
      }

      const rango0a5 = todasLasNotas.filter(v => v < 5).length;
      const rango5a7 = todasLasNotas.filter(v => v >= 5 && v < 7).length;
      const rango7a8 = todasLasNotas.filter(v => v >= 7 && v < 8).length;
      const rango8a9 = todasLasNotas.filter(v => v >= 8 && v < 9).length;
      const rango9a10 = todasLasNotas.filter(v => v >= 9 && v < 10).length;
      const rango10plus = todasLasNotas.filter(v => v >= 10).length;

      const rd = (v: number) => Math.round(v * 100) / 100;

      const resumenData: (string | number)[][] = [
        ['GENERAL', ''],
        ['Total álbumes', albums.length],
        ['Artistas únicos', artistasUnicos],
        ['Total canciones', totalCancionesGlobal],
        ['Canciones con nota', n],
        ['Interludios', totalInterludiosGlobal],
        ['Canciones/álbum (media)', rd(cancionesPorAlbum)],
        ['% Interludios', `${rd(pctInterludios)}%`],
        ['', ''],
        ['NOTAS - TENDENCIA CENTRAL', ''],
        ['Media global', rd(mediaGlobal)],
        ['Mediana global', rd(medianaGlobal)],
        ['Moda (nota más frecuente)', `${moda} (×${maxFreq})`],
        ['', ''],
        ['NOTAS - DISPERSIÓN', ''],
        ['Desviación típica', rd(desvGlobal)],
        ['Coef. de variación', `${rd(coefVariacion)}%`],
        ['Rango (máx - mín)', `${rd(rango)} (${notaMin} - ${notaMax})`],
        ['Rango intercuartílico (Q3-Q1)', `${rd(iqr)} (${rd(q1)} - ${rd(q3)})`],
        ['', ''],
        ['NOTAS - FORMA DE LA DISTRIBUCIÓN', ''],
        ['Asimetría (skewness)', `${rd(skewness)} ${skewness < -0.2 ? '← sesgo alto' : skewness > 0.2 ? '← sesgo bajo' : '← simétrica'}`],
        ['Curtosis (excess)', `${rd(kurtosis)} ${kurtosis > 0.5 ? '← colas pesadas' : kurtosis < -0.5 ? '← muy agrupadas' : '← normal'}`],
        ['', ''],
        ['DISTRIBUCIÓN POR RANGOS', ''],
        ['[0, 5)', `${rango0a5}   (${rd(rango0a5 / n * 100)}%)`],
        ['[5, 7)', `${rango5a7}   (${rd(rango5a7 / n * 100)}%)`],
        ['[7, 8)', `${rango7a8}   (${rd(rango7a8 / n * 100)}%)`],
        ['[8, 9)', `${rango8a9}   (${rd(rango8a9 / n * 100)}%)`],
        ['[9, 10)', `${rango9a10}  (${rd(rango9a10 / n * 100)}%)`],
        ['[10, 10.5]', `${rango10plus}(${rd(pctGe10)}%)`],
        ['', ''],
        ['DESTACADOS', ''],
        ['Mejor álbum', `${albumMejor.artista} - ${albumMejor.album} (${albumMejor.media})`],
        ['Peor álbum', `${albumPeor.artista} - ${albumPeor.album} (${albumPeor.media})`],
        ['Más consistente (menor desv.)', `${albumMasConsistente.artista} - ${albumMasConsistente.album} (σ=${albumMasConsistente.desviacionTipica})`],
        ['Más irregular (mayor desv.)', `${albumMenosConsistente.artista} - ${albumMenosConsistente.album} (σ=${albumMenosConsistente.desviacionTipica})`],
      ];

      // --- Subgenre stats ---
      const subgeneroStatsMap: { [g: string]: { count: number; totalMedia: number; totalScore: number } } = {};
      let albumsConSubgenero = 0;

      for (const album of albums) {
        if (album.subgeneros) {
          albumsConSubgenero++;
          const subs = album.subgeneros.split(',').map(g => g.trim()).filter(g => g);
          for (const g of subs) {
            if (!subgeneroStatsMap[g]) subgeneroStatsMap[g] = { count: 0, totalMedia: 0, totalScore: 0 };
            subgeneroStatsMap[g].count++;
            subgeneroStatsMap[g].totalMedia += album.media;
            subgeneroStatsMap[g].totalScore += album.thirdEyeScore;
          }
        }
      }

      const subgenerosUnicos = Object.keys(subgeneroStatsMap);
      if (subgenerosUnicos.length > 0) {
        const subSorted = subgenerosUnicos
          .map(g => ({
            nombre: g,
            count: subgeneroStatsMap[g].count,
            media: rd(subgeneroStatsMap[g].totalMedia / subgeneroStatsMap[g].count),
            score: rd(subgeneroStatsMap[g].totalScore / subgeneroStatsMap[g].count),
          }))
          .sort((a, b) => b.count - a.count);

        const subMasFrecuente = subSorted[0];
        const subPorMedia = [...subSorted].sort((a, b) => b.media - a.media);
        const subMejor = subPorMedia[0];
        const subPeor = subPorMedia[subPorMedia.length - 1];

        resumenData.push(
          ['', ''],
          ['SUBGÉNEROS', ''],
          ['Álbumes con subgénero', `${albumsConSubgenero} de ${albums.length}`],
          ['Subgéneros únicos', subgenerosUnicos.length],
          ['Más frecuente', `${subMasFrecuente.nombre} (${subMasFrecuente.count})`],
          ['Mejor media', `${subMejor.nombre} (${subMejor.media})`],
          ['Peor media', `${subPeor.nombre} (${subPeor.media})`],
          ['', ''],
          ['DESGLOSE POR SUBGÉNERO', '']
        );
        for (const g of subPorMedia) {
          resumenData.push([g.nombre, `${g.count} · media ${g.media} · score ${g.score}`]);
        }
      }

      // --- Parent genre stats ---
      const parentNames = Object.keys(generosPadreMap);
      if (parentNames.length > 0) {
        // Álbumes mapeados a algún género padre (cada álbum cuenta una vez)
        const albumsMapeados = albums.filter(a => getGenerosPadre(a).length > 0).length;

        // Subgéneros distintos que cuelgan de cada género padre (según el mapeo)
        const subsPorPadre: { [parent: string]: Set<string> } = {};
        for (const sub of Object.keys(subgenreToParent)) {
          const parent = subgenreToParent[sub];
          if (!subsPorPadre[parent]) subsPorPadre[parent] = new Set<string>();
          subsPorPadre[parent].add(sub);
        }

        const padreSorted = parentNames
          .map(p => {
            const lista = generosPadreMap[p];
            const mejor = lista.reduce((best, a) => a.thirdEyeScore > best.thirdEyeScore ? a : best);
            return {
              nombre: p,
              count: lista.length,
              media: rd(lista.reduce((s, a) => s + a.media, 0) / lista.length),
              score: rd(lista.reduce((s, a) => s + a.thirdEyeScore, 0) / lista.length),
              nSubs: subsPorPadre[p] ? subsPorPadre[p].size : 0,
              mejor,
            };
          })
          .sort((a, b) => b.count - a.count);

        const padreMasFrecuente = padreSorted[0];
        const padrePorMedia = [...padreSorted].sort((a, b) => b.media - a.media);
        const padrePorScore = [...padreSorted].sort((a, b) => b.score - a.score);
        const padreMasVariado = [...padreSorted].sort((a, b) => b.nSubs - a.nSubs)[0];

        resumenData.push(
          ['', ''],
          ['GÉNEROS PADRE', ''],
          ['Álbumes con género padre', `${albumsMapeados} de ${albums.length}`],
          ['Géneros padre únicos', parentNames.length],
          ['Más frecuente', `${padreMasFrecuente.nombre} (${padreMasFrecuente.count})`],
          ['Mejor media', `${padrePorMedia[0].nombre} (${padrePorMedia[0].media})`],
          ['Peor media', `${padrePorMedia[padrePorMedia.length - 1].nombre} (${padrePorMedia[padrePorMedia.length - 1].media})`],
          ['Mejor 3rd EYE SCORE', `${padrePorScore[0].nombre} (${padrePorScore[0].score})`],
          ['Peor 3rd EYE SCORE', `${padrePorScore[padrePorScore.length - 1].nombre} (${padrePorScore[padrePorScore.length - 1].score})`],
          ['Más variado (nº subgéneros)', `${padreMasVariado.nombre} (${padreMasVariado.nSubs})`],
          ['', ''],
          ['DESGLOSE POR GÉNERO PADRE', '']
        );
        for (const p of padrePorScore) {
          resumenData.push([p.nombre, `${p.count} álb · ${p.nSubs} subg · media ${p.media} · score ${p.score}`]);
        }

        resumenData.push(
          ['', ''],
          ['MEJOR ÁLBUM POR GÉNERO PADRE', '']
        );
        for (const p of padrePorScore) {
          resumenData.push([p.nombre, `${p.mejor.artista} - ${p.mejor.album} (${p.mejor.thirdEyeScore})`]);
        }
      }

      // --- Year stats ---
      const albumsConAno = albums.filter(a => a.year > 0);
      if (albumsConAno.length > 0) {
        const anos = albumsConAno.map(a => a.year);
        const anoMin = Math.min(...anos);
        const anoMax = Math.max(...anos);

        const decadaMap: { [d: string]: { count: number; totalScore: number } } = {};
        for (const a of albumsConAno) {
          const decada = `${Math.floor(a.year / 10) * 10}s`;
          if (!decadaMap[decada]) decadaMap[decada] = { count: 0, totalScore: 0 };
          decadaMap[decada].count++;
          decadaMap[decada].totalScore += a.thirdEyeScore;
        }
        const decadasSorted = Object.keys(decadaMap).sort();

        const decadaTop = decadasSorted.reduce((best, d) =>
          decadaMap[d].count > decadaMap[best].count ? d : best, decadasSorted[0]);
        const decadaTopScore = decadasSorted.reduce((best, d) =>
          (decadaMap[d].totalScore / decadaMap[d].count) > (decadaMap[best].totalScore / decadaMap[best].count) ? d : best, decadasSorted[0]);

        resumenData.push(
          ['', ''],
          ['AÑO', ''],
          ['Álbumes con año', `${albumsConAno.length} de ${albums.length}`],
          ['Año más antiguo', anoMin],
          ['Año más reciente', anoMax],
          ['Décadas con más álbumes', `${decadaTop} (${decadaMap[decadaTop].count})`],
          ['Década mejor puntuada', `${decadaTopScore} (${rd(decadaMap[decadaTopScore].totalScore / decadaMap[decadaTopScore].count)})`],
          ['', ''],
          ['ÁLBUMES POR DÉCADA', '']
        );
        for (const d of decadasSorted) {
          resumenData.push([d, `${decadaMap[d].count} álbumes · media ${rd(decadaMap[d].totalScore / decadaMap[d].count)}`]);
        }
      }

      // --- Duration stats ---
      const albumsConDur = albums.filter(a => a.durationMinutes > 0);
      if (albumsConDur.length > 0) {
        const durs = albumsConDur.map(a => a.durationMinutes);
        const durMin = Math.min(...durs);
        const durMax = Math.max(...durs);
        const durMedia = durs.reduce((s, v) => s + v, 0) / durs.length;

        const albumMasLargo = albumsConDur.reduce((best, a) => a.durationMinutes > best.durationMinutes ? a : best);
        const albumMasCorto = albumsConDur.reduce((best, a) => a.durationMinutes < best.durationMinutes ? a : best);

        function minutesToDisplay(m: number): string {
          const h = Math.floor(m / 60);
          const min = m % 60;
          return h > 0 ? `${h}h ${min}m` : `${min}m`;
        }

        resumenData.push(
          ['', ''],
          ['DURACIÓN', ''],
          ['Álbumes con duración', `${albumsConDur.length} de ${albums.length}`],
          ['Duración media', minutesToDisplay(Math.round(durMedia))],
          ['Más largo', `${albumMasLargo.artista} - ${albumMasLargo.album} (${minutesToDisplay(durMax)})`],
          ['Más corto', `${albumMasCorto.artista} - ${albumMasCorto.album} (${minutesToDisplay(durMin)})`],
        );
      }

      // --- Correlation stats --- (pearsonCorr vive en HELPER FUNCTIONS: la comparten resumen y gráficos)
      function corrLabel(r: number): string {
        const abs = Math.abs(r);
        const dir = r >= 0 ? '↑' : '↓';
        if (abs >= 0.7) return `${dir} fuerte`;
        if (abs >= 0.4) return `${dir} moderada`;
        if (abs >= 0.2) return `${dir} débil`;
        return '≈ nula';
      }

      const scores = albums.map(a => a.thirdEyeScore);
      const corrCanciones = pearsonCorr(albums.map(a => a.totalCanciones), scores);
      const corrInterludios = pearsonCorr(albums.map(a => a.interludios), scores);
      const corrDesv = pearsonCorr(albums.map(a => a.desviacionTipica), scores);
      const corrNotas10 = pearsonCorr(albums.map(a => a.notasMayoresIgual10), scores);

      const albumsConAnoScores = albums.filter(a => a.year > 0);
      const corrAno = albumsConAnoScores.length >= 3
        ? pearsonCorr(albumsConAnoScores.map(a => a.year), albumsConAnoScores.map(a => a.thirdEyeScore))
        : null;

      const albumsConDurScores = albums.filter(a => a.durationMinutes > 0);
      const corrDur = albumsConDurScores.length >= 3
        ? pearsonCorr(albumsConDurScores.map(a => a.durationMinutes), albumsConDurScores.map(a => a.thirdEyeScore))
        : null;

      const corrPctInterludio = pearsonCorr(
        albums.map(a => a.totalCanciones > 0 ? a.interludios / a.totalCanciones : 0),
        scores
      );

      resumenData.push(
        ['', ''],
        ['CORRELACIONES CON 3RD EYE SCORE', ''],
        ['(r: −1 negativa · 0 nula · +1 positiva)', ''],
        ['Total canciones', `r=${corrCanciones}   · ${corrLabel(corrCanciones)}`],
        ['Interludios (absoluto)', `r=${corrInterludios} · ${corrLabel(corrInterludios)}`],
        ['% Interludios', `r=${corrPctInterludio} · ${corrLabel(corrPctInterludio)}`],
        ['Desviación típica', `r=${corrDesv}         · ${corrLabel(corrDesv)}`],
        ['Notas ≥10', `r=${corrNotas10}      · ${corrLabel(corrNotas10)}`],
      );

      if (corrAno !== null) resumenData.push(['Año de publicación', `r=${corrAno} · ${corrLabel(corrAno)}`]);
      if (corrDur !== null) resumenData.push(['Duración (minutos)', `r=${corrDur} · ${corrLabel(corrDur)}`]);

      const corrPairs: [string, number][] = [
        ['Total canciones', corrCanciones],
        ['Interludios', corrInterludios],
        ['% Interludios', corrPctInterludio],
        ['Desv. típica', corrDesv],
        ['Notas ≥10', corrNotas10],
      ];
      if (corrAno !== null) corrPairs.push(['Año', corrAno]);
      if (corrDur !== null) corrPairs.push(['Duración', corrDur]);

      const strongestCorr = corrPairs.reduce((best, cur) => Math.abs(cur[1]) > Math.abs(best[1]) ? cur : best);
      const weakestCorr = corrPairs.reduce((best, cur) => Math.abs(cur[1]) < Math.abs(best[1]) ? cur : best);

      resumenData.push(
        ['', ''],
        ['Mayor correlación', `${strongestCorr[0]} (r=${strongestCorr[1]})`],
        ['Menor correlación', `${weakestCorr[0]}   (r=${weakestCorr[1]})`],
      );

      resumenData.push(['', ''], ['MEDIA DE NOTAS POR NÚMERO DE CANCIÓN', '']);
      for (let i = 0; i < 100; i++) {
        // contar cuantos albumes tienen i canciones
        let albumesConCancionN = albums.filter(a => a.notaCancionesFull.length > i).length;
        if (albumesConCancionN < 15) break;
        const notasCancionN = albums.map(a => a.notaCancionesFull[i]).filter(n => n !== undefined);
        if (notasCancionN.length > 0) {
          const mediaN = notasCancionN.reduce((sum, n) => sum + n, 0) / notasCancionN.length;
          //vamos a calcular tambien la media de las desviaciones de cada indice de cancion (media album menos nota cancion n)
          const mediaDesvN = albums.map(a => {
            if (a.notaCancionesFull.length > i && a.notaCancionesFull[i] !== null) {
              const desv = a.notaCancionesFull[i] - a.media;
              return desv;
            }
            return null;
          }).filter(d => d !== null).reduce((sum, d) => sum + d!, 0) / notasCancionN.length;

          resumenData.push([`Álbumes con al menos ${i + 1} cancion${i === 0 ? '' : 'es'}: ${albumesConCancionN}`, `${mediaN.toFixed(2)}, [${mediaDesvN > 0 ? '+' : ''}${mediaDesvN.toFixed(2)}]`]);
        }
      }

      //vamos a hacer exactamente lo mismo pero porcentualmente en saltos de 10 en 10, asi una quinta cancion de un album de 6 canciones contaria como 83% y entraria en el grupo de "álbumes con al menos 80% de canciones"
      resumenData.push(['', ''], ['MEDIA DE NOTAS POR PORCENTAJE DE CANCIÓN', '']);
      for (let p = 10; p <= 100; p += 10) {
        let albumesConCancionP = albums.filter(a => a.notaCancionesFull.length >= Math.ceil(a.totalCanciones * p / 100)).length;
        if (albumesConCancionP < 1) break;
        const notasCancionP = albums.map(a => {
          if (a.notaCancionesFull.length >= Math.ceil(a.totalCanciones * p / 100)) {
            const index = Math.ceil(a.totalCanciones * p / 100) - 1;
            return a.notaCancionesFull[index];
          }
          return null;
        }).filter(n => n !== null) as number[];
        if (notasCancionP.length > 0) {
          const mediaP = notasCancionP.reduce((sum, n) => sum + n, 0) / notasCancionP.length;
          const mediaDesvP = albums.map(a => {
            if (a.notaCancionesFull.length >= Math.ceil(a.totalCanciones * p / 100) && a.notaCancionesFull[Math.ceil(a.totalCanciones * p / 100) - 1] !== null) {
              const index = Math.ceil(a.totalCanciones * p / 100) - 1;
              const desv = a.notaCancionesFull[index] - a.media;
              return desv;
            }
            return null;
          }).filter(d => d !== null).reduce((sum, d) => sum + d!, 0) / notasCancionP.length;

          resumenData.push([`Media canciones al ${p}% del álbum`, `${mediaP.toFixed(2)}, [${mediaDesvP > 0 ? '+' : ''}${mediaDesvP.toFixed(2)}]`]);
        }
      }


      // Write stats table
      const tituloRange = resumenSheet.getRangeByIndexes(resumenStartRow, resumenCol, 1, 2);
      tituloRange.merge();
      resumenSheet.getCell(resumenStartRow, resumenCol).setValue('RESUMEN GLOBAL');
      tituloRange.getFormat().getFont().setBold(true);
      tituloRange.getFormat().getFont().setSize(13);
      tituloRange.getFormat().getFill().setColor('#1A252F');
      tituloRange.getFormat().getFont().setColor('#FFFFFF');
      tituloRange.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

      resumenSheet.getRangeByIndexes(resumenStartRow + 1, resumenCol, resumenData.length, 2)
        .setValues(resumenData);

      for (let i = 0; i < resumenData.length; i++) {
        const row = resumenStartRow + 1 + i;
        const label = resumenData[i][0]?.toString() || '';
        const cellRange = resumenSheet.getRangeByIndexes(row, resumenCol, 1, 2);

        if (label === '' && resumenData[i][1] === '') continue;

        if (label === label.toUpperCase() && label.length > 1 && resumenData[i][1] === '') {
          cellRange.getFormat().getFont().setBold(true);
          cellRange.getFormat().getFill().setColor('#34495E');
          cellRange.getFormat().getFont().setColor('#FFFFFF');
          cellRange.getFormat().getFont().setSize(10);
        } else {
          cellRange.getFormat().getFill().setColor(i % 2 === 0 ? '#F5F5F5' : '#FFFFFF');
          resumenSheet.getCell(row, resumenCol + 1).getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.right);
        }
      }

      resumenSheet.getRangeByIndexes(resumenStartRow, resumenCol, resumenData.length + 1, 2)
        .getFormat().autofitColumns();

      console.log('Tabla resumen global generada.');
    }
  }
  renderResumen(albumsComp, todasLasNotasComp, generosPadreMapComp);

  // =================== TABLA RESUMEN: ÁLBUMES POR TIPO ===================
  // A la derecha del resumen global. Cuenta TODOS los álbumes (LP y OTRO);
  // los OTRO se desglosan por su etiqueta ([EP], [LIVE]...).

  function renderTiposAlbum(albums: AlbumInfo[]) {
    if (albums.length === 0) return;
    const tiposCol = 3; // columna D (deja C de separación con el resumen global)
    const tiposStartRow = 0;

    const numLP = albums.filter(a => a.tipo === 'LP').length;
    const numOtro = albums.length - numLP;
    const porEtiqueta: { [etiqueta: string]: number } = {};
    for (const a of albums) {
      if (a.tipo !== 'OTRO') continue;
      const etiqueta = etiquetaTipo(a);
      porEtiqueta[etiqueta] = (porEtiqueta[etiqueta] || 0) + 1;
    }
    const etiquetas = Object.keys(porEtiqueta).sort((a, b) => porEtiqueta[b] - porEtiqueta[a]);

    const pct = (n: number) => `${Math.round(n / albums.length * 1000) / 10}%`;
    const filas: (string | number)[][] = [
      ['LP', numLP, pct(numLP)],
      ['OTRO', numOtro, pct(numOtro)],
      ...etiquetas.map(e => [`   ${e}`, porEtiqueta[e], pct(porEtiqueta[e])]),
      ['Total', albums.length, '100%'],
    ];
    const numColsTipos = 3;

    // Título
    const tituloRange = resumenSheet.getRangeByIndexes(tiposStartRow, tiposCol, 1, numColsTipos);
    tituloRange.merge();
    resumenSheet.getCell(tiposStartRow, tiposCol).setValue('ÁLBUMES POR TIPO');
    tituloRange.getFormat().getFont().setBold(true);
    tituloRange.getFormat().getFont().setSize(13);
    tituloRange.getFormat().getFill().setColor('#1A252F');
    tituloRange.getFormat().getFont().setColor('#FFFFFF');
    tituloRange.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    // Cabeceras
    const headerRange = resumenSheet.getRangeByIndexes(tiposStartRow + 1, tiposCol, 1, numColsTipos);
    headerRange.setValues([['Tipo', 'Álbumes', '%']]);
    headerRange.getFormat().getFont().setBold(true);
    headerRange.getFormat().getFill().setColor('#2C3E50');
    headerRange.getFormat().getFont().setColor('#FFFFFF');
    headerRange.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    // Datos
    const dataStartRow = tiposStartRow + 2;
    resumenSheet.getRangeByIndexes(dataStartRow, tiposCol, filas.length, numColsTipos).setValues(filas);
    resumenSheet.getRangeByIndexes(dataStartRow, tiposCol + 1, filas.length, 2)
      .getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.center);

    for (let i = 0; i < filas.length; i++) {
      const filaRange = resumenSheet.getRangeByIndexes(dataStartRow + i, tiposCol, 1, numColsTipos);
      filaRange.getFormat().getFill().setColor(i % 2 === 0 ? '#F5F5F5' : '#FFFFFF');
      const esDesglose = filas[i][0].toString().startsWith(' ');
      if (esDesglose) {
        filaRange.getFormat().getFont().setItalic(true);
        filaRange.getFormat().getFont().setColor('#7F8C8D');
      } else {
        resumenSheet.getCell(dataStartRow + i, tiposCol).getFormat().getFont().setBold(true);
      }
    }

    resumenSheet.getRangeByIndexes(tiposStartRow + 1, tiposCol, filas.length + 1, numColsTipos)
      .getFormat().autofitColumns();
  }
  renderTiposAlbum(albums);

  // =================== GRÁFICOS (hoja "Graficos") ===================
  // Esta hoja se regenera COMPLETA en cada ejecución: se borran todos los
  // gráficos y el contenido previo, se reescriben las tablas de datos auxiliares
  // (en una zona alejada a la derecha) y se vuelven a crear todos los charts.
  // Recibe SOLO los álbumes computables (LP): los OTRO no entran en los gráficos.
  function renderGraficos(
    albums: AlbumInfo[],
    todasLasNotas: number[],
    generosPadreMap: { [parent: string]: AlbumInfo[] },
  ) {
    let graficosSheet = workbook.getWorksheet('Graficos');
    if (!graficosSheet) graficosSheet = workbook.addWorksheet('Graficos');

    // --- Limpieza total de la hoja (gráficos + datos) ---
    for (const ch of graficosSheet.getCharts()) ch.delete();
    graficosSheet.getUsedRange()?.clear(ExcelScript.ClearApplyTo.all);

    const rd2 = (v: number) => Math.round(v * 100) / 100;

    function minutesToDisplay(m: number): string {
      const h = Math.floor(m / 60);
      const min = m % 60;
      return h > 0 ? `${h}h ${min}m` : `${min}m`;
    }

    // --- Zona de datos auxiliares: muy a la derecha para no estorbar a los charts ---
    const DATA_COL = 45; // columna ~AT
    let dataRow = 0;

    // --- Rejilla de colocación de gráficos (coordenadas absolutas en px) ---
    const CHART_W = 480;
    const CHART_H = 300;
    const CHARTS_PER_ROW = 3;
    const GAP_X = 25;
    const GAP_Y = 25;
    const MARGIN = 10;
    let chartIndex = 0;

    // Escribe una tabla [cabecera + filas] en la zona de datos y devuelve su rango.
    // labelsAsText: fuerza la primera columna (etiquetas) a formato texto ANTES de escribir,
    // para que Excel la trate como eje de categorías y no como una segunda serie numérica.
    // Debe ser false en los scatter, donde la primera columna es la X numérica.
    function writeBlock(
      header: string[],
      rows: (string | number)[][],
      labelsAsText: boolean = true,
    ): ExcelScript.Range | null {
      if (rows.length === 0) return null;
      const width = header.length;
      const startR = dataRow;
      if (labelsAsText) {
        graficosSheet.getRangeByIndexes(startR, DATA_COL, rows.length + 1, 1).setNumberFormatLocal('@');
      }
      graficosSheet.getRangeByIndexes(startR, DATA_COL, 1, width).setValues([header]);
      graficosSheet.getRangeByIndexes(startR + 1, DATA_COL, rows.length, width).setValues(rows);
      const range = graficosSheet.getRangeByIndexes(startR, DATA_COL, rows.length + 1, width);
      dataRow = startR + rows.length + 1 + 2; // hueco entre bloques
      return range;
    }

    // Crea un gráfico a partir de un rango y lo coloca en la rejilla.
    function makeChart(
      type: ExcelScript.ChartType,
      range: ExcelScript.Range | null,
      title: string,
      seriesBy: ExcelScript.ChartSeriesBy = ExcelScript.ChartSeriesBy.columns,
      showLegend: boolean = false,
    ): ExcelScript.Chart | null {
      if (!range) return null;
      const chart = graficosSheet.addChart(type, range, seriesBy);
      chart.getTitle().setText(title);
      chart.getLegend().setVisible(showLegend);

      const colPos = chartIndex % CHARTS_PER_ROW;
      const rowPos = Math.floor(chartIndex / CHARTS_PER_ROW);
      chart.setLeft(MARGIN + colPos * (CHART_W + GAP_X));
      chart.setTop(MARGIN + rowPos * (CHART_H + GAP_Y));
      chart.setWidth(CHART_W);
      chart.setHeight(CHART_H);
      chartIndex++;
      return chart;
    }

    // ---------- EJES "CON ZOOM" ----------
    // Excel arranca el eje de valores en 0. Si todas las medias caen entre 7,8 y 8,4
    // el gráfico se convierte en una fila de barras casi idénticas y no se ve nada.
    // zoomValueAxis() recorta el eje al rango real de los datos (con un margen),
    // así la variación ocupa todo el alto del gráfico.
    //
    // OJO: al no empezar en 0, las alturas dejan de ser proporcionales al valor —
    // el gráfico sirve para COMPARAR entre sí, no para leer magnitudes absolutas.
    // Por eso NO se aplica a gráficos de conteos (nº de álbumes, frecuencias…),
    // donde el 0 sí es una referencia significativa.

    const round4 = (v: number) => Math.round(v * 10000) / 10000;

    // Redondea un paso "feo" (0,137) al siguiente valor legible (0,2)
    function niceStep(raw: number): number {
      if (!(raw > 0)) return 1;
      const exp = Math.floor(Math.log(raw) / Math.LN10);
      const pow = Math.pow(10, exp);
      const frac = raw / pow;
      const nice = frac <= 1 ? 1 : frac <= 2 ? 2 : frac <= 2.5 ? 2.5 : frac <= 5 ? 5 : 10;
      return nice * pow;
    }

    function zoomedRange(values: number[], padRatio: number): { min: number; max: number; unit: number } | null {
      const vals = values.filter(v => typeof v === 'number' && isFinite(v));
      if (vals.length === 0) return null;
      const vMin = Math.min(...vals);
      const vMax = Math.max(...vals);
      const span = vMax - vMin;
      const step = niceStep((span > 0 ? span : Math.abs(vMax) || 1) / 4);
      const pad = span > 0 ? span * padRatio : step;
      return {
        min: round4(Math.floor((vMin - pad) / step) * step),
        max: round4(Math.ceil((vMax + pad) / step) * step),
        unit: step,
      };
    }

    function zoomValueAxis(chart: ExcelScript.Chart | null, values: number[], padRatio: number = 0.12): void {
      if (!chart) return;
      const r = zoomedRange(values, padRatio);
      if (!r || r.max <= r.min) return;
      const axis = chart.getAxes().getValueAxis();
      axis.setMinimum(r.min);
      axis.setMaximum(r.max);
      axis.setMajorUnit(r.unit);
    }

    // En un XY scatter el eje X es el "category axis" del modelo de objetos de Excel.
    function zoomScatterAxes(chart: ExcelScript.Chart | null, xs: number[], ys: number[]): void {
      if (!chart) return;
      const rx = zoomedRange(xs, 0.05);
      if (rx && rx.max > rx.min) {
        const axisX = chart.getAxes().getCategoryAxis();
        axisX.setMinimum(rx.min);
        axisX.setMaximum(rx.max);
      }
      zoomValueAxis(chart, ys, 0.08);
    }

    // ---------- 1 & 2. Evolución temporal de reviews ----------
    const reviewed = albums
      .filter(a => a.dateOfReviewTimestamp > 0)
      .sort((a, b) => a.dateOfReviewTimestamp - b.dateOfReviewTimestamp);

    if (reviewed.length > 0) {
      const monthCounts: { [k: string]: number } = {};
      const monthSum: { [k: string]: number } = {};
      for (const a of reviewed) {
        const d = new Date(a.dateOfReviewTimestamp);
        const key = `${d.getUTCFullYear()}-${(d.getUTCMonth() + 1).toString().padStart(2, '0')}`;
        monthCounts[key] = (monthCounts[key] || 0) + 1;
        monthSum[key] = (monthSum[key] || 0) + a.media;
      }
      const monthKeys = Object.keys(monthCounts).sort();
      const [fy, fm] = monthKeys[0].split('-').map(s => Number(s));
      const [ly, lm] = monthKeys[monthKeys.length - 1].split('-').map(s => Number(s));

      const mesAcum: (string | number)[][] = [];
      const mesMensual: (string | number)[][] = [];
      const mesMedia: (string | number)[][] = [];
      let y = fy, m = fm, cum = 0;
      while (y < ly || (y === ly && m <= lm)) {
        const key = `${y}-${m.toString().padStart(2, '0')}`;
        const c = monthCounts[key] || 0;
        cum += c;
        mesAcum.push([key, cum]);
        mesMensual.push([key, c]);
        // Los meses sin reviews se omiten en la media: un 0 hundiría la escala.
        if (c > 0) mesMedia.push([key, rd2(monthSum[key] / c)]);
        m++; if (m > 12) { m = 1; y++; }
      }

      makeChart(
        ExcelScript.ChartType.line,
        writeBlock(['Mes', 'Reviews acumuladas'], mesAcum),
        `Reviews acumuladas en el tiempo (${reviewed.length} con fecha)`,
      );
      makeChart(
        ExcelScript.ChartType.columnClustered,
        writeBlock(['Mes', 'Reviews del mes'], mesMensual),
        'Reviews por mes (ritmo de reseñas)',
      );

      // --- Evolución de la media según se van reseñando álbumes ---
      // Un punto por álbum, en orden cronológico de review. Responde a:
      // "¿cuál era mi media con TODO lo reseñado hasta esa fecha?" (media acumulada)
      // y "¿cómo puntuaba en esa época concreta?" (media móvil de los últimos N).
      // La acumulada se estabiliza con el tiempo; la móvil enseña las rachas.
      const VENTANA = reviewed.length >= 40 ? 20 : Math.max(3, Math.floor(reviewed.length / 4));
      const evolucionRows: (string | number)[][] = [];
      let sumMedia = 0;
      let sumScore = 0;
      for (let i = 0; i < reviewed.length; i++) {
        sumMedia += reviewed[i].media;
        sumScore += reviewed[i].thirdEyeScore;
        const desde = Math.max(0, i - VENTANA + 1);
        let sumVentana = 0;
        for (let j = desde; j <= i; j++) sumVentana += reviewed[j].media;
        evolucionRows.push([
          reviewed[i].dateOfReview,
          rd2(sumMedia / (i + 1)),
          rd2(sumScore / (i + 1)),
          rd2(sumVentana / (i - desde + 1)),
        ]);
      }
      const chartEvol = makeChart(
        ExcelScript.ChartType.line,
        writeBlock(
          ['Fecha de review', 'Media acumulada', '3rd EYE acumulado', `Media últimos ${VENTANA}`],
          evolucionRows,
        ),
        `Evolución de la media según se reseñan álbumes (${reviewed.length} con fecha)`,
        ExcelScript.ChartSeriesBy.columns,
        true,
      );
      const valoresEvolucion: number[] = evolucionRows
        .flatMap(r => [r[1] as number, r[2] as number, r[3] as number]);
      zoomValueAxis(chartEvol, valoresEvolucion);

      // Media de los álbumes reseñados en cada mes: ¿hay meses "buenos" y meses "malos"?
      zoomValueAxis(
        makeChart(
          ExcelScript.ChartType.columnClustered,
          writeBlock(['Mes', 'Media del mes'], mesMedia),
          'Media de los álbumes reseñados cada mes',
        ),
        mesMedia.map(r => r[1] as number),
      );
    }

    // ---------- 3. Histograma de notas (todas las canciones) ----------
    if (todasLasNotas.length > 0) {
      const counts: number[] = new Array(22).fill(0);
      for (const v of todasLasNotas) {
        let idx = Math.floor(v / 0.5);
        if (idx < 0) idx = 0; if (idx > 21) idx = 21;
        counts[idx]++;
      }
      const notaBins: (string | number)[][] = [];
      for (let i = 0; i <= 21; i++) notaBins.push([(i * 0.5).toFixed(1), counts[i]]);
      makeChart(
        ExcelScript.ChartType.columnClustered,
        writeBlock(['Nota', 'Frecuencia'], notaBins),
        `Histograma de notas (${todasLasNotas.length} canciones)`,
      );
    }

    // ---------- 3b. Curva de percentiles de notas (ojiva) ----------
    // Lee así: "el 90% de mis canciones están por debajo de X". Es el histograma
    // visto de otra forma, pero deja ver de un vistazo dónde está el listón real.
    if (todasLasNotas.length >= 20) {
      const ord = [...todasLasNotas].sort((a, b) => a - b);
      const percRows: (string | number)[][] = [];
      for (let p = 0; p <= 100; p += 2) {
        const idx = Math.min(ord.length - 1, Math.round((p / 100) * (ord.length - 1)));
        percRows.push([`${p}%`, ord[idx]]);
      }
      zoomValueAxis(
        makeChart(
          ExcelScript.ChartType.line,
          writeBlock(['Percentil', 'Nota'], percRows),
          'Curva de percentiles de notas (el X% de canciones está por debajo)',
        ),
        percRows.map(r => r[1] as number),
        0.04,
      );
    }

    // ---------- 3c. Distribución del nº de canciones por álbum ----------
    if (albums.length > 0) {
      const cancionesCount: { [n: number]: number } = {};
      for (const a of albums) cancionesCount[a.totalCanciones] = (cancionesCount[a.totalCanciones] || 0) + 1;
      const ks = Object.keys(cancionesCount).map(s => Number(s)).sort((x, y) => x - y);
      const rows: (string | number)[][] = [];
      // Rellenamos los huecos para que el eje sea continuo y no mienta sobre la forma
      for (let n = ks[0]; n <= ks[ks.length - 1]; n++) rows.push([`${n}`, cancionesCount[n] || 0]);
      makeChart(
        ExcelScript.ChartType.columnClustered,
        writeBlock(['Nº de canciones', 'Álbumes'], rows),
        'Distribución del nº de canciones por álbum',
      );
    }

    // ---------- 4 & 5 & 6. Por década / por año ----------
    const albumsAno = albums.filter(a => a.year > 0);
    if (albumsAno.length > 0) {
      const decadaMap: { [d: string]: { count: number; score: number } } = {};
      for (const a of albumsAno) {
        const dec = `${Math.floor(a.year / 10) * 10}s`;
        if (!decadaMap[dec]) decadaMap[dec] = { count: 0, score: 0 };
        decadaMap[dec].count++;
        decadaMap[dec].score += a.thirdEyeScore;
      }
      const decadas = Object.keys(decadaMap).sort();
      makeChart(
        ExcelScript.ChartType.columnClustered,
        writeBlock(['Década', 'Álbumes'], decadas.map(d => [d, decadaMap[d].count])),
        'Álbumes por década',
      );
      zoomValueAxis(
        makeChart(
          ExcelScript.ChartType.columnClustered,
          writeBlock(['Década', '3rd EYE SCORE medio'],
            decadas.map(d => [d, rd2(decadaMap[d].score / decadaMap[d].count)])),
          '3rd EYE SCORE medio por década',
        ),
        decadas.map(d => rd2(decadaMap[d].score / decadaMap[d].count)),
      );

      const yearMap: { [y: number]: number } = {};
      for (const a of albumsAno) yearMap[a.year] = (yearMap[a.year] || 0) + 1;
      const years = Object.keys(yearMap).map(s => Number(s)).sort((a, b) => a - b);
      makeChart(
        ExcelScript.ChartType.lineMarkers,
        writeBlock(['Año', 'Álbumes'], years.map(yr => [yr.toString(), yearMap[yr]])),
        'Álbumes por año de publicación',
      );

      const decadaDurMap: { [d: string]: { count: number; sum: number } } = {};
      for (const a of albumsAno) {
        if (a.durationMinutes <= 0) continue;
        const dec = `${Math.floor(a.year / 10) * 10}s`;
        if (!decadaDurMap[dec]) decadaDurMap[dec] = { count: 0, sum: 0 };
        decadaDurMap[dec].count++;
        decadaDurMap[dec].sum += a.durationMinutes;
      }
      const decadasDur = Object.keys(decadaDurMap).sort();
      if (decadasDur.length > 0) {
        zoomValueAxis(
          makeChart(
            ExcelScript.ChartType.columnClustered,
            writeBlock(['Década', 'Duración media (min)'],
              decadasDur.map(d => [d, Math.round(decadaDurMap[d].sum / decadaDurMap[d].count)])),
            'Duración media por década',
          ),
          decadasDur.map(d => Math.round(decadaDurMap[d].sum / decadaDurMap[d].count)),
        );
      }
    }

    // ---------- 7. Top 15 subgéneros por frecuencia ----------
    {
      const subCount: { [s: string]: number } = {};
      for (const a of albums) {
        if (!a.subgeneros) continue;
        for (const s of a.subgeneros.split(',').map(g => g.trim()).filter(g => g)) {
          subCount[s] = (subCount[s] || 0) + 1;
        }
      }
      const topSubs = Object.keys(subCount).sort((a, b) => subCount[b] - subCount[a]).slice(0, 15);
      // En barras horizontales Excel pinta el primero abajo: invertimos para que el mayor quede arriba.
      const subRows = topSubs.map(s => [s, subCount[s]] as (string | number)[]).reverse();
      makeChart(
        ExcelScript.ChartType.barClustered,
        writeBlock(['Subgénero', 'Álbumes'], subRows),
        'Top 15 subgéneros más frecuentes',
      );
    }

    // ---------- 8, 9, 10. Géneros padre ----------
    const parents = Object.keys(generosPadreMap);
    if (parents.length > 0) {
      const parentData = parents.map(p => {
        const lista = generosPadreMap[p];
        const listaConDur = lista.filter(a => a.durationMinutes > 0);
        const notasGenero: number[] = lista.flatMap(a => a.notaCancionesFull);
        return {
          nombre: p,
          count: lista.length,
          media: rd2(lista.reduce((s, a) => s + a.media, 0) / lista.length),
          score: rd2(lista.reduce((s, a) => s + a.thirdEyeScore, 0) / lista.length),
          avgDur: listaConDur.length > 0
            ? Math.round(listaConDur.reduce((s, a) => s + a.durationMinutes, 0) / listaConDur.length)
            : null as number | null,
          pct10: notasGenero.length > 0
            ? rd2(notasGenero.filter(v => v >= 10).length / notasGenero.length * 100)
            : 0,
          notas: notasGenero,
        };
      });

      const porCount = [...parentData].sort((a, b) => b.count - a.count);
      const pie = makeChart(
        ExcelScript.ChartType.pie,
        writeBlock(['Género padre', 'Álbumes'], porCount.map(p => [p.nombre, p.count])),
        'Reparto de álbumes por género padre',
        ExcelScript.ChartSeriesBy.columns,
        true,
      );
      if (pie) {
        const dl = pie.getDataLabels();
        dl.setShowPercentage(true);
        dl.setShowValue(false);
      }

      const porMedia = [...parentData].sort((a, b) => a.media - b.media); // asc → mayor arriba en barras
      zoomValueAxis(
        makeChart(
          ExcelScript.ChartType.barClustered,
          writeBlock(['Género padre', 'Media'], porMedia.map(p => [p.nombre, p.media])),
          'Media de notas por género padre',
        ),
        porMedia.map(p => p.media),
      );

      const porScore = [...parentData].sort((a, b) => a.score - b.score);
      zoomValueAxis(
        makeChart(
          ExcelScript.ChartType.barClustered,
          writeBlock(['Género padre', '3rd EYE SCORE'], porScore.map(p => [p.nombre, p.score])),
          '3rd EYE SCORE medio por género padre',
        ),
        porScore.map(p => p.score),
      );

      const porDuracionGenero = parentData
        .filter((p): p is typeof p & { avgDur: number } => p.avgDur !== null)
        .sort((a, b) => a.avgDur - b.avgDur);
      if (porDuracionGenero.length > 0) {
        zoomValueAxis(
          makeChart(
            ExcelScript.ChartType.barClustered,
            writeBlock(['Género padre', 'Duración media (min)'], porDuracionGenero.map(p => [p.nombre, p.avgDur])),
            'Duración media por género padre',
          ),
          porDuracionGenero.map(p => p.avgDur),
        );
      }

      // % de canciones sobresalientes (≥10) por género. La media esconde esto:
      // un género puede tener media discreta y aun así concentrar temazos.
      const porPct10 = [...parentData].sort((a, b) => a.pct10 - b.pct10);
      zoomValueAxis(
        makeChart(
          ExcelScript.ChartType.barClustered,
          writeBlock(['Género padre', '% notas ≥10'], porPct10.map(p => [p.nombre, p.pct10])),
          '% de canciones con nota ≥10 por género padre',
        ),
        porPct10.map(p => p.pct10),
      );

      // Reparto de notas dentro de cada género (columnas 100% apiladas).
      // Cada columna suma 100%: se compara la FORMA de la distribución, no el volumen,
      // así un género con 40 álbumes y otro con 6 se pueden mirar de tú a tú.
      const cortes: number[] = [7, 8, 9, 10]; // fronteras entre tramos
      const tramos: string[] = ['< 7', '7 - 8', '8 - 9', '9 - 10', '≥ 10'];
      const generosReparto = [...parentData]
        .filter(p => p.notas.length > 0)
        .sort((a, b) => b.count - a.count)
        .slice(0, 12);

      const repartoRows: (string | number)[][] = [];
      for (const p of generosReparto) {
        const conteo: number[] = new Array(tramos.length).fill(0);
        for (const v of p.notas) {
          let idx = 0;
          while (idx < cortes.length && v >= cortes[idx]) idx++;
          conteo[idx]++;
        }
        const fila: (string | number)[] = [p.nombre];
        for (const c of conteo) fila.push(c);
        repartoRows.push(fila);
      }

      if (repartoRows.length > 0) {
        const cabeceraReparto: string[] = ['Género padre'];
        for (const t of tramos) cabeceraReparto.push(t);
        makeChart(
          ExcelScript.ChartType.columnStacked100,
          writeBlock(cabeceraReparto, repartoRows),
          'Reparto de notas dentro de cada género padre',
          ExcelScript.ChartSeriesBy.columns,
          true,
        );
      }
    }

    // ---------- 11. Nº de géneros padre por álbum ----------
    {
      const npMap: { [n: number]: number } = {};
      let totalParents = 0;
      for (const a of albums) {
        const n = getGenerosPadre(a).length;
        npMap[n] = (npMap[n] || 0) + 1;
        totalParents += n;
      }
      const mediaPadres = rd2(totalParents / albums.length);
      const ns = Object.keys(npMap).map(s => Number(s)).sort((a, b) => a - b);
      makeChart(
        ExcelScript.ChartType.columnClustered,
        writeBlock(['Géneros padre', 'Álbumes'], ns.map(n => [`${n}`, npMap[n]])),
        `Nº de géneros padre por álbum (media ${mediaPadres})`,
      );
    }

    // ---------- 12. Media de nota según posición de la canción ----------
    {
      const posRows: (string | number)[][] = [];
      for (let i = 0; i < 100; i++) {
        const cnt = albums.filter(a => a.notaCancionesFull.length > i).length;
        if (cnt < 15) break;
        const notasN = albums.map(a => a.notaCancionesFull[i]).filter(n => n !== undefined);
        const mediaN = notasN.reduce((s, n) => s + n, 0) / notasN.length;
        posRows.push([`${i + 1}`, rd2(mediaN)]);
      }
      zoomValueAxis(
        makeChart(
          ExcelScript.ChartType.lineMarkers,
          writeBlock(['Nº de canción', 'Media'], posRows),
          'Media de nota según la posición de la canción',
        ),
        posRows.map(r => r[1] as number),
      );
    }

    // ---------- 13. Media de nota según % de avance del álbum ----------
    {
      const pctRows: (string | number)[][] = [];
      for (let p = 10; p <= 100; p += 10) {
        const notasP = albums.map(a => {
          const need = Math.ceil(a.totalCanciones * p / 100);
          return a.notaCancionesFull.length >= need ? a.notaCancionesFull[need - 1] : null;
        }).filter(n => n !== null) as number[];
        if (notasP.length > 0) {
          pctRows.push([`${p}%`, rd2(notasP.reduce((s, n) => s + n, 0) / notasP.length)]);
        }
      }
      zoomValueAxis(
        makeChart(
          ExcelScript.ChartType.lineMarkers,
          writeBlock(['% del álbum', 'Media'], pctRows),
          'Media de nota según el % de avance del álbum',
        ),
        pctRows.map(r => r[1] as number),
      );
    }

    // ---------- 14. Histograma de 3rd EYE SCORE (álbumes) ----------
    function histograma(valores: number[], header: string, titulo: string): void {
      if (valores.length === 0) return;
      const sMin = Math.floor(Math.min(...valores) / 0.5) * 0.5;
      const sMax = Math.ceil(Math.max(...valores) / 0.5) * 0.5;
      const nb = Math.round((sMax - sMin) / 0.5) + 1;
      const sCounts: number[] = new Array(nb).fill(0);
      for (const v of valores) {
        let idx = Math.round((Math.floor(v / 0.5) * 0.5 - sMin) / 0.5);
        if (idx < 0) idx = 0; if (idx >= nb) idx = nb - 1;
        sCounts[idx]++;
      }
      const bins: (string | number)[][] = [];
      for (let i = 0; i < nb; i++) bins.push([(sMin + i * 0.5).toFixed(1), sCounts[i]]);
      makeChart(ExcelScript.ChartType.columnClustered, writeBlock([header, 'Álbumes'], bins), titulo);
    }
    histograma(albums.map(a => a.thirdEyeScore), '3rd EYE SCORE', 'Distribución de 3rd EYE SCORE (álbumes)');
    histograma(albums.map(a => a.media), 'Media', 'Distribución de la media por álbum');

    // ---------- 15. Histograma de duración de álbumes ----------
    {
      const albumsConDurHist = albums.filter(a => a.durationMinutes > 0);
      if (albumsConDurHist.length > 0) {
        const BIN = 5; // minutos por bin
        const durs = albumsConDurHist.map(a => a.durationMinutes);
        const dMin = Math.floor(Math.min(...durs) / BIN) * BIN;
        const dMax = Math.ceil(Math.max(...durs) / BIN) * BIN;
        const nb = Math.round((dMax - dMin) / BIN) + 1;
        const counts: number[] = new Array(nb).fill(0);
        for (const v of durs) {
          let idx = Math.floor((v - dMin) / BIN);
          if (idx < 0) idx = 0; if (idx >= nb) idx = nb - 1;
          counts[idx]++;
        }
        const bins: (string | number)[][] = [];
        for (let i = 0; i < nb; i++) bins.push([`${dMin + i * BIN}`, counts[i]]);
        makeChart(
          ExcelScript.ChartType.columnClustered,
          writeBlock(['Duración (min)', 'Álbumes'], bins),
          `Distribución de la duración de los álbumes (${albumsConDurHist.length} con dato)`,
        );
      }
    }

    // ---------- 16-19. Dispersiones contra el 3rd EYE SCORE ----------
    function scatter(
      puntos: [number, number][],
      headerX: string,
      titulo: string,
      headerY: string = '3rd EYE SCORE',
    ): void {
      if (puntos.length === 0) return;
      const rows = puntos.map(p => [p[0], p[1]] as (string | number)[]);
      const chart = makeChart(ExcelScript.ChartType.xyscatter, writeBlock([headerX, headerY], rows, false), titulo);
      // Sin esto la nube de puntos se apelotona en una esquina (eje Y desde 0, eje X desde 0)
      zoomScatterAxes(chart, puntos.map(p => p[0]), puntos.map(p => p[1]));
    }
    scatter(albumsAno.map(a => [a.year, a.thirdEyeScore]), 'Año', 'Año vs 3rd EYE SCORE');
    const albumsDur = albums.filter(a => a.durationMinutes > 0);
    scatter(albumsDur.map(a => [a.durationMinutes, a.thirdEyeScore]), 'Duración (min)', 'Duración vs 3rd EYE SCORE');
    scatter(albums.map(a => [a.totalCanciones, a.thirdEyeScore]), 'Nº canciones', 'Nº de canciones vs 3rd EYE SCORE');
    scatter(albums.map(a => [a.desviacionTipica, a.thirdEyeScore]), 'Desv. típica', 'Consistencia (desv. típica) vs 3rd EYE SCORE');

    // ---------- 19b. ¿Reseño música más antigua o más nueva según pasa el tiempo? ----------
    // X = fecha de review (año con decimales), Y = año de publicación del álbum.
    {
      const puntosExploracion: [number, number][] = albums
        .filter(a => a.year > 0 && a.dateOfReviewTimestamp > 0)
        .map(a => {
          const d = new Date(a.dateOfReviewTimestamp);
          const anoDecimal = d.getUTCFullYear() + (d.getUTCMonth() + (d.getUTCDate() - 1) / 31) / 12;
          return [round4(anoDecimal), a.year] as [number, number];
        });
      scatter(
        puntosExploracion,
        'Fecha de review',
        'Año del álbum vs fecha en que lo reseñé',
        'Año del álbum',
      );
    }

    // ---------- 19c. Correlaciones con el 3rd EYE SCORE ----------
    // La versión visual de la sección de correlaciones del Resumen.
    // Eje fijo −1..1: aquí el 0 SÍ significa algo (correlación nula), no se hace zoom.
    {
      const scoresCorr = albums.map(a => a.thirdEyeScore);
      const pares: [string, number][] = [
        ['Nº canciones', pearsonCorr(albums.map(a => a.totalCanciones), scoresCorr)],
        ['Interludios', pearsonCorr(albums.map(a => a.interludios), scoresCorr)],
        ['% interludios', pearsonCorr(albums.map(a => a.totalCanciones > 0 ? a.interludios / a.totalCanciones : 0), scoresCorr)],
        ['Desv. típica', pearsonCorr(albums.map(a => a.desviacionTipica), scoresCorr)],
        ['Notas ≥10', pearsonCorr(albums.map(a => a.notasMayoresIgual10), scoresCorr)],
      ];
      if (albumsAno.length >= 3) {
        pares.push(['Año', pearsonCorr(albumsAno.map(a => a.year), albumsAno.map(a => a.thirdEyeScore))]);
      }
      if (albumsDur.length >= 3) {
        pares.push(['Duración', pearsonCorr(albumsDur.map(a => a.durationMinutes), albumsDur.map(a => a.thirdEyeScore))]);
      }
      const paresOrdenados = pares.slice().sort((a, b) => a[1] - b[1]); // asc → la más positiva arriba
      const chartCorr = makeChart(
        ExcelScript.ChartType.barClustered,
        writeBlock(['Variable', 'r'], paresOrdenados.map(p => [p[0], p[1]] as (string | number)[])),
        'Correlación de cada variable con el 3rd EYE SCORE',
      );
      if (chartCorr) {
        const ejeCorr = chartCorr.getAxes().getValueAxis();
        ejeCorr.setMinimum(-1);
        ejeCorr.setMaximum(1);
        ejeCorr.setMajorUnit(0.25);
      }
    }

    // ---------- 20. Top 15 álbumes por 3rd EYE SCORE ----------
    {
      const top15 = albums.slice().sort((a, b) => b.thirdEyeScore - a.thirdEyeScore).slice(0, 15);
      const rows = top15.map(a => [`${a.artista} - ${a.album}`, a.thirdEyeScore] as (string | number)[]).reverse();
      zoomValueAxis(
        makeChart(ExcelScript.ChartType.barClustered, writeBlock(['Álbum', '3rd EYE SCORE'], rows),
          'Top 15 álbumes por 3rd EYE SCORE'),
        top15.map(a => a.thirdEyeScore),
      );
    }

    // ---------- 20b. Top 15 álbumes más largos ----------
    {
      const albumsConDurTop = albums.filter(a => a.durationMinutes > 0);
      const top15Dur = albumsConDurTop.slice().sort((a, b) => b.durationMinutes - a.durationMinutes).slice(0, 15);
      if (top15Dur.length > 0) {
        const rows = top15Dur
          .map(a => [`${a.artista} - ${a.album} (${minutesToDisplay(a.durationMinutes)})`, a.durationMinutes] as (string | number)[])
          .reverse();
        zoomValueAxis(
          makeChart(ExcelScript.ChartType.barClustered, writeBlock(['Álbum', 'Duración (min)'], rows),
            'Top 15 álbumes más largos'),
          top15Dur.map(a => a.durationMinutes),
        );
      }
    }

    // ---------- 21 & 22. Artistas con varios álbumes ----------
    {
      // Mapa artista→álbumes reconstruido desde los álbumes computables,
      // para que los especiales no inflen los conteos ni las medias.
      const artistasMap: { [artista: string]: AlbumInfo[] } = {};
      for (const a of albums) {
        if (!artistasMap[a.artista]) artistasMap[a.artista] = [];
        artistasMap[a.artista].push(a);
      }
      const repe = Object.keys(artistasMap).filter(a => artistasMap[a].length > 1);
      if (repe.length > 0) {
        const porMedia = repe
          .map(a => ({
            art: a,
            n: artistasMap[a].length,
            media: rd2(artistasMap[a].reduce((s, x) => s + x.media, 0) / artistasMap[a].length),
          }))
          .sort((x, y) => y.media - x.media)
          .slice(0, 15);
        zoomValueAxis(
          makeChart(
            ExcelScript.ChartType.barClustered,
            writeBlock(['Artista', 'Media'],
              porMedia.map(r => [`${r.art} (${r.n})`, r.media] as (string | number)[]).reverse()),
            'Top 15 artistas (≥2 álbumes) por media',
          ),
          porMedia.map(r => r.media),
        );

        const porScoreArtista = repe
          .map(a => ({
            art: a,
            n: artistasMap[a].length,
            score: rd2(artistasMap[a].reduce((s, x) => s + x.thirdEyeScore, 0) / artistasMap[a].length),
          }))
          .sort((x, y) => y.score - x.score)
          .slice(0, 15);
        zoomValueAxis(
          makeChart(
            ExcelScript.ChartType.barClustered,
            writeBlock(['Artista', '3rd EYE SCORE'],
              porScoreArtista.map(r => [`${r.art} (${r.n})`, r.score] as (string | number)[]).reverse()),
            'Top 15 artistas (≥2 álbumes) por 3rd EYE SCORE',
          ),
          porScoreArtista.map(r => r.score),
        );

        const porCount = repe
          .map(a => ({ art: a, n: artistasMap[a].length }))
          .sort((x, y) => y.n - x.n)
          .slice(0, 15);
        makeChart(
          ExcelScript.ChartType.barClustered,
          writeBlock(['Artista', 'Álbumes'],
            porCount.map(r => [r.art, r.n] as (string | number)[]).reverse()),
          'Top 15 artistas por nº de álbumes',
        );

        const porDuracionArtista = repe
          .map(a => {
            const withDur = artistasMap[a].filter(x => x.durationMinutes > 0);
            return {
              art: a,
              avgDur: withDur.length > 0
                ? Math.round(withDur.reduce((s, x) => s + x.durationMinutes, 0) / withDur.length)
                : null as number | null,
            };
          })
          .filter((r): r is { art: string; avgDur: number } => r.avgDur !== null)
          .sort((x, y) => y.avgDur - x.avgDur)
          .slice(0, 15);
        if (porDuracionArtista.length > 0) {
          zoomValueAxis(
            makeChart(
              ExcelScript.ChartType.barClustered,
              writeBlock(['Artista', 'Duración media (min)'],
                porDuracionArtista.map(r => [`${r.art} (${minutesToDisplay(r.avgDur)})`, r.avgDur] as (string | number)[]).reverse()),
              'Top 15 artistas (≥2 álbumes) por duración media',
            ),
            porDuracionArtista.map(r => r.avgDur),
          );
        }
      }
    }

    console.log(`Hoja "Graficos" regenerada con ${chartIndex} gráficos.`);
  }
  renderGraficos(albumsComp, todasLasNotasComp, generosPadreMapComp);

  // =================== VACÍA LAS LÍNEAS DE INFO APLICADAS ===================
  // Al final del todo: si el script falla antes, la línea sigue en su celda y no se pierde.
  for (const info of lineasInfo) {
    usedRange.getCell(info.fila, info.columna).clear(ExcelScript.ClearApplyTo.contents);
  }
  if (lineasInfo.length > 0) console.log(`Vaciadas ${lineasInfo.length} líneas de info en "Albums".`);
}
