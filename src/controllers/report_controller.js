import xlsx from 'xlsx';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const rulesPath = path.join(__dirname, '../config/rules.json');
const rulesJSON = JSON.parse(fs.readFileSync(rulesPath, 'utf-8'));

// Si una condición tiene error de sintaxis, no tumba el servidor:
// la regla queda marcada y se reporta como "regla con error".
const motorDeReglas = rulesJSON.reglas_diagnostico.map(regla => {
    let evaluar;
    try {
        evaluar = new Function('row', `return ${regla.condicion};`);
    } catch (err) {
        console.error(`[reglas] Condición inválida en ${regla.id}:`, err.message);
        evaluar = () => { throw err; };
    }
    return { ...regla, evaluar };
});

/* ------------------------------ Utilidades ------------------------------ */

// Lectura de voltaje: acepta "12.4V", "12.4", 12.4. Devuelve null si no hay lectura ("-", vacío, inválido).
const leerVoltaje = (valor) => {
    if (valor === null || valor === undefined) return null;
    if (typeof valor === 'number') return Number.isFinite(valor) ? valor : null;
    const limpio = String(valor).replace(/v/i, '').trim();
    if (limpio === '' || limpio === '-') return null;
    const num = parseFloat(limpio);
    return Number.isNaN(num) ? null : num;
};

// Las reglas trabajan con 0 cuando no hay lectura
const parseVoltaje = (valor) => leerVoltaje(valor) ?? 0;

const campoVoltaje = (row) => row['Bateria Vehiculo'] ?? row['Voltaje Bateria'] ?? row['Bateria'];

const sanitizarFila = (row) => ({ ...row, Voltaje_Parseado: parseVoltaje(campoVoltaje(row)) });

/* ---------------------- Serie de voltaje para el gráfico ---------------------- */

const MAX_PUNTOS_SERIE = 1500;

// Para hojas muy grandes: por cada tramo conserva el punto sin lectura y el de voltaje mínimo,
// así no se pierden ni los cortes ni las caídas.
const reducirSerie = (serie) => {
    if (serie.length <= MAX_PUNTOS_SERIE) return serie;
    const paso = Math.ceil(serie.length / MAX_PUNTOS_SERIE);
    const reducida = [];
    for (let i = 0; i < serie.length; i += paso) {
        const tramo = serie.slice(i, i + paso);
        const elegidos = new Set();
        const sinLectura = tramo.find(p => p.v === null);
        if (sinLectura) elegidos.add(sinLectura);
        const conLectura = tramo.filter(p => p.v !== null);
        if (conLectura.length) elegidos.add(conLectura.reduce((min, p) => (p.v < min.v ? p : min)));
        reducida.push(...[...elegidos].sort((a, b) => a.fila - b.fila));
    }
    return reducida;
};

const construirVoltaje = (serie) => {
    const lecturas = serie.filter(p => p.v !== null).map(p => p.v);
    return {
        serie: reducirSerie(serie),
        minimo: lecturas.length ? lecturas.reduce((a, b) => Math.min(a, b)) : null,
        maximo: lecturas.length ? lecturas.reduce((a, b) => Math.max(a, b)) : null,
        sinLectura: serie.length - lecturas.length,
        total: serie.length,
        reducida: serie.length > MAX_PUNTOS_SERIE
    };
};

// Quita tildes y pasa a minúsculas para comparar nombres de forma estable.
const normalizar = (texto) =>
    String(texto || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();

// FIX: antes `includes('can')` marcaba como candado a "Scania", "Volcán", "Cantera"...
// Ahora se busca la palabra completa.
const detectarCandado = (nombre) => /\b(candado|can)\b/.test(normalizar(nombre));

// Convierte "2026/09/20" + "00:03:28" a milisegundos (UTC). Devuelve null si no se puede.
const aTimestamp = (fecha, hora) => {
    const f = String(fecha ?? '').match(/(\d{4})[/-](\d{1,2})[/-](\d{1,2})/);
    const h = String(hora ?? '').match(/(\d{1,2}):(\d{2})(?::(\d{2}))?/);
    if (!f || !h) return null;
    return Date.UTC(+f[1], +f[2] - 1, +f[3], +h[1], +h[2], +(h[3] || 0));
};

const duracionEnMinutos = (inicioMs, finMs) =>
    inicioMs === null || finMs === null ? null : Math.round((finMs - inicioMs) / 60000);

/* ------------------------------ Controlador ----------------------------- */

export const processReport = (req, res) => {
    try {
        if (!req.file) {
            return res.status(400).json({ error: "Por favor, adjunta un archivo de reporte." });
        }

        const workbook = xlsx.read(req.file.buffer, { type: 'buffer' });

        const informacionVehiculo = {};

        workbook.SheetNames.forEach(sheetName => {
            if (!sheetName.toLowerCase().includes('informaci')) return;
            const rawInfo = xlsx.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1 });
            rawInfo.forEach(fila => {
                if (fila.length >= 2 && fila[0] && fila[1]) {
                    informacionVehiculo[String(fila[0]).trim()] = fila[1];
                }
            });
        });

        const esCandado = detectarCandado(informacionVehiculo['Nombre']);

        const reglasAplicables = motorDeReglas.filter(
            regla => !(regla.exclusivoCandado && !esCandado)
        );

        const diagnosticoPorHoja = [];
        const todosLosEventos = [];
        // Reglas que fallaron al evaluarse: id -> { nombre, mensaje, ocurrencias }
        const erroresDeReglas = new Map();

        workbook.SheetNames.forEach(sheetName => {
            if (sheetName.toLowerCase().includes('informaci')) return;

            const worksheet = workbook.Sheets[sheetName];

            // FIX: detectamos la fila de encabezados en vez de asumir que es la 1
            const filasCrudas = xlsx.utils.sheet_to_json(worksheet, { header: 1, defval: null });
            let filaEncabezado = filasCrudas.findIndex(f =>
                f.some(c => typeof c === 'string' && /^(fecha|hora)$/i.test(c.trim()))
            );
            if (filaEncabezado < 0) filaEncabezado = 0;

            const data = xlsx.utils.sheet_to_json(worksheet, { defval: null, range: filaEncabezado });
            if (data.length === 0) return;

            const eventosDeHoja = [];
            // regla.id -> { evento, ultimoIdx } para encadenar registros consecutivos
            const eventoAbierto = new Map();
            let incidencias = 0;
            const hayVoltaje = data.some(r => campoVoltaje(r) != null);
            const serieVoltaje = [];

            data.forEach((row, idx) => {
                // FIX: __rowNum__ es la fila real del Excel (base 0), aunque haya filas en blanco
                const filaExcel = (row.__rowNum__ ?? (filaEncabezado + 1 + idx)) + 1;
                const rowSanitizada = sanitizarFila(row);
                const timestamp = aTimestamp(row['Fecha'], row['Hora']);
                const fechaYHora = `${row['Fecha'] || 'N/A'} ${row['Hora'] || 'N/A'}`;

                if (hayVoltaje) {
                    serieVoltaje.push({ fila: filaExcel, fechaYHora, v: leerVoltaje(campoVoltaje(row)) });
                }

                reglasAplicables.forEach(regla => {
                    let dispara = false;
                    try {
                        dispara = Boolean(regla.evaluar(rowSanitizada));
                    } catch (err) {
                        // FIX: antes el catch estaba vacío y el fallo pasaba desapercibido
                        const previo = erroresDeReglas.get(regla.id);
                        if (previo) previo.ocurrencias++;
                        else {
                            erroresDeReglas.set(regla.id, {
                                id: regla.id,
                                nombre: regla.nombre,
                                mensaje: err.message,
                                ocurrencias: 1
                            });
                            console.warn(`[reglas] Falló "${regla.id}":`, err.message);
                        }
                        return;
                    }
                    if (!dispara) return;

                    incidencias++;
                    const abierto = eventoAbierto.get(regla.id);

                    if (abierto && abierto.ultimoIdx === idx - 1) {
                        // Continúa el mismo evento
                        const ev = abierto.evento;
                        ev.filaFin = filaExcel;
                        ev.fin = fechaYHora;
                        ev.registros++;
                        ev.filas.push({ filaExcel, fechaYHora });
                        ev.finMs = timestamp;
                        abierto.ultimoIdx = idx;
                    } else {
                        const evento = {
                            reglaId: regla.id,
                            errorDetectado: regla.nombre,
                            severidad: regla.severidad,
                            sugerencia: regla.sugerencia,
                            filaInicio: filaExcel,
                            filaFin: filaExcel,
                            inicio: fechaYHora,
                            fin: fechaYHora,
                            registros: 1,
                            filas: [{ filaExcel, fechaYHora }],
                            inicioMs: timestamp,
                            finMs: timestamp
                        };
                        eventosDeHoja.push(evento);
                        eventoAbierto.set(regla.id, { evento, ultimoIdx: idx });
                    }
                });
            });

            // Calculamos duración y limpiamos campos internos
            eventosDeHoja.forEach(ev => {
                ev.duracionMin = duracionEnMinutos(ev.inicioMs, ev.finMs);
                delete ev.inicioMs;
                delete ev.finMs;
            });

            todosLosEventos.push(...eventosDeHoja);

            diagnosticoPorHoja.push({
                hojaAnalizada: sheetName,
                totalRegistrosEvaluados: data.length,
                incidenciasEncontradas: incidencias,
                totalEventos: eventosDeHoja.length,
                eventos: eventosDeHoja,
                voltaje: hayVoltaje ? construirVoltaje(serieVoltaje) : null
            });
        });

        // Nivel de urgencia según la severidad máxima encontrada
        let nivelUrgencia = "NINGUNA - Vehículo Óptimo";
        const severidades = todosLosEventos.map(e => e.severidad.toLowerCase());

        if (severidades.includes('crítica')) {
            nivelUrgencia = "ALTA / INMEDIATA (Riesgo de pérdida de rastreo)";
        } else if (severidades.includes('alta')) {
            nivelUrgencia = "MEDIA (Programar chequeo preventivo)";
        } else if (severidades.includes('media') || severidades.includes('baja')) {
            nivelUrgencia = "BAJA (Revisión de rutina)";
        }

        const causasRaiz = [...new Set(todosLosEventos.map(e => e.sugerencia))];
        const totalIncidencias = todosLosEventos.reduce((acc, e) => acc + e.registros, 0);

        return res.json({
            estado: "Diagnóstico completado",
            informeProfesional: {
                vehiculo: {
                    nombre: informacionVehiculo['Nombre'] || "Desconocido",
                    placas: informacionVehiculo['Placas'] || "Desconocidas",
                    grupo: informacionVehiculo['Grupo'] || "N/A",
                    esCandado,
                    detallesTecnicos: informacionVehiculo
                },
                resumenEjecutivo: {
                    totalIncidencias,                    // registros afectados
                    totalEventos: todosLosEventos.length, // fallos agrupados
                    nivelUrgencia,
                    causasRaizSugeridas: causasRaiz
                },
                reglasConError: [...erroresDeReglas.values()]
            },
            detallesTecnicos: diagnosticoPorHoja
        });

    } catch (error) {
        console.error("Error procesando el archivo:", error);
        return res.status(500).json({ error: "Error interno al procesar el diagnóstico." });
    }
};