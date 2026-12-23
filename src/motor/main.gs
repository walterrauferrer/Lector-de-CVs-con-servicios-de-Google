/**
 * =================================================================
 * CONFIGURACIÓN DEL MOTOR (VERSIÓN STANDALONE PARA APPSHEET)
 * =================================================================
 */
const CONFIG = {
    ID_PLANILLA: "REEMPLAZAR_CON_ID_DE_TU_PLANILLA", // ID de tu Google Sheet (o configuralo en Propiedades del Script como ID_PLANILLA)
    HOJA_ENTRADA: "Entrada",
    HOJA_DESTINO: "Base de Datos",
    HOJA_APP_BUSQUEDAS: "App_Busqueda",
    HOJA_APP_RESULTADOS: "App_Resultados",
    CARPETA_CVS: "CVs_AppSheet",   // Carpeta de Drive donde se organizan los CVs de AppSheet
    LOTE_SIZE: 50,
    MODELO: "gemini-3.1-flash-lite",
    MODELO_EMBEDDING: "gemini-embedding-2-preview",
    PAUSA_MS: 500,
    TIEMPO_MAX_MS: 300000,
    MAX_TEXTO: 15000,
    MAX_CACHE: 500,
    MAX_RESULTADOS: 50
};

const CRITERIOS = {
    "Nombre": "Solo nombres completos",
    "Apellido": "Apellidos completos",
    "DNI": "Documento de identidad, si está disponible, sin espacios, puntos, comas, guiones u otros caracteres especiales",
    "Fecha_Nacimiento": "Fecha de nacimiento (formato DD/MM/AAAA)",
    "Edad": "Calcula la edad exacta basándote en la fecha de nacimiento y comparándola con la fecha actual, si no tiene fecha de nacimiento dejá en blanco.",
    "Sexo_Genero": "Género o sexo, si no está explícito intenta deducirlo por el nombre",
    "Telefono": "Teléfono completo con código de país si está disponible, sin espacios, + u otros símbolos",
    "Email": "Correo electrónico",
    "Localidad": "Dirección de calle exacta con Ciudad y Provincia de residencia, separado por comas (ej: 'Av. Siempreviva 742, Ciudad Ejemplo, Provincia Ejemplo').",
    "Maximo_Estudio": "Nivel educativo más alto alcanzado (ej: 'Universitario Completo', 'Terciario Incompleto'). Solo el nivel, sin agregar explicaciones.",
    "Estudios_Detalle": "Lista de títulos de nivel superior. REGLAS ESTRICTAS: 1. Omitir secundaria/bachillerato. 2. Omitir nombres de instituciones educativas y estado de la cursada. 3. Extraer ÚNICAMENTE el nombre limpio de las carreras, profesorados o diplomaturas, separados por comas.",
    "Cursos": "Lista de certificaciones o cursos adicionales relevantes. REGLA ESTRICTA: Extraer solo el nombre técnico del curso separado por comas (ej: 'Curso de Python, Certificación AWS'). Omitir el nombre de las plataformas (ej: Coursera, Udemy) y las fechas.",
    "Habilidades_Duras": "Lista de herramientas técnicas, lenguajes, software o metodologías. REGLA ESTRICTA: Formato de lista separada por comas (ej: 'SQL, Python, Excel, SAP'). Omitir descripciones de nivel (no poner 'avanzado' ni 'básico') y no usar viñetas.",
    "Habilidades_Blandas": "Lista de aptitudes interpersonales o gerenciales concretas (ej: 'Liderazgo de equipos, Negociación, Oratoria'). Separadas por comas. Omitir frases largas o explicaciones.",
    "Idiomas": "Lista de idiomas que domina el candidato, separados por comas (ej: 'Español, Inglés, Portugués'), si están disponibles",
    "Experiencia_Anios": "Cantidad total estimada de años de experiencia laboral (solo el número entero, redondear para arriba). Si no se puede determinar, poner null.",
    "Ultimo_Puesto": "Nombre exacto del cargo principal más reciente y rubro. REGLA ESTRICTA: Formato 'Cargo en Industria' (ej: 'Analista de Datos en Sector Público'). Sin fechas ni descripciones de tareas de ese puesto.",
    "Resumen_Corto": "Resumen técnico ultra-denso (máximo 3 líneas). REGLAS ESTRICTAS: 1. Debe empezar nombrando el Rol o Cargo Principal exacto del candidato (ej: 'Analista de Datos', 'Desarrollador Java'). 2. Incluir los años totales de experiencia si figuran. 3. Listar las tecnologías, herramientas (Hard Skills) y el sector industrial de forma directa. 4. ESTÁ ESTRICTAMENTE PROHIBIDO usar adjetivos de relleno (ej: proactivo, dinámico, responsable, apasionado) o escribir en primera persona. Solo hechos concretos."
};

/**
 * NOTA: El menú se maneja desde conector.gs en la hoja de cálculo.
 * Esta función queda como referencia pero no se ejecuta automáticamente
 * desde un script standalone/biblioteca.
 */
function onOpen() {
    SpreadsheetApp.getUi()
        .createMenu('🤖 ANALIZADOR IA')
        .addItem('▶️ Procesar Lote (50 CVs)', 'ejecutarAnalisis')
        .addItem('🔄 Reintentar CVs Fallidos', 'reintentarFallidos')
        .addItem('🔎 Buscar Candidatos', 'ejecutarBusqueda')
        .addSeparator()
        .addItem('⏰ Activar Procesamiento Continuo', 'activarProcesoContinuo')
        .addItem('🛑 Detener Procesamiento Continuo', 'detenerProcesoContinuo')
        .addSeparator()
        .addItem('🗑️ Limpiar Estados y Reiniciar', 'resetearTodo')
        .addToUi();
    asegurarHeaders();
}

/**
 * =================================================================
 * FUNCIONES AUXILIARES
 * =================================================================
 */

/**
 * Genera un ID corto (8 caracteres hex) compatible con AppSheet.
 */
function generarId() {
    return Utilities.getUuid().replace(/-/g, '').substring(0, 8);
}

/**
 * Abre la planilla de Google Sheets configurada.
 * Prioriza la propiedad del script 'ID_PLANILLA'; si no existe, usa CONFIG.ID_PLANILLA.
 */
function obtenerPlanilla() {
    const idProp = PropertiesService.getScriptProperties().getProperty('ID_PLANILLA');
    const idPlanilla = (idProp && idProp.trim()) ? idProp.trim() : String(CONFIG.ID_PLANILLA || "").trim();
    if (!idPlanilla || idPlanilla === "REEMPLAZAR_CON_ID_DE_TU_PLANILLA") {
        throw new Error("Falta configurar el ID de la planilla. Definilo en CONFIG.ID_PLANILLA o en Propiedades del Script ('ID_PLANILLA').");
    }
    return SpreadsheetApp.openById(idPlanilla);
}

/**
 * Obtiene la API key de Gemini desde las Propiedades del Script.
 */
function obtenerApiKey() {
    const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
    if (!apiKey || !apiKey.trim()) {
        throw new Error("Falta configurar 'GEMINI_API_KEY' en las Propiedades del Script.");
    }
    return apiKey.trim();
}

/**
 * Obtiene o crea la carpeta de CVs en Drive.
 * Cachea el ID en Script Properties para no buscar cada vez.
 */
function obtenerOCrearCarpetaCVs() {
    const props = PropertiesService.getScriptProperties();
    const idCarpeta = props.getProperty('ID_CARPETA_CVS');

    if (idCarpeta) {
        try {
            return DriveApp.getFolderById(idCarpeta);
        } catch (e) {
            console.warn("Carpeta CVs no encontrada por ID, rebuscando...");
        }
    }

    const carpetas = DriveApp.getFoldersByName(CONFIG.CARPETA_CVS);
    if (carpetas.hasNext()) {
        const carpeta = carpetas.next();
        props.setProperty('ID_CARPETA_CVS', carpeta.getId());
        return carpeta;
    }

    const nuevaCarpeta = DriveApp.createFolder(CONFIG.CARPETA_CVS);
    props.setProperty('ID_CARPETA_CVS', nuevaCarpeta.getId());
    console.log("📁 Carpeta creada: " + CONFIG.CARPETA_CVS + " (ID: " + nuevaCarpeta.getId() + ")");
    return nuevaCarpeta;
}

function obtenerUrlsExistentes(hojaDestino) {
    const urls = new Set();
    if (hojaDestino.getLastRow() < 2) return urls;
    const headers = hojaDestino.getRange(1, 1, 1, hojaDestino.getLastColumn()).getValues()[0];
    const idxLink = headers.indexOf("Link_Original");
    if (idxLink === -1) return urls;
    const datos = hojaDestino.getRange(2, idxLink + 1, hojaDestino.getLastRow() - 1, 1).getValues();
    datos.forEach(function (fila) {
        if (fila[0]) urls.add(String(fila[0]).trim());
    });
    return urls;
}

function validarRespuestaGemini(obj) {
    const resultado = {};
    for (const key of Object.keys(CRITERIOS)) {
        if (obj.hasOwnProperty(key) && obj[key] !== undefined && obj[key] !== "undefined") {
            resultado[key] = typeof obj[key] === 'string' ? obj[key].trim() : obj[key];
        } else {
            resultado[key] = null;
        }
    }
    if (resultado["Telefono"]) {
        resultado["Telefono"] = normalizarTelefono(resultado["Telefono"]);
    }
    return resultado;
}

function fetchConReintentos(url, options, maxIntentos) {
    maxIntentos = maxIntentos || 3;
    for (var intento = 1; intento <= maxIntentos; intento++) {
        var opts = {};
        for (var k in options) { opts[k] = options[k]; }
        opts.muteHttpExceptions = true;
        var res = UrlFetchApp.fetch(url, opts);
        var code = res.getResponseCode();
        if (code === 200) return res;
        if ((code === 429 || code === 503) && intento < maxIntentos) {
            var espera = Math.pow(2, intento) * 1000;
            console.warn("API retornó " + code + ". Esperando " + espera + "ms (intento " + intento + "/" + maxIntentos + ")");
            Utilities.sleep(espera);
            continue;
        }
        throw new Error("API Error " + code + ": " + res.getContentText().substring(0, 200));
    }
    throw new Error("API no respondió correctamente tras " + maxIntentos + " intentos");
}

function asegurarHeaders() {
    const ss = obtenerPlanilla();
    const hojaEntrada = ss.getSheetByName(CONFIG.HOJA_ENTRADA);
    if (hojaEntrada) {
        // Obtenemos o fijamos los headers si la primera fila está vacía o incompleta
        const currentA1 = hojaEntrada.getRange("A1").getValue();
        if (!currentA1 || currentA1 === "Link al CV") { // Si está vacía o tiene el formato viejo
            hojaEntrada.getRange(1, 1, 1, 6).setValues([[
                "ID", "Link al CV", "Archivo_Local", "Estado", "Fecha_Procesado", "Resultado_Resumen"
            ]]);
        }
        // Asegurar que Resultado_Resumen exista incluso si los otros headers ya están
        if (hojaEntrada.getLastColumn() > 0) {
            const headers = hojaEntrada.getRange(1, 1, 1, hojaEntrada.getLastColumn()).getValues()[0];
            if (headers.indexOf("Resultado_Resumen") === -1) {
                hojaEntrada.getRange(1, headers.length + 1).setValue("Resultado_Resumen");
            }
        }
    }
}

function colorearEstado(hoja, fila, estado) {
    var estadoStr = String(estado || "");
    var color = null;
    if (estadoStr === "OK") color = "#e6f4ea";
    else if (estadoStr === "DUPLICADO") color = "#fef7e0";
    else if (estadoStr.startsWith("FATAL")) color = "#fce8e6";
    else if (estadoStr.startsWith("ERROR")) color = "#fef3e0";
    if (color) {
        var totalCols = Math.min(hoja.getLastColumn(), 7);
        if (totalCols > 0) {
            hoja.getRange(fila, 1, 1, totalCols).setBackground(color);
        }
    }
}

function normalizarTelefono(tel) {
    if (!tel || tel === "null" || String(tel).trim() === "") return null;
    tel = String(tel).trim();
    tel = tel.replace(/\(\+\)/g, '+');
    tel = tel.replace(/\(\+(\d)/g, '+$1');
    tel = tel.replace(/\s+/g, ' ');
    return tel;
}

function registrarLog(datos, ss) {
    ss = ss || obtenerPlanilla();
    var hojaLog = ss.getSheetByName("Log_Ejecuciones");
    if (!hojaLog) {
        hojaLog = ss.insertSheet("Log_Ejecuciones");
        hojaLog.appendRow(["Fecha", "Tipo", "Procesados", "Errores", "Duplicados", "Tiempo_Seg", "Detalle"]);
        hojaLog.hideSheet();
    }
    hojaLog.appendRow([
        new Date(),
        datos.tipo || "Análisis",
        datos.procesados || 0,
        datos.errores || 0,
        datos.duplicados || 0,
        datos.tiempoSeg || 0,
        datos.detalle || ""
    ]);
}

/**
 * =================================================================
 * MOTOR PRINCIPAL DE ANÁLISIS
 * =================================================================
 */
function ejecutarAnalisis() {
    const startTime = Date.now();
    const ss = obtenerPlanilla();
    const hojaEntrada = ss.getSheetByName(CONFIG.HOJA_ENTRADA);
    const hojaDestino = ss.getSheetByName(CONFIG.HOJA_DESTINO);

    if (!hojaEntrada || !hojaDestino) {
        console.error("Error: Revisa los nombres de las pestañas.");
        return;
    }

    // Guardia: hoja vacía
    if (hojaEntrada.getLastRow() < 2) {
        console.log("No hay datos para procesar.");
        return;
    }

    const urlsExistentes = obtenerUrlsExistentes(hojaDestino);
    const urlsVistaEnLote = new Set();

    // --- LECTURA DINÁMICA DE COLUMNAS ---
    const headersEntrada = hojaEntrada.getRange(1, 1, 1, hojaEntrada.getLastColumn()).getValues()[0];
    const datosEntrada = hojaEntrada.getRange(2, 1, hojaEntrada.getLastRow() - 1, hojaEntrada.getLastColumn()).getValues();

    const idxId = headersEntrada.indexOf("ID");
    const idxEst = headersEntrada.indexOf("Estado");
    const idxLink = headersEntrada.indexOf("Link al CV");
    const idxArch = headersEntrada.indexOf("Archivo_Local");
    const idxFecha = headersEntrada.indexOf("Fecha_Procesado");

    // El indicador de progreso lo ponemos al final de todo para no pisar columnas nuevas
    const colIndicador = 7;

    let totalPendientes = 0;
    const urlsContadas = new Set();

    // Contamos pendientes revisando si hay archivo local o link
    for (let i = 0; i < datosEntrada.length; i++) {
        const est = idxEst !== -1 ? String(datosEntrada[i][idxEst]) : "";
        const link = idxLink !== -1 ? String(datosEntrada[i][idxLink]).trim() : "";
        const arch = idxArch !== -1 ? String(datosEntrada[i][idxArch]).trim() : "";

        const urlItem = arch ? arch : link; // Prioriza el archivo de AppSheet si existe

        if (urlItem && est !== "OK" && !est.startsWith("FATAL") && !est.startsWith("DUPLICADO") && !est.startsWith("ERROR")) {
            if (!urlsExistentes.has(urlItem) && !urlsContadas.has(urlItem)) {
                urlsContadas.add(urlItem);
                totalPendientes++;
            }
        }
    }
    const totalLote = Math.min(totalPendientes, CONFIG.LOTE_SIZE);
    let procesados = 0;
    let contErrores = 0;
    let contDuplicados = 0;
    let tiempoLimiteAlcanzado = false;

    console.log("--- INICIANDO LOTE ---");
    console.log("URLs ya en BD: " + urlsExistentes.size + " | Pendientes: " + totalLote);

    for (let i = 0; i < datosEntrada.length; i++) {
        if (procesados >= CONFIG.LOTE_SIZE) break;

        if (Date.now() - startTime > CONFIG.TIEMPO_MAX_MS) {
            console.warn("⚠️ Tiempo límite alcanzado. Pausando lote para continuar en la próxima ejecución.");
            tiempoLimiteAlcanzado = true;
            break;
        }

        const est = idxEst !== -1 ? String(datosEntrada[i][idxEst]) : "";
        const link = idxLink !== -1 ? String(datosEntrada[i][idxLink]).trim() : "";
        const arch = idxArch !== -1 ? String(datosEntrada[i][idxArch]).trim() : "";

        const esArchivoAppSheet = arch && arch !== "";
        const url = esArchivoAppSheet ? arch : link;
        const urlNorm = url ? String(url).trim() : "";

        if (urlNorm && urlsExistentes.has(urlNorm)) {
            if (est !== "OK" && est !== "DUPLICADO") {
                if (idxEst !== -1) hojaEntrada.getRange(i + 2, idxEst + 1).setValue("DUPLICADO");
                colorearEstado(hojaEntrada, i + 2, "DUPLICADO");
                contDuplicados++;
            }
            continue;
        }

        if (urlNorm && urlsVistaEnLote.has(urlNorm)) {
            if (est !== "DUPLICADO") {
                if (idxEst !== -1) hojaEntrada.getRange(i + 2, idxEst + 1).setValue("DUPLICADO");
                colorearEstado(hojaEntrada, i + 2, "DUPLICADO");
                contDuplicados++;
            }
            continue;
        }

        if (urlNorm) urlsVistaEnLote.add(urlNorm);

        if (url && est !== "OK" && !est.startsWith("FATAL") && est !== "DUPLICADO" && !est.startsWith("ERROR")) {
            hojaEntrada.getRange(1, colIndicador).setValue("⏳ Procesando " + (procesados + 1) + "/" + totalLote);
            SpreadsheetApp.flush();

            let intentos = 0;
            let exito = false;
            let ultimoError = "";
            let esErrorFatal = false;

            while (intentos < 3 && !exito) {
                try {
                    let archivo;
                    let linkRealParaBuscador = url; // Por defecto es la url original

                    // --- DETECCIÓN DE APPSHEET vs DRIVE ---
                    if (esArchivoAppSheet) {
                        const nombreArchivo = url.split('/').pop();
                        const carpetaCVs = obtenerOCrearCarpetaCVs();

                        // Buscar primero en la carpeta designada
                        let archivosEncontrados = carpetaCVs.getFilesByName(nombreArchivo);
                        if (!archivosEncontrados.hasNext()) {
                            // Fallback: buscar en todo Drive
                            archivosEncontrados = DriveApp.getFilesByName(nombreArchivo);
                        }

                        if (archivosEncontrados.hasNext()) {
                            archivo = archivosEncontrados.next();
                            linkRealParaBuscador = archivo.getUrl();

                            // Mover a la carpeta de CVs si no está ahí
                            try {
                                const padres = archivo.getParents();
                                let estaEnCarpeta = false;
                                while (padres.hasNext()) {
                                    if (padres.next().getId() === carpetaCVs.getId()) {
                                        estaEnCarpeta = true;
                                        break;
                                    }
                                }
                                if (!estaEnCarpeta) {
                                    archivo.moveTo(carpetaCVs);
                                    console.log("📁 Archivo movido a " + CONFIG.CARPETA_CVS);
                                }
                            } catch (moveErr) {
                                console.warn("No se pudo mover el archivo a la carpeta: " + moveErr.message);
                            }

                            // Reacomodamos la hoja: Ponemos el link y borramos la ruta de AppSheet
                            if (idxLink !== -1) hojaEntrada.getRange(i + 2, idxLink + 1).setValue(linkRealParaBuscador);
                            if (idxArch !== -1) hojaEntrada.getRange(i + 2, idxArch + 1).clearContent();
                        } else {
                            esErrorFatal = true;
                            throw new Error("No se encontró el archivo de AppSheet en Drive: " + nombreArchivo);
                        }
                    } else {
                        // Es un link clásico
                        const matchId = url.match(/[-\w]{25,}/);
                        if (!matchId) {
                            esErrorFatal = true;
                            throw new Error("URL inválida: No se detectó ID de archivo.");
                        }
                        const idArchivo = matchId[0];
                        try {
                            archivo = DriveApp.getFileById(idArchivo);
                        } catch (e) {
                            esErrorFatal = true;
                            throw new Error("Acceso denegado: Revisar permisos del archivo.");
                        }
                    }

                    if (intentos === 0) console.log("Procesando: " + archivo.getName());
                    else {
                        console.warn("Reintento " + intentos + " para: " + archivo.getName());
                        Utilities.sleep(intentos * 2000);
                    }

                    const analisisJSON = analizarCV(archivo);

                    const datosParaBuscar = [
                        analisisJSON["Resumen_Corto"],
                        analisisJSON["Ultimo_Puesto"],
                        analisisJSON["Habilidades_Duras"],
                        analisisJSON["Habilidades_Blandas"],
                        analisisJSON["Maximo_Estudio"],
                        analisisJSON["Estudios_Detalle"],
                        analisisJSON["Cursos"],
                        analisisJSON["Idiomas"]
                    ].map(val => val ? String(val) : "")
                        .filter(val => val.trim() !== "" && !val.toLowerCase().includes("null"))
                        .join(". ");

                    if (!datosParaBuscar || datosParaBuscar.trim().length === 0) {
                        throw new Error("TEXTO_VACIO: La IA no pudo extraer ninguna información útil del archivo.");
                    }

                    const vectorEmbedding = obtenerEmbeddingAPI(datosParaBuscar, false);

                    // Usamos linkRealParaBuscador para la base de datos
                    guardarDatosDinamicos(hojaDestino, analisisJSON, linkRealParaBuscador, vectorEmbedding);

                    urlsExistentes.add(String(linkRealParaBuscador).trim());
                    const fechaAhora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");

                    // Generar ID si la fila no tiene uno (entrada manual sin AppSheet)
                    if (idxId !== -1 && !datosEntrada[i][idxId]) {
                        hojaEntrada.getRange(i + 2, idxId + 1).setValue(generarId());
                    }

                    if (idxEst !== -1) hojaEntrada.getRange(i + 2, idxEst + 1).setValue("OK");
                    if (idxFecha !== -1) hojaEntrada.getRange(i + 2, idxFecha + 1).setValue(fechaAhora);
                    colorearEstado(hojaEntrada, i + 2, "OK");

                    exito = true;
                    procesados++;

                    if (procesados < CONFIG.LOTE_SIZE) Utilities.sleep(CONFIG.PAUSA_MS);

                } catch (e) {
                    ultimoError = e.message;
                    if (ultimoError.includes("Formato no compatible") || ultimoError.includes("TEXTO_VACIO") || ultimoError.includes("ARCHIVO_NO_CV") || ultimoError.includes("ARCHIVO_CORRUPTO") || ultimoError.includes("texto extraído está vacío") || ultimoError.includes("respuesta vacía") || esErrorFatal) {
                        console.error("❌ Error definitivo en fila " + (i + 2) + ": " + ultimoError);
                        intentos = 3;
                        esErrorFatal = true;
                    } else {
                        intentos++;
                        console.error("Falla temporal en fila " + (i + 2) + " (Intento " + intentos + "): " + e.message);
                    }
                }
            }

            if (!exito) {
                const prefijo = esErrorFatal ? "FATAL: " : "ERROR FINAL: ";
                const errorLimpio = ultimoError.replace("ARCHIVO_NO_CV: ", "").replace("TEXTO_VACIO: ", "").replace("ARCHIVO_CORRUPTO: ", "");
                if (idxEst !== -1) hojaEntrada.getRange(i + 2, idxEst + 1).setValue(prefijo + errorLimpio);
                colorearEstado(hojaEntrada, i + 2, prefijo);
                contErrores++;

                if (!esErrorFatal) {
                    console.error("🛑 SERVICIO INESTABLE (IA/Red).");
                    hojaEntrada.getRange(1, colIndicador).clearContent();
                    const tiempoParcial = Math.round((Date.now() - startTime) / 1000);
                    registrarLog({ tipo: "Análisis", procesados: procesados, errores: contErrores, duplicados: contDuplicados, tiempoSeg: tiempoParcial, detalle: "Detenido por inestabilidad de servicio" }, ss);
                    return;
                }
            }
        }
    }

    hojaEntrada.getRange(1, colIndicador).clearContent();
    const tiempoTotal = Math.round((Date.now() - startTime) / 1000);
    registrarLog({ tipo: "Análisis", procesados: procesados, errores: contErrores, duplicados: contDuplicados, tiempoSeg: tiempoTotal, detalle: tiempoLimiteAlcanzado ? "Tiempo límite alcanzado" : "Lote completado" }, ss);

    const flagContinuo = PropertiesService.getScriptProperties().getProperty('PROCESO_CONTINUO');
    if (flagContinuo === 'true' && totalPendientes > procesados) {
        ScriptApp.newTrigger('ejecutarAnalisis').timeBased().after(30 * 1000).create();
        console.log("⏰ Trigger programado: siguiente lote en 30 segundos.");
    } else if (flagContinuo === 'true') {
        PropertiesService.getScriptProperties().setProperty('PROCESO_CONTINUO', 'false');
        limpiarTriggers();
        console.log("✅ Procesamiento continuo finalizado. No quedan pendientes.");
    }
}

function extraerTexto(archivo) {
    const mime = archivo.getMimeType();
    const nombre = archivo.getName();
    const tamanioMB = archivo.getSize() / (1024 * 1024);
    console.log(`--- Analizando: ${nombre} (${tamanioMB.toFixed(2)} MB) ---`);

    const esWord = (mime === "application/vnd.openxmlformats-officedocument.wordprocessingml.document" || mime === "application/msword");
    const esPDF = (mime === MimeType.PDF);
    const esImagen = (mime === MimeType.PNG || mime === MimeType.JPEG || mime === "image/jpg");

    if (esPDF || esWord || esImagen) {
        const resource = { name: "temp_conv_" + nombre, mimeType: "application/vnd.google-apps.document" };
        const opciones = (esPDF || esImagen) ? { ocr: true, ocrLanguage: 'es' } : {};
        let tempFileId = null;

        try {
            const blob = archivo.getBlob();
            let tempFile;
            try { tempFile = Drive.Files.create(resource, blob, opciones); }
            catch (e) {
                console.warn("Primer intento de creación falló. Reintentando en 3.5s...");
                Utilities.sleep(3500);
                tempFile = Drive.Files.create(resource, blob, opciones);
            }
            if (!tempFile || !tempFile.id) throw new Error("Google API devolvió una respuesta vacía tras dos intentos de creación.");
            tempFileId = tempFile.id;
            Utilities.sleep(3000);
            const doc = DocumentApp.openById(tempFileId);
            const texto = doc.getBody().getText();
            if (!texto || texto.trim().length === 0) {
                console.warn("⚠️ Texto extraído vacío tras conversión Drive para: " + nombre);
                return "";
            }
            return texto;
        } catch (err) {
            console.error("Error en extraerTexto para " + nombre + ": " + err.message);
            throw new Error("Falla en conversión Drive: " + err.message);
        } finally {
            if (tempFileId) {
                try { Drive.Files.remove(tempFileId); console.log("Limpieza exitosa: Temporal eliminado."); }
                catch (e) { console.warn("No se pudo borrar el temporal: " + e.message); }
            }
        }
    }
    if (mime === MimeType.GOOGLE_DOCS) return DocumentApp.openById(archivo.getId()).getBody().getText();
    throw new Error("Formato no compatible (" + mime + ")");
}

function llamarGemini(texto) {
    const apiKey = obtenerApiKey();
    const url = "https://generativelanguage.googleapis.com/v1beta/models/" + CONFIG.MODELO + ":generateContent";
    const fechaHoy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy");

    let guiaCriterios = "";
    for (const [key, desc] of Object.entries(CRITERIOS)) guiaCriterios += `- ${key}: ${desc}\n`;

    const textoRecortado = texto.substring(0, CONFIG.MAX_TEXTO);
    const prompt = `Extrae JSON puro del CV. Hoy es ${fechaHoy}.
 IMPORTANTE: Toda la información extraída DEBE estar en español. Traduce si es necesario.
 Si un dato no existe, pon null.
 ESTRUCTURA:\n${guiaCriterios}\nTEXTO:\n${textoRecortado}`;

    const payload = { contents: [{ parts: [{ text: prompt }] }], generationConfig: { responseMimeType: "application/json" } };
    const res = fetchConReintentos(url, {
        method: "post",
        contentType: "application/json",
        headers: { "x-goog-api-key": apiKey },
        payload: JSON.stringify(payload)
    });

    const resJson = JSON.parse(res.getContentText());
    const rawText = resJson.candidates && resJson.candidates[0] &&
        resJson.candidates[0].content && resJson.candidates[0].content.parts &&
        resJson.candidates[0].content.parts[0] && resJson.candidates[0].content.parts[0].text;
    if (!rawText) {
        throw new Error("Gemini devolvió una respuesta vacía o bloqueada.");
    }
    let parsedJSON;
    try { parsedJSON = JSON.parse(rawText); }
    catch (e) {
        const jsonMatch = rawText.match(/\{[\s\S]*\}/);
        if (!jsonMatch) throw new Error("No se encontró JSON en la respuesta de Gemini");
        parsedJSON = JSON.parse(jsonMatch[0]);
    }
    return validarRespuestaGemini(parsedJSON);
}

function obtenerEmbeddingAPI(texto, isQuery = false) {
    const apiKey = obtenerApiKey();
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${CONFIG.MODELO_EMBEDDING}:embedContent`;
    const payload = {
        model: `models/${CONFIG.MODELO_EMBEDDING}`,
        content: { parts: [{ text: texto }] },
        taskType: isQuery ? "RETRIEVAL_QUERY" : "RETRIEVAL_DOCUMENT"
    };
    const res = fetchConReintentos(url, {
        method: "post",
        contentType: "application/json",
        headers: { "x-goog-api-key": apiKey },
        payload: JSON.stringify(payload)
    });
    const resJson = JSON.parse(res.getContentText());
    if (!resJson.embedding || !Array.isArray(resJson.embedding.values)) {
        throw new Error("Gemini no devolvió un vector de embedding válido.");
    }
    return resJson.embedding.values;
}

/**
 * Verifica si el tipo MIME es compatible con el análisis visual de Gemini.
 * Se incluyen también formatos de Word (.docx, .doc) que se convertirán a PDF para análisis visual.
 */
function esFormatoVisual(mime) {
    return mime === MimeType.PDF ||
           mime === MimeType.PNG ||
           mime === MimeType.JPEG ||
           mime === "image/jpg" ||
           mime === MimeType.GOOGLE_DOCS ||
           mime === "application/vnd.google-apps.document" ||
           mime === "application/vnd.openxmlformats-officedocument.wordprocessingml.document" ||
           mime === "application/msword";
}

/**
 * Convierte un archivo de Word (.docx o .doc) a PDF de manera robusta.
 * Para esto, primero lo convierte temporalmente en un Google Doc nativo y luego
 * exporta dicho Google Doc a PDF, evitando el error de conversión directa de DriveApp.
 */
function convertirWordAPdf(archivo) {
    const nombre = archivo.getName();
    const blob = archivo.getBlob();
    const resource = { 
        name: "temp_pdf_conv_" + nombre, 
        mimeType: "application/vnd.google-apps.document" 
    };
    
    let tempFileId = null;
    try {
        let tempFile;
        try { 
            tempFile = Drive.Files.create(resource, blob); 
        } catch (e) {
            console.warn("Primer intento de creación de temporal Word para PDF falló. Reintentando en 3.5s...");
            Utilities.sleep(3500);
            tempFile = Drive.Files.create(resource, blob);
        }
        if (!tempFile || !tempFile.id) throw new Error("Google Drive API no devolvió ID para el archivo temporal.");
        tempFileId = tempFile.id;
        
        // Esperar a que se asiente en Drive
        Utilities.sleep(3000);
        
        // Obtener el PDF del Google Doc temporal nativo de Google (esta conversión siempre funciona perfectamente)
        const pdfBlob = DriveApp.getFileById(tempFileId).getAs("application/pdf");
        return pdfBlob;
    } catch (err) {
        console.error("Error en convertirWordAPdf: " + err.message);
        throw new Error("La conversión de Word a PDF falló: " + err.message);
    } finally {
        if (tempFileId) {
            try { 
                Drive.Files.remove(tempFileId); 
                console.log("Limpieza exitosa: Google Doc temporal de conversión eliminado."); 
            } catch (e) { 
                console.warn("No se pudo borrar el temporal de conversión: " + e.message); 
            }
        }
    }
}

/**
 * Envía el archivo original en Base64 a Gemini para análisis visual (multimodal).
 * Se usa como fallback cuando la extracción de texto convencional falla o es incompleta.
 * Los archivos .docx/.doc se convierten a PDF primero, ya que Gemini no los soporta nativamente en inlineData.
 */
function llamarGeminiMultimodal(archivo) {
    const apiKey = obtenerApiKey();
    const url = "https://generativelanguage.googleapis.com/v1beta/models/" + CONFIG.MODELO + ":generateContent";
    const fechaHoy = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy");

    let blob = archivo.getBlob();
    let mimeType = archivo.getMimeType();

    // Si es un formato de Word (DOCX o DOC), lo convertimos temporalmente a PDF
    if (mimeType === "application/vnd.openxmlformats-officedocument.wordprocessingml.document" || 
        mimeType === "application/msword") {
        try {
            console.log("📄 Convirtiendo archivo Word a PDF para análisis visual multimodal...");
            blob = convertirWordAPdf(archivo);
            mimeType = "application/pdf";
        } catch (e) {
            console.error("⚠️ Falló conversión Word a PDF: " + e.message);
            throw new Error("La conversión de Word (.docx/.doc) a PDF ha fallado. Detalles: " + e.message);
        }
    }

    // Si es un Google Doc nativo, exportarlo a PDF (getBlob devuelve PDF pero el MIME queda como Google Docs)
    if (mimeType === MimeType.GOOGLE_DOCS || mimeType === "application/vnd.google-apps.document") {
        try {
            console.log("📄 Exportando Google Doc a PDF para análisis visual...");
            blob = DriveApp.getFileById(archivo.getId()).getAs("application/pdf");
            mimeType = "application/pdf";
        } catch (e) {
            console.error("⚠️ Falló exportación de Google Doc a PDF: " + e.message);
            throw new Error("La exportación del Google Doc a PDF ha fallado. Detalles: " + e.message);
        }
    }

    const bytes = blob.getBytes();
    const base64Data = Utilities.base64Encode(bytes);

    let guiaCriterios = "";
    for (const [key, desc] of Object.entries(CRITERIOS)) guiaCriterios += `- ${key}: ${desc}\n`;

    const prompt = `Analiza visualmente este documento. Hoy es ${fechaHoy}.
IMPORTANTE: Si este archivo NO es un Currículum Vitae, carta de presentación o perfil profesional, responde ÚNICAMENTE con el JSON: {"Nombre": "NO_ES_CV"} y nada más.
Si SÍ es un CV, extrae JSON puro con la siguiente estructura.
Toda la información extraída DEBE estar en español. Traduce si es necesario.
Si un dato no existe, pon null.
ESTRUCTURA:\n${guiaCriterios}`;

    const payload = {
        contents: [{
            parts: [
                { inlineData: { mimeType: mimeType, data: base64Data } },
                { text: prompt }
            ]
        }],
        generationConfig: { responseMimeType: "application/json" }
    };

    const res = fetchConReintentos(url, {
        method: "post",
        contentType: "application/json",
        headers: { "x-goog-api-key": apiKey },
        payload: JSON.stringify(payload)
    });

    const resJson = JSON.parse(res.getContentText());
    const rawText = resJson.candidates && resJson.candidates[0] &&
        resJson.candidates[0].content && resJson.candidates[0].content.parts &&
        resJson.candidates[0].content.parts[0] && resJson.candidates[0].content.parts[0].text;
    if (!rawText) {
        throw new Error("Gemini devolvió una respuesta visual vacía o bloqueada.");
    }
    let parsedJSON;
    try { parsedJSON = JSON.parse(rawText); }
    catch (e) {
        const jsonMatch = rawText.match(/\{[\s\S]*\}/);
        if (!jsonMatch) throw new Error("No se encontró JSON en la respuesta visual de Gemini");
        parsedJSON = JSON.parse(jsonMatch[0]);
    }

    // Si Gemini determinó que no es un CV, retornar sin validar
    if (parsedJSON.Nombre === "NO_ES_CV") return parsedJSON;

    return validarRespuestaGemini(parsedJSON);
}

/**
 * Pipeline completo de análisis de un archivo CV con fallback visual.
 * Flujo: Extracción texto → Gemini texto → [Fallback] Gemini visual.
 * @param {File} archivo - El objeto File de Google Drive.
 * @returns {Object} - JSON con los datos del candidato extraídos.
 */
function analizarCV(archivo) {
    const mime = archivo.getMimeType();
    let textoCV = "";
    let usarFallbackVisual = false;

    // ── Paso 1: Intentar extracción de texto convencional ──
    try {
        textoCV = extraerTexto(archivo);
    } catch (e) {
        if (esFormatoVisual(mime)) {
            console.warn("⚠️ Extracción de texto falló (" + e.message + "). Activando fallback visual...");
            usarFallbackVisual = true;
        } else {
            throw e; // Formatos no visuales no tienen fallback
        }
    }

    // ── Paso 2: Si hay texto suficiente, intentar análisis normal ──
    let analisisJSON = null;
    if (!usarFallbackVisual && textoCV && textoCV.trim().length >= 80) {
        analisisJSON = llamarGemini(textoCV);

        // Paso 3: Verificar calidad — si falta Nombre Y Apellido, activar fallback
        const tieneNombre = analisisJSON.Nombre && String(analisisJSON.Nombre).trim() !== "" && analisisJSON.Nombre !== "null";
        const tieneApellido = analisisJSON.Apellido && String(analisisJSON.Apellido).trim() !== "" && analisisJSON.Apellido !== "null";

        if (!tieneNombre && !tieneApellido && esFormatoVisual(mime)) {
            console.warn("⚠️ Extracción incompleta (sin nombre/apellido). Activando fallback visual...");
            usarFallbackVisual = true;
        }
    } else if (!usarFallbackVisual) {
        // Texto vacío o muy corto
        if (esFormatoVisual(mime)) {
            console.warn("⚠️ Texto extraído muy corto (" + textoCV.trim().length + " chars). Activando fallback visual...");
            usarFallbackVisual = true;
        } else {
            throw new Error("TEXTO_VACIO: No se pudo extraer texto del archivo.");
        }
    }

    // ── Paso 4: Fallback multimodal (envío visual directo) ──
    if (usarFallbackVisual) {
        console.log("👁️ Enviando archivo a Gemini en modo visual...");
        try {
            analisisJSON = llamarGeminiMultimodal(archivo);
        } catch (visualErr) {
            const msgErr = visualErr.message || "";
            // Solo marcar como ARCHIVO_CORRUPTO los errores específicos de archivo dañado/vacío
            if (msgErr.includes("document has no pages") || msgErr.includes("has no pages") ||
                msgErr.includes("Could not process document") || msgErr.includes("Unable to process")) {
                throw new Error("ARCHIVO_CORRUPTO: El archivo está corrupto o vacío y no se puede procesar.");
            }
            // Cualquier otro error (temporal, de red, de cuota, etc.) se deja propagar
            // para que el sistema de reintentos de ejecutarAnalisis lo maneje
            throw visualErr;
        }

        // Validar que sea un CV real
        if (analisisJSON.Nombre === "NO_ES_CV") {
            throw new Error("ARCHIVO_NO_CV: El archivo enviado no es un Curriculum Vitae.");
        }
        console.log("✅ Fallback visual exitoso para: " + archivo.getName());
    }

    return analisisJSON;
}

function guardarDatosDinamicos(hoja, objeto, linkRealParaBuscador, vector) {
    objeto["Link_Original"] = linkRealParaBuscador;
    let headers = hoja.getLastColumn() > 0 ? hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0] : [];
    if (headers.length === 0) {
        headers.push("Embedding");
        hoja.getRange(1, 1).setValue("Embedding");
    }
    // Asegurar que la columna ID_Candidato exista
    if (headers.indexOf("ID_Candidato") === -1) {
        headers.push("ID_Candidato");
        hoja.getRange(1, headers.length).setValue("ID_Candidato");
    }
    Object.keys(objeto).forEach(key => {
        if (headers.indexOf(key) === -1) {
            headers.push(key);
            hoja.getRange(1, headers.length).setValue(key);
        }
    });

    const filaExistente = buscarCandidatoExistente(hoja, headers, objeto);

    // Generar ID único para candidatos nuevos
    if (filaExistente === 0) {
        objeto["ID_Candidato"] = generarId();
    }

    const fila = headers.map(h => {
        if (h === "Embedding") return JSON.stringify(vector);
        if (h === "ID_Candidato" && filaExistente > 0) return ""; // No sobreescribir ID existente
        const val = objeto[h];
        if (Array.isArray(val)) return val.join(", ");
        return (val !== null && val !== undefined && val !== "null") ? val : "";
    });

    if (filaExistente > 0) {
        actualizarCandidato(hoja, headers, filaExistente, objeto, vector);
        console.log("♻️ Candidato actualizado (fila " + filaExistente + ")");
    } else {
        hoja.appendRow(fila);
    }

    const idxTel = headers.indexOf("Telefono");
    if (idxTel !== -1) {
        const lastRow = filaExistente > 0 ? filaExistente : hoja.getLastRow();
        hoja.getRange(lastRow, idxTel + 1).setNumberFormat('@');
    }
}

function buscarCandidatoExistente(hoja, headers, objeto) {
    if (hoja.getLastRow() < 2) return 0;
    const idxNombre = headers.indexOf("Nombre");
    const idxApellido = headers.indexOf("Apellido");
    const idxEmail = headers.indexOf("Email");
    const idxDNI = headers.indexOf("DNI");

    const tieneNombre = objeto["Nombre"] && String(objeto["Nombre"]).trim() !== "" && objeto["Nombre"] !== "null";
    const tieneApellido = objeto["Apellido"] && String(objeto["Apellido"]).trim() !== "" && objeto["Apellido"] !== "null";
    if (!tieneNombre || !tieneApellido) return 0;

    const datos = hoja.getRange(2, 1, hoja.getLastRow() - 1, hoja.getLastColumn()).getValues();
    for (let i = 0; i < datos.length; i++) {
        if (idxDNI !== -1 && objeto["DNI"] && objeto["DNI"] !== "null" && datos[i][idxDNI]) {
            if (String(datos[i][idxDNI]).trim() === String(objeto["DNI"]).trim()) return i + 2;
        }
        const matchNombre = idxNombre !== -1 && String(datos[i][idxNombre]).trim().toLowerCase() === String(objeto["Nombre"]).trim().toLowerCase();
        const matchApellido = idxApellido !== -1 && String(datos[i][idxApellido]).trim().toLowerCase() === String(objeto["Apellido"]).trim().toLowerCase();
        const matchEmail = idxEmail !== -1 && objeto["Email"] && objeto["Email"] !== "null" && datos[i][idxEmail] &&
            String(datos[i][idxEmail]).trim().toLowerCase() === String(objeto["Email"]).trim().toLowerCase();
        if (matchNombre && matchApellido && matchEmail) return i + 2;
    }
    return 0;
}

function actualizarCandidato(hoja, headers, fila, objeto, vector) {
    const CAMPOS_INMUTABLES = ["Nombre", "Apellido", "DNI", "Fecha_Nacimiento", "Sexo_Genero", "ID_Candidato", "Contratado", "Eliminado"];
    for (let col = 0; col < headers.length; col++) {
        const h = headers[col];
        if (h === "Embedding") {
            hoja.getRange(fila, col + 1).setValue(JSON.stringify(vector));
            continue;
        }
        if (CAMPOS_INMUTABLES.includes(h)) continue;
        if (objeto.hasOwnProperty(h)) {
            const val = objeto[h];
            const valorNuevo = Array.isArray(val) ? val.join(", ") : val;
            const valorNuevoStr = valorNuevo !== null && valorNuevo !== undefined ? String(valorNuevo) : "";
            
            if (valorNuevoStr && valorNuevoStr.toLowerCase() !== "null" && valorNuevoStr.trim() !== "") {
                hoja.getRange(fila, col + 1).setValue(valorNuevoStr);
            }
        }
    }
}

/**
 * Función utilitaria: Genera ID_Candidato para todas las filas existentes que no tengan uno.
 * Ejecutar UNA VEZ desde el editor de Apps Script para migrar los datos existentes.
 */
function generarIDsCandidatos() {
    const ss = obtenerPlanilla();
    const hoja = ss.getSheetByName(CONFIG.HOJA_DESTINO);
    if (!hoja || hoja.getLastRow() < 2) return;

    const headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
    let idxId = headers.indexOf("ID_Candidato");

    // Si la columna no existe, crearla
    if (idxId === -1) {
        idxId = headers.length;
        hoja.getRange(1, idxId + 1).setValue("ID_Candidato");
    }

    const datos = hoja.getRange(2, idxId + 1, hoja.getLastRow() - 1, 1).getValues();
    let generados = 0;

    for (let i = 0; i < datos.length; i++) {
        if (!datos[i][0] || String(datos[i][0]).trim() === "") {
            datos[i][0] = generarId();
            generados++;
        }
    }

    if (generados > 0) {
        hoja.getRange(2, idxId + 1, datos.length, 1).setValues(datos);
        console.log("✅ " + generados + " IDs generados para candidatos existentes.");
    } else {
        console.log("ℹ️ Todos los candidatos ya tienen ID.");
    }
}

function resetearTodo() {
    const ui = SpreadsheetApp.getUi();
    const res = ui.alert("¿Reiniciar todo?", "Se borrarán los estados OK y la Base de Datos.", ui.ButtonSet.YES_NO);
    if (res == ui.Button.YES) {
        const ss = obtenerPlanilla();
        const hojaEntrada = ss.getSheetByName(CONFIG.HOJA_ENTRADA);
        const hojaDestino = ss.getSheetByName(CONFIG.HOJA_DESTINO);

        if (hojaEntrada) {
            const lastRow = hojaEntrada.getLastRow();
            if (lastRow >= 2 && hojaEntrada.getLastColumn() > 0) {
                // Lectura dinámica: limpiar solo Estado, Fecha_Procesado y Resultado_Resumen
                const headers = hojaEntrada.getRange(1, 1, 1, hojaEntrada.getLastColumn()).getValues()[0];
                const idxEst = headers.indexOf("Estado");
                const idxFecha = headers.indexOf("Fecha_Procesado");
                const idxResumen = headers.indexOf("Resultado_Resumen");

                if (idxEst !== -1) hojaEntrada.getRange(2, idxEst + 1, lastRow - 1, 1).clearContent();
                if (idxFecha !== -1) hojaEntrada.getRange(2, idxFecha + 1, lastRow - 1, 1).clearContent();
                if (idxResumen !== -1) hojaEntrada.getRange(2, idxResumen + 1, lastRow - 1, 1).clearContent();

                // Limpiar colores de fondo
                hojaEntrada.getRange(2, 1, lastRow - 1, hojaEntrada.getLastColumn()).setBackground(null);
            }

            // Limpiar indicador de progreso
            hojaEntrada.getRange(1, 7).clearContent();
        }

        if (hojaDestino) {
            hojaDestino.clear();
        }
        ui.alert("Listo. Puedes empezar de nuevo.");
    }
}

function activarProcesoContinuo() {
    const ui = SpreadsheetApp.getUi();
    const res = ui.alert("⏰ Procesamiento Continuo", "El sistema procesará todos los CVs pendientes automáticamente en lotes de " + CONFIG.LOTE_SIZE + ".\n\n¿Activar?", ui.ButtonSet.YES_NO);
    if (res == ui.Button.YES) {
        PropertiesService.getScriptProperties().setProperty('PROCESO_CONTINUO', 'true');
        ejecutarAnalisis();
    }
}

function detenerProcesoContinuo() {
    PropertiesService.getScriptProperties().setProperty('PROCESO_CONTINUO', 'false');
    limpiarTriggers();
    SpreadsheetApp.getUi().alert("🛑 Procesamiento continuo detenido.\n\nTodos los triggers fueron eliminados.");
}

function limpiarTriggers() {
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
        if (triggers[i].getHandlerFunction() === 'ejecutarAnalisis') {
            ScriptApp.deleteTrigger(triggers[i]);
        }
    }
}

/**
 * Identifica todos los CVs con estado de error (ERROR o FATAL) y los reprocesa directamente.
 * El ÚNICO caso que se omite es cuando el error confirma que el archivo no es un CV.
 */
function reintentarFallidos() {
    const startTime = Date.now();
    const ss = obtenerPlanilla();
    const hojaEntrada = ss.getSheetByName(CONFIG.HOJA_ENTRADA);
    if (!hojaEntrada || hojaEntrada.getLastRow() < 2) {
        SpreadsheetApp.getUi().alert("No hay datos en la hoja de Entrada.");
        return;
    }

    const headers = hojaEntrada.getRange(1, 1, 1, hojaEntrada.getLastColumn()).getValues()[0];
    const idxId = headers.indexOf("ID");
    const idxEst = headers.indexOf("Estado");

    if (idxEst === -1 || idxId === -1) {
        SpreadsheetApp.getUi().alert("Faltan las columnas 'ID' o 'Estado' en la hoja de Entrada.");
        return;
    }

    const lastRow = hojaEntrada.getLastRow();
    const datosEntrada = hojaEntrada.getRange(2, 1, lastRow - 1, headers.length).getValues();

    const filasAProcesar = [];
    let omitidosNoCV = 0;
    let omitidosCorruptos = 0;
    
    for (let i = 0; i < datosEntrada.length; i++) {
        const est = String(datosEntrada[i][idxEst]).trim();
        const estUpper = est.toUpperCase();
        
        // Procesar todo lo que sea ERROR o FATAL
        if (estUpper.startsWith("ERROR") || estUpper.startsWith("FATAL")) {
            
            // Omitir archivos confirmados como no-CV (no tiene sentido reintentarlos)
            if (est.includes("no es un Curriculum Vitae") || est.includes("no es un CV")) {
                omitidosNoCV++;
                continue;
            }
            
            // Omitir archivos corruptos/dañados (reintentar no va a cambiar nada)
            if (est.toLowerCase().includes("corrupto") || est.toLowerCase().includes("corrupt") || est.includes("has no pages")) {
                omitidosCorruptos++;
                continue;
            }
            
            const filaFisica = i + 2;
            let id = idxId !== -1 ? String(datosEntrada[i][idxId]).trim() : "";
            
            if (!id || id === "null" || id === "") {
                id = generarId();
                if (idxId !== -1) {
                    hojaEntrada.getRange(filaFisica, idxId + 1).setValue(id);
                }
            }
            
            filasAProcesar.push({ filaFisica: filaFisica, id: id });
        }
    }

    if (filasAProcesar.length === 0) {
        let msg = "No se encontraron CVs con errores para reintentar.";
        const detalles = [];
        if (omitidosNoCV > 0) detalles.push(`${omitidosNoCV} descartado(s) como "no es un CV"`);
        if (omitidosCorruptos > 0) detalles.push(`${omitidosCorruptos} archivo(s) corrupto(s)`);
        if (detalles.length > 0) msg += `\n\n(Omitidos: ${detalles.join(", ")})`;
        SpreadsheetApp.getUi().alert(msg);
        return;
    }

    const ui = SpreadsheetApp.getUi();
    let msgConfirm = `Se detectaron ${filasAProcesar.length} CVs con errores para reprocesar.`;
    const detallesOmit = [];
    if (omitidosNoCV > 0) detallesOmit.push(`${omitidosNoCV} "no es un CV"`);
    if (omitidosCorruptos > 0) detallesOmit.push(`${omitidosCorruptos} corrupto(s)`);
    if (detallesOmit.length > 0) msgConfirm += `\n(Omitidos: ${detallesOmit.join(", ")})`;
    msgConfirm += "\n\n¿Iniciar el reprocesamiento ahora?";
    
    const res = ui.alert("🔄 Reintentar CVs Fallidos", msgConfirm, ui.ButtonSet.YES_NO);
    if (res !== ui.Button.YES) return;

    let procesadosExitosos = 0;
    let nuevosErrores = 0;
    let pausadoPorTiempo = false;

    for (let i = 0; i < filasAProcesar.length; i++) {
        if (Date.now() - startTime > CONFIG.TIEMPO_MAX_MS) {
            pausadoPorTiempo = true;
            console.warn("⚠️ Tiempo límite alcanzado durante el reintento de CVs fallidos.");
            break;
        }

        const item = filasAProcesar[i];
        
        // Limpiar el estado anterior para que procesarCVPorId no lo vea como "ya procesado"
        hojaEntrada.getRange(item.filaFisica, idxEst + 1).setValue("⏳ Reintentando (" + (i + 1) + "/" + filasAProcesar.length + ")...");
        hojaEntrada.getRange(item.filaFisica, 1, 1, headers.length).setBackground(null);
        SpreadsheetApp.flush();

        try {
            const resultado = procesarCVPorId(item.id);
            if (resultado === "OK") {
                procesadosExitosos++;
            } else if (resultado === "YA_PROCESADO" || resultado === "DUPLICADO") {
                procesadosExitosos++; // Ya existía, no es un error
            } else {
                nuevosErrores++;
            }
        } catch (e) {
            console.error("Error procesando reintento en fila " + item.filaFisica + ": " + e.message);
            nuevosErrores++;
            hojaEntrada.getRange(item.filaFisica, idxEst + 1).setValue("ERROR FINAL: " + e.message);
            colorearEstado(hojaEntrada, item.filaFisica, "ERROR FINAL: ");
        }
        
        if (i < filasAProcesar.length - 1) {
            Utilities.sleep(CONFIG.PAUSA_MS);
        }
    }

    const pendientes = filasAProcesar.length - (procesadosExitosos + nuevosErrores);
    let resumenFinal = `Procesamiento completado.\n\n✅ Exitosos: ${procesadosExitosos}\n❌ Siguen con error: ${nuevosErrores}`;
    if (pausadoPorTiempo && pendientes > 0) {
        resumenFinal += `\n⏱️ Pausado por límite de tiempo (${pendientes} pendiente(s); volvé a ejecutar para continuar).`;
    }
    ui.alert("🏁 Reintento Finalizado", resumenFinal, ui.ButtonSet.OK);
}

/**
 * =================================================================
 * MÓDULO DE BÚSQUEDA SEMÁNTICA (EMBEDDINGS)
 * =================================================================
 */
function ejecutarBusqueda() {
    const ss = obtenerPlanilla();
    const hojaBuscador = ss.getSheetByName("Buscador");

    if (!hojaBuscador) return console.error("Falta la pestaña 'Buscador'");

    const consulta = String(hojaBuscador.getRange("B2").getValue() || "").trim();
    const filtros = {
        localidad: hojaBuscador.getRange("B3").getValue(),
        educacion: hojaBuscador.getRange("B4").getValue(),
        experienciaMin: hojaBuscador.getRange("B5").getValue(),
        idioma: hojaBuscador.getRange("B6").getValue()
    };

    if (!consulta) return console.warn("Por favor, escribí un perfil para buscar.");

    hojaBuscador.getRange("A8:H100").clearContent();
    hojaBuscador.getRange("A8").setValue("⏳ Analizando perfiles...").setBackground("#fff2cc");

    try {
        const resultados = logicaBusqueda(consulta, filtros);
        hojaBuscador.getRange("A8").setBackground(null);

        if (resultados.length === 0) {
            hojaBuscador.getRange("A8").setValue("Sin resultados relevantes.");
            return;
        }
        hojaBuscador.getRange(8, 1, resultados.length, resultados[0].length).setValues(resultados);

    } catch (e) {
        console.error("Error en la búsqueda: " + e.message);
        hojaBuscador.getRange("A8").clearContent().setBackground(null);
    }
}

function logicaBusqueda(consulta, filtros) {
    const consultaTexto = String(consulta || "").trim();
    if (!consultaTexto) return [];

    const ss = obtenerPlanilla();
    const hojaDB = ss.getSheetByName(CONFIG.HOJA_DESTINO);
    if (!hojaDB || hojaDB.getLastRow() < 2) return [];

    let hojaCache = ss.getSheetByName("Cache_Busquedas");
    if (!hojaCache) {
        hojaCache = ss.insertSheet("Cache_Busquedas");
        hojaCache.hideSheet();
    }

    const datosDB = hojaDB.getDataRange().getValues();
    const headers = datosDB[0];

    const idx = {
        embedding: headers.indexOf("Embedding"),
        nombre: headers.indexOf("Nombre"),
        apellido: headers.indexOf("Apellido"),
        puesto: headers.indexOf("Ultimo_Puesto"),
        link: headers.indexOf("Link_Original"),
        resumen: headers.indexOf("Resumen_Corto"),
        localidad: headers.indexOf("Localidad"),
        educacion: headers.indexOf("Maximo_Estudio"),
        expAnios: headers.indexOf("Experiencia_Anios"),
        idiomas: headers.indexOf("Idiomas"),
        habilDuras: headers.indexOf("Habilidades_Duras"),
        contratado: headers.indexOf("Contratado"),
        eliminado: headers.indexOf("Eliminado")
    };

    const palabras = consultaTexto.split(/\s+/);
    const modoKeyword = palabras.length <= 2;

    let vectorConsulta = null;
    if (!modoKeyword) {
        const datosCache = hojaCache.getDataRange().getValues();
        for (let i = 0; i < datosCache.length; i++) {
            if (String(datosCache[i][0] || "").trim() === consultaTexto && datosCache[i][1]) {
                try {
                    vectorConsulta = JSON.parse(datosCache[i][1]);
                    break;
                } catch (e) {
                    console.warn("Embedding inválido en caché (fila " + (i + 1) + "), regenerando...");
                }
            }
        }
        if (!vectorConsulta) {
            vectorConsulta = obtenerEmbeddingAPI(consultaTexto, true);
            hojaCache.appendRow([consultaTexto, JSON.stringify(vectorConsulta), new Date()]);
            if (hojaCache.getLastRow() > CONFIG.MAX_CACHE) {
                hojaCache.deleteRows(1, hojaCache.getLastRow() - CONFIG.MAX_CACHE);
            }
        }
    }

    let resultados = [];
    for (let i = 1; i < datosDB.length; i++) {
        if (!aplicarFiltros(datosDB[i], filtros, idx)) continue;

        if (modoKeyword) {
            var consultaLower = consultaTexto.toLowerCase();
            var textoFila = [
                idx.habilDuras !== -1 ? datosDB[i][idx.habilDuras] : "",
                idx.puesto !== -1 ? datosDB[i][idx.puesto] : "",
                idx.resumen !== -1 ? datosDB[i][idx.resumen] : "",
                idx.idiomas !== -1 ? datosDB[i][idx.idiomas] : ""
            ].join(" ").toLowerCase();

            if (textoFila.includes(consultaLower)) {
                resultados.push(armarFilaResultado(datosDB[i], 100, idx));
            }
        } else {
            if (idx.embedding === -1) continue; // No hay columna Embedding
            var embeddingStr = datosDB[i][idx.embedding];
            if (embeddingStr && String(embeddingStr).startsWith("[")) {
                var vectorCandidato;
                try {
                    vectorCandidato = JSON.parse(embeddingStr);
                } catch (e) {
                    continue;
                }
                var scoreCoseno = similitudCoseno(vectorConsulta, vectorCandidato);
                var scoreAjustado = (scoreCoseno - 0.50) / (0.85 - 0.50);
                scoreAjustado = Math.max(0, Math.min(1, scoreAjustado));
                var porcentajeInt = Math.round(scoreAjustado * 100);

                if (porcentajeInt >= 40) {
                    resultados.push(armarFilaResultado(datosDB[i], porcentajeInt, idx));
                }
            }
        }
    }

    resultados.sort(function (a, b) { return parseInt(b[0]) - parseInt(a[0]); });
    return resultados.slice(0, CONFIG.MAX_RESULTADOS);
}

function aplicarFiltros(fila, filtros, idx) {
    // Filtros de estado (Borrado Lógico y Contratado)
    if (idx.eliminado !== -1) {
        var elim = String(fila[idx.eliminado]).toLowerCase().trim();
        if (elim === "true" || elim === "sí" || elim === "si" || elim === "1") return false;
    }
    if (idx.contratado !== -1) {
        var contr = String(fila[idx.contratado]).toLowerCase().trim();
        if (contr === "true" || contr === "sí" || contr === "si" || contr === "1") return false;
    }

    if (filtros.localidad && String(filtros.localidad).trim() !== "") {
        var ciudad = idx.localidad !== -1 ? String(fila[idx.localidad]) : "";
        if (!ciudad || ciudad === "null" || !ciudad.toLowerCase().includes(String(filtros.localidad).toLowerCase())) return false;
    }
    if (filtros.educacion && String(filtros.educacion).trim() !== "") {
        var edu = idx.educacion !== -1 ? String(fila[idx.educacion]) : "";
        if (!edu || edu === "null" || !edu.toLowerCase().includes(String(filtros.educacion).toLowerCase())) return false;
    }
    if (filtros.experienciaMin && Number(filtros.experienciaMin) > 0) {
        var exp = idx.expAnios !== -1 ? Number(fila[idx.expAnios]) : 0;
        if (!exp || exp < Number(filtros.experienciaMin)) return false;
    }
    if (filtros.idioma && String(filtros.idioma).trim() !== "") {
        var idiomas = idx.idiomas !== -1 ? String(fila[idx.idiomas]) : "";
        if (!idiomas || idiomas === "null" || !idiomas.toLowerCase().includes(String(filtros.idioma).toLowerCase())) return false;
    }
    return true;
}

function armarFilaResultado(fila, porcentaje, idx) {
    var nombreCompleto = (idx.nombre !== -1 ? fila[idx.nombre] : "");
    if (idx.apellido !== -1 && fila[idx.apellido]) {
        nombreCompleto += " " + fila[idx.apellido];
    }

    // Link inyectado como fórmula para que quede prolijo
    var linkFormateado = "Sin link";
    if (idx.link !== -1 && fila[idx.link] && String(fila[idx.link]).trim() !== "") {
        var linkSeguro = String(fila[idx.link]).trim().replace(/"/g, '%22');
        linkFormateado = `=HYPERLINK("${linkSeguro}", "🔗 Ver CV")`;
    }

    var expVal = idx.expAnios !== -1 ? fila[idx.expAnios] : null;
    var expMostrada = (expVal !== "" && expVal !== null && expVal !== undefined) ? expVal : "-";

    return [
        porcentaje + "%",
        nombreCompleto || "Desconocido",
        idx.resumen !== -1 ? fila[idx.resumen] : "-",
        idx.puesto !== -1 ? fila[idx.puesto] : "-",
        idx.localidad !== -1 ? (fila[idx.localidad] || "-") : "-",
        expMostrada,
        idx.idiomas !== -1 ? (fila[idx.idiomas] || "-") : "-",
        linkFormateado
    ];
}

function similitudCoseno(v1, v2) {
    if (!Array.isArray(v1) || !Array.isArray(v2) || v1.length === 0 || v1.length !== v2.length) {
        return 0;
    }
    var dotProduct = 0, mA = 0, mB = 0;
    for (var i = 0; i < v1.length; i++) {
        dotProduct += (v1[i] * v2[i]);
        mA += (v1[i] * v1[i]);
        mB += (v2[i] * v2[i]);
    }
    var denominador = Math.sqrt(mA) * Math.sqrt(mB);
    if (denominador === 0) return 0;
    return dotProduct / denominador;
}

/**
 * =================================================================
 * INTEGRACIÓN CON APPSHEET
 * =================================================================
 */

/**
 * Procesa un CV individual en tiempo real.
 * Diseñada para ser llamada por un Bot de AppSheet tras subir un CV.
 * Recibe el ID de la fila en la hoja Entrada y procesa solo ese CV.
 *
 * @param {string} idFila - El ID (columna A) del registro en la hoja Entrada.
 * @returns {string} - "OK", "DUPLICADO", o mensaje de error.
 */
function procesarCVPorId(idFila) {
    if (!idFila) return "ERROR: No se recibió ID";

    const ss = obtenerPlanilla();
    const hojaEntrada = ss.getSheetByName(CONFIG.HOJA_ENTRADA);
    const hojaDestino = ss.getSheetByName(CONFIG.HOJA_DESTINO);

    if (!hojaEntrada || !hojaDestino) return "ERROR: Hojas no encontradas";
    if (hojaEntrada.getLastRow() < 2) return "ERROR: Hoja de entrada vacía";

    const headersEntrada = hojaEntrada.getRange(1, 1, 1, hojaEntrada.getLastColumn()).getValues()[0];
    const datosEntrada = hojaEntrada.getRange(2, 1, hojaEntrada.getLastRow() - 1, hojaEntrada.getLastColumn()).getValues();

    const idxId = headersEntrada.indexOf("ID");
    const idxEst = headersEntrada.indexOf("Estado");
    const idxLink = headersEntrada.indexOf("Link al CV");
    const idxArch = headersEntrada.indexOf("Archivo_Local");
    const idxFecha = headersEntrada.indexOf("Fecha_Procesado");

    // Buscar la fila con el ID dado
    let filaIdx = -1;
    for (let i = 0; i < datosEntrada.length; i++) {
        if (idxId !== -1 && String(datosEntrada[i][idxId]).trim() === String(idFila).trim()) {
            filaIdx = i;
            break;
        }
    }
    if (filaIdx === -1) return "ERROR: No se encontró fila con ID: " + idFila;

    const filaReal = filaIdx + 2; // +2 porque índice 0 + header
    const est = idxEst !== -1 ? String(datosEntrada[filaIdx][idxEst]) : "";
    const link = idxLink !== -1 ? String(datosEntrada[filaIdx][idxLink]).trim() : "";
    const arch = idxArch !== -1 ? String(datosEntrada[filaIdx][idxArch]).trim() : "";

    // Si ya fue procesado, no reprocesar
    if (est === "OK") return "YA_PROCESADO";

    const esArchivoAppSheet = arch && arch !== "";
    const url = esArchivoAppSheet ? arch : link;

    if (!url || url.trim() === "") return "ERROR: Sin link ni archivo para procesar";

    // Verificar duplicado en la BD
    const urlsExistentes = obtenerUrlsExistentes(hojaDestino);
    if (urlsExistentes.has(url.trim())) {
        if (idxEst !== -1) hojaEntrada.getRange(filaReal, idxEst + 1).setValue("DUPLICADO");
        colorearEstado(hojaEntrada, filaReal, "DUPLICADO");
        return "DUPLICADO";
    }

    try {
        let archivo;
        let linkRealParaBuscador = url;

        if (esArchivoAppSheet) {
            const nombreArchivo = url.split('/').pop();
            const carpetaCVs = obtenerOCrearCarpetaCVs();

            let archivosEncontrados = carpetaCVs.getFilesByName(nombreArchivo);
            if (!archivosEncontrados.hasNext()) {
                archivosEncontrados = DriveApp.getFilesByName(nombreArchivo);
            }

            if (archivosEncontrados.hasNext()) {
                archivo = archivosEncontrados.next();
                linkRealParaBuscador = archivo.getUrl();

                // Mover a carpeta si no está
                try {
                    const padres = archivo.getParents();
                    let estaEnCarpeta = false;
                    while (padres.hasNext()) {
                        if (padres.next().getId() === carpetaCVs.getId()) {
                            estaEnCarpeta = true;
                            break;
                        }
                    }
                    if (!estaEnCarpeta) {
                        archivo.moveTo(carpetaCVs);
                    }
                } catch (moveErr) {
                    console.warn("No se pudo mover el archivo: " + moveErr.message);
                }

                if (idxLink !== -1) hojaEntrada.getRange(filaReal, idxLink + 1).setValue(linkRealParaBuscador);
                if (idxArch !== -1) hojaEntrada.getRange(filaReal, idxArch + 1).clearContent();
            } else {
                throw new Error("Archivo no encontrado en Drive: " + nombreArchivo);
            }
        } else {
            const matchId = url.match(/[-\w]{25,}/);
            if (!matchId) throw new Error("URL inválida");
            archivo = DriveApp.getFileById(matchId[0]);
        }

        console.log("⚡ Procesando en tiempo real: " + archivo.getName());

        const analisisJSON = analizarCV(archivo);

        const datosParaBuscar = [
            analisisJSON["Resumen_Corto"],
            analisisJSON["Ultimo_Puesto"],
            analisisJSON["Habilidades_Duras"],
            analisisJSON["Habilidades_Blandas"],
            analisisJSON["Maximo_Estudio"],
            analisisJSON["Estudios_Detalle"],
            analisisJSON["Cursos"],
            analisisJSON["Idiomas"]
        ].map(val => val ? String(val) : "")
            .filter(val => val.trim() !== "" && !val.toLowerCase().includes("null"))
            .join(". ");

        if (!datosParaBuscar || datosParaBuscar.trim().length === 0) {
            throw new Error("La IA no pudo extraer información del archivo.");
        }

        const vectorEmbedding = obtenerEmbeddingAPI(datosParaBuscar, false);
        guardarDatosDinamicos(hojaDestino, analisisJSON, linkRealParaBuscador, vectorEmbedding);

        const fechaAhora = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
        if (idxEst !== -1) hojaEntrada.getRange(filaReal, idxEst + 1).setValue("OK");
        if (idxFecha !== -1) hojaEntrada.getRange(filaReal, idxFecha + 1).setValue(fechaAhora);
        colorearEstado(hojaEntrada, filaReal, "OK");

        // Escribir resumen del candidato en la fila de Entrada para que AppSheet lo muestre
        const idxResumen = headersEntrada.indexOf("Resultado_Resumen");
        if (idxResumen !== -1) {
            const nombre = [analisisJSON["Nombre"], analisisJSON["Apellido"]].filter(v => v && v !== "null").join(" ");
            const resumenCorto = [
                nombre ? "👤 " + nombre : "",
                analisisJSON["Ultimo_Puesto"] ? "💼 " + analisisJSON["Ultimo_Puesto"] : "",
                analisisJSON["Localidad"] ? "📍 " + analisisJSON["Localidad"] : "",
                analisisJSON["Habilidades_Duras"] ? "🛠️ " + analisisJSON["Habilidades_Duras"] : "",
                analisisJSON["Email"] ? "✉️ " + analisisJSON["Email"] : "",
                analisisJSON["Telefono"] ? "📞 " + analisisJSON["Telefono"] : ""
            ].filter(v => v !== "").join("\n");
            hojaEntrada.getRange(filaReal, idxResumen + 1).setValue(resumenCorto);
        }

        registrarLog({ tipo: "AppSheet_Individual", procesados: 1, errores: 0, duplicados: 0, tiempoSeg: 0, detalle: "CV procesado: " + archivo.getName() }, ss);

        return "OK";

    } catch (e) {
        console.error("❌ Error procesando CV " + idFila + ": " + e.message);
        const esFatal = e.message.includes("ARCHIVO_NO_CV") || e.message.includes("ARCHIVO_CORRUPTO") || e.message.includes("TEXTO_VACIO") || e.message.includes("Formato no compatible");
        const prefijo = esFatal ? "FATAL: " : "ERROR: ";
        const mensajeLimpio = e.message.replace("ARCHIVO_NO_CV: ", "").replace("TEXTO_VACIO: ", "").replace("ARCHIVO_CORRUPTO: ", "");
        if (idxEst !== -1) hojaEntrada.getRange(filaReal, idxEst + 1).setValue(prefijo + mensajeLimpio);
        colorearEstado(hojaEntrada, filaReal, prefijo);
        return prefijo + mensajeLimpio;
    }
}

/**
 * Ejecuta una búsqueda semántica desde AppSheet.
 * Lee la consulta de App_Busqueda y escribe los resultados en App_Resultados.
 * Diseñada para ser llamada por un Bot de AppSheet.
 *
 * @param {string} [idBusqueda] - (Opcional) ID de la fila de búsqueda. Si no se pasa, usa la última fila.
 * @returns {string} - "OK" o mensaje de error.
 */
function ejecutarBusquedaDesdeApp(idBusqueda) {
    // Variables que necesitamos en el catch global
    let hojaBusquedas = null;
    let filaReal = -1;
    let idxEstado = -1;

    try {
        console.log("🔎 Búsqueda iniciada. ID recibido: " + idBusqueda);

        // Esperar a que AppSheet sincronice los datos a Sheets
        Utilities.sleep(3000);

        const ss = obtenerPlanilla();
        hojaBusquedas = ss.getSheetByName(CONFIG.HOJA_APP_BUSQUEDAS);
        const hojaResultados = ss.getSheetByName(CONFIG.HOJA_APP_RESULTADOS);

        if (!hojaBusquedas) {
            console.error("Falta la hoja " + CONFIG.HOJA_APP_BUSQUEDAS);
            return "ERROR: Falta la hoja " + CONFIG.HOJA_APP_BUSQUEDAS;
        }
        if (!hojaResultados) {
            console.error("Falta la hoja " + CONFIG.HOJA_APP_RESULTADOS);
            return "ERROR: Falta la hoja " + CONFIG.HOJA_APP_RESULTADOS;
        }

        // Asegurar headers
        asegurarHeadersApp(ss);

        const headersBusq = hojaBusquedas.getRange(1, 1, 1, hojaBusquedas.getLastColumn()).getValues()[0];
        console.log("Headers " + CONFIG.HOJA_APP_BUSQUEDAS + ": " + headersBusq.join(", "));

        const idxIdBusq = headersBusq.indexOf("ID_Busqueda");
        const idxConsulta = headersBusq.indexOf("Consulta");
        const idxLocalidad = headersBusq.indexOf("Filtro_Localidad");
        const idxEducacion = headersBusq.indexOf("Filtro_Educacion");
        const idxExpMin = headersBusq.indexOf("Filtro_Experiencia_Min");
        const idxIdioma = headersBusq.indexOf("Filtro_Idioma");
        idxEstado = headersBusq.indexOf("Estado_Busqueda");
        const idxResultCount = headersBusq.indexOf("Resultados_Encontrados");

        if (idxConsulta === -1) {
            console.error("Falta columna 'Consulta'. Headers encontrados: " + headersBusq.join(", "));
            return "ERROR: Falta columna 'Consulta' en " + CONFIG.HOJA_APP_BUSQUEDAS;
        }

        // Leer datos de búsquedas
        const lastRow = hojaBusquedas.getLastRow();
        console.log("Última fila en " + CONFIG.HOJA_APP_BUSQUEDAS + ": " + lastRow);

        if (lastRow < 2) {
            console.error("Hoja " + CONFIG.HOJA_APP_BUSQUEDAS + " vacía (solo headers)");
            return "ERROR: No hay búsquedas registradas";
        }

        const datosBusq = hojaBusquedas.getRange(2, 1, lastRow - 1, hojaBusquedas.getLastColumn()).getValues();
        console.log("Filas de búsqueda leídas: " + datosBusq.length);

        // Encontrar la fila a procesar
        let filaBusqueda = -1;

        if (idBusqueda && String(idBusqueda).trim() !== "" && idxIdBusq !== -1) {
            for (let i = 0; i < datosBusq.length; i++) {
                if (String(datosBusq[i][idxIdBusq]).trim() === String(idBusqueda).trim()) {
                    filaBusqueda = i;
                    break;
                }
            }
            if (filaBusqueda === -1) {
                console.warn("ID '" + idBusqueda + "' no encontrado. Usando última fila.");
            }
        }

        // Fallback: usar siempre la última fila si no se encontró el ID
        if (filaBusqueda === -1) {
            filaBusqueda = datosBusq.length - 1;
        }

        filaReal = filaBusqueda + 2;
        const consulta = String(datosBusq[filaBusqueda][idxConsulta]).trim();
        console.log("Consulta encontrada (fila " + filaReal + "): '" + consulta + "'");

        if (!consulta) {
            if (idxEstado !== -1) hojaBusquedas.getRange(filaReal, idxEstado + 1).setValue("❌ Consulta vacía");
            return "ERROR: Consulta vacía";
        }

        // Marcar como "en proceso"
        if (idxEstado !== -1) hojaBusquedas.getRange(filaReal, idxEstado + 1).setValue("⏳ Buscando...");
        SpreadsheetApp.flush();

        // Armar filtros
        const filtros = {
            localidad: idxLocalidad !== -1 ? String(datosBusq[filaBusqueda][idxLocalidad]).trim() : "",
            educacion: idxEducacion !== -1 ? String(datosBusq[filaBusqueda][idxEducacion]).trim() : "",
            experienciaMin: idxExpMin !== -1 ? datosBusq[filaBusqueda][idxExpMin] : "",
            idioma: idxIdioma !== -1 ? String(datosBusq[filaBusqueda][idxIdioma]).trim() : ""
        };

        const resultados = logicaBusqueda(consulta, filtros);
        console.log("Resultados encontrados: " + resultados.length);

        // Obtener o generar ID de búsqueda
        const idBusq = (idxIdBusq !== -1 && datosBusq[filaBusqueda][idxIdBusq])
            ? String(datosBusq[filaBusqueda][idxIdBusq]).trim()
            : generarId();

        // Limpiar TODOS los resultados anteriores (solo mostramos la última búsqueda)
        limpiarTodosResultados(hojaResultados);

        // Escribir resultados en App_Resultados
        if (resultados.length > 0) {
            const headersRes = hojaResultados.getRange(1, 1, 1, hojaResultados.getLastColumn()).getValues()[0];
            const idxResIdBusq = headersRes.indexOf("ID_Busqueda");
            const idxResMatch = headersRes.indexOf("Match");
            const idxResNombre = headersRes.indexOf("Nombre_Completo");
            const idxResResumen = headersRes.indexOf("Resumen");
            const idxResPuesto = headersRes.indexOf("Ultimo_Puesto");
            const idxResLocalidad = headersRes.indexOf("Localidad");
            const idxResExp = headersRes.indexOf("Experiencia_Anios");
            const idxResIdiomas = headersRes.indexOf("Idiomas");
            const idxResLink = headersRes.indexOf("Link_CV");

            // Armar todas las filas y escribirlas de una sola vez (más rápido)
            const idxResId = headersRes.indexOf("ID_Resultado");
            const filasParaEscribir = [];
            for (let r = 0; r < resultados.length; r++) {
                const fila = resultados[r];
                const nuevaFila = new Array(headersRes.length).fill("");

                // ID único por resultado para que AppSheet pueda distinguir cada fila
                if (idxResId !== -1) nuevaFila[idxResId] = generarId();
                if (idxResIdBusq !== -1) nuevaFila[idxResIdBusq] = idBusq;
                if (idxResMatch !== -1) nuevaFila[idxResMatch] = fila[0];
                if (idxResNombre !== -1) nuevaFila[idxResNombre] = fila[1];
                if (idxResResumen !== -1) nuevaFila[idxResResumen] = fila[2];
                if (idxResPuesto !== -1) nuevaFila[idxResPuesto] = fila[3];
                if (idxResLocalidad !== -1) nuevaFila[idxResLocalidad] = fila[4];
                if (idxResExp !== -1) nuevaFila[idxResExp] = fila[5];
                if (idxResIdiomas !== -1) nuevaFila[idxResIdiomas] = fila[6];
                if (idxResLink !== -1) {
                    // Extraer URL limpia del HYPERLINK si es necesario
                    const linkRaw = String(fila[7] || "");
                    if (linkRaw.includes("HYPERLINK")) {
                        const match = linkRaw.match(/"([^"]+)"/);
                        nuevaFila[idxResLink] = match ? match[1] : linkRaw;
                    } else {
                        nuevaFila[idxResLink] = linkRaw;
                    }
                }
                filasParaEscribir.push(nuevaFila);
            }

            // Escritura en batch (1 sola llamada a la API en vez de N appendRow)
            const filaInicio = hojaResultados.getLastRow() + 1;
            hojaResultados.getRange(filaInicio, 1, filasParaEscribir.length, headersRes.length)
                .setValues(filasParaEscribir);
        }

        // Actualizar estado en App_Busqueda
        if (idxEstado !== -1) hojaBusquedas.getRange(filaReal, idxEstado + 1).setValue("✅ Completada (" + resultados.length + " resultados)");
        if (idxResultCount !== -1) hojaBusquedas.getRange(filaReal, idxResultCount + 1).setValue(resultados.length);
        SpreadsheetApp.flush();

        registrarLog({ tipo: "Busqueda_App", procesados: resultados.length, errores: 0, duplicados: 0, tiempoSeg: 0, detalle: "Consulta: " + consulta.substring(0, 80) }, ss);

        console.log("✅ Búsqueda completada. " + resultados.length + " resultados escritos.");
        return "OK";

    } catch (e) {
        console.error("❌ Error en búsqueda AppSheet: " + e.message + "\n" + e.stack);
        // Intentar escribir el error en la hoja para que sea visible
        try {
            if (hojaBusquedas && filaReal > 0 && idxEstado !== -1) {
                hojaBusquedas.getRange(filaReal, idxEstado + 1).setValue("❌ Error: " + e.message.substring(0, 150));
                SpreadsheetApp.flush();
            }
        } catch (writeErr) {
            console.error("No se pudo escribir el error en la hoja: " + writeErr.message);
        }
        return "ERROR: " + e.message;
    }
}

/**
 * Limpia los resultados anteriores en App_Resultados conservando los encabezados.
 */
function limpiarTodosResultados(hojaResultados) {
    const lastRow = hojaResultados.getLastRow();
    const lastCol = hojaResultados.getLastColumn();
    if (lastRow < 2 || lastCol < 1) return;
    // Limpiar contenido en vez de deleteRows evita errores si la fila 1 está inmovilizada
    hojaResultados.getRange(2, 1, lastRow - 1, lastCol).clearContent();
}

/**
 * Asegura que las hojas App_Busqueda y App_Resultados tengan los headers correctos.
 * Se puede llamar manualmente o se llama automáticamente desde ejecutarBusquedaDesdeApp.
 */
function asegurarHeadersApp(ss) {
    ss = ss || obtenerPlanilla();

    // --- App_Busqueda ---
    let hojaBusq = ss.getSheetByName(CONFIG.HOJA_APP_BUSQUEDAS);
    if (!hojaBusq) {
        hojaBusq = ss.insertSheet(CONFIG.HOJA_APP_BUSQUEDAS);
        console.log("📋 Hoja creada: " + CONFIG.HOJA_APP_BUSQUEDAS);
    }
    const headersBusq = ["ID_Busqueda", "Consulta", "Filtro_Localidad", "Filtro_Educacion", "Filtro_Experiencia_Min", "Filtro_Idioma", "Estado_Busqueda", "Resultados_Encontrados", "Fecha_Busqueda"];
    const actualBusq = hojaBusq.getLastColumn() > 0 ? hojaBusq.getRange(1, 1, 1, hojaBusq.getLastColumn()).getValues()[0] : [];
    if (!actualBusq.length || actualBusq[0] !== "ID_Busqueda") {
        hojaBusq.getRange(1, 1, 1, headersBusq.length).setValues([headersBusq]);
    }

    // --- App_Resultados ---
    let hojaRes = ss.getSheetByName(CONFIG.HOJA_APP_RESULTADOS);
    if (!hojaRes) {
        hojaRes = ss.insertSheet(CONFIG.HOJA_APP_RESULTADOS);
        console.log("📋 Hoja creada: " + CONFIG.HOJA_APP_RESULTADOS);
    }
    const headersRes = ["ID_Resultado", "ID_Busqueda", "Match", "Nombre_Completo", "Resumen", "Ultimo_Puesto", "Localidad", "Experiencia_Anios", "Idiomas", "Link_CV"];
    const actualRes = hojaRes.getLastColumn() > 0 ? hojaRes.getRange(1, 1, 1, hojaRes.getLastColumn()).getValues()[0] : [];
    if (!actualRes.length || actualRes[0] !== "ID_Resultado") {
        hojaRes.getRange(1, 1, 1, headersRes.length).setValues([headersRes]);
    }
}