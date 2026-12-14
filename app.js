// ==========================================
// QUALITY FEEDBACK MANAGER
// VERSIÓN 1.5 - CORREOS, HISTÓRICO Y EVOLUCIÓN
// ==========================================

let auditorias = [];
let auditoriaSeleccionada = null;
let catalogoItems = { contenido: [], forma: [] };

// ==========================================
// NAVEGACIÓN
// ==========================================

const navButtons = document.querySelectorAll(".nav-item");
const quickButtons = document.querySelectorAll(".quick-card");
const sectionName = document.getElementById("section-name");

function mostrarSeccion(nombre) {
    document.querySelectorAll(".page-section").forEach(section => section.classList.remove("active-section"));
    document.querySelectorAll(".nav-item").forEach(button => button.classList.remove("active"));

    const seccion = document.getElementById(nombre);
    if (seccion) seccion.classList.add("active-section");

    const boton = document.querySelector(`.nav-item[data-section="${nombre}"]`);
    if (boton) boton.classList.add("active");

    if (sectionName) sectionName.textContent = nombre.toUpperCase();
}

navButtons.forEach(button => {
    button.addEventListener("click", () => mostrarSeccion(button.dataset.section));
});

quickButtons.forEach(button => {
    button.addEventListener("click", () => mostrarSeccion(button.dataset.go));
});

// ==========================================
// FUNCIONES AUXILIARES
// ==========================================

function obtenerTexto(valor) {
    if (valor === null || valor === undefined) return "";
    return String(valor).replace(/\u00a0/g, " ").trim();
}

function normalizarTexto(valor) {
    return obtenerTexto(valor).replace(/\s+/g, " ").toLocaleLowerCase("es");
}

function escaparHTML(valor) {
    return obtenerTexto(valor).replace(/[&<>"']/g, caracter => ({
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        '"': "&quot;",
        "'": "&#039;"
    })[caracter]);
}

function convertirFecha(valor) {
    if (!valor) return "";

    if (valor instanceof Date && !isNaN(valor)) {
        return valor.toLocaleDateString("es-ES");
    }

    if (typeof valor === "number") {
        const fecha = XLSX.SSF.parse_date_code(valor);
        if (fecha) {
            return [
                String(fecha.d).padStart(2, "0"),
                String(fecha.m).padStart(2, "0"),
                fecha.y
            ].join("/");
        }
    }

    return obtenerTexto(valor);
}

function convertirHora(valor) {
    if (!valor) return "";

    if (valor instanceof Date && !isNaN(valor)) {
        return valor.toLocaleTimeString("es-ES", {
            hour: "2-digit",
            minute: "2-digit"
        });
    }

    if (typeof valor === "number") {
        const totalMinutos = Math.round(valor * 24 * 60);
        const horas = Math.floor(totalMinutos / 60) % 24;
        const minutos = totalMinutos % 60;
        return `${String(horas).padStart(2, "0")}:${String(minutos).padStart(2, "0")}`;
    }

    return obtenerTexto(valor);
}

function convertirNota(valor) {
    if (valor === "" || valor === null || valor === undefined) return null;
    const numero = Number(valor);
    return Number.isFinite(numero) ? numero : null;
}

function obtenerColumna(fila, indice) {
    return fila[indice] ?? "";
}

function porcentaje(valor) {
    const n = Number(valor);
    if (!Number.isFinite(n)) return "—";
    return `${(n * 100).toLocaleString("es-ES", { maximumFractionDigits: 2 })}%`;
}

function notaTexto(valor) {
    return valor === null || valor === undefined
        ? "No disponible"
        : `${Number(valor).toLocaleString("es-ES", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}/100`;
}

// ==========================================
// ESTILOS Y VENTANA DE FICHA
// Se crea desde JavaScript para no modificar index.html
// ==========================================

function instalarEstilosFicha() {
    if (document.getElementById("qfm-detail-styles")) return;

    const style = document.createElement("style");
    style.id = "qfm-detail-styles";
    style.textContent = `
        .qfm-modal-backdrop{position:fixed;inset:0;background:rgba(15,27,45,.62);z-index:9998;display:flex;align-items:flex-start;justify-content:center;padding:24px;overflow:auto}
        .qfm-modal{background:#fff;width:min(1100px,100%);border-radius:16px;box-shadow:0 20px 70px rgba(0,0,0,.25);overflow:hidden;color:#243247}
        .qfm-modal-header{background:#102b49;color:#fff;padding:22px 28px;display:flex;justify-content:space-between;align-items:center;gap:16px}
        .qfm-modal-header h2{margin:0;font-size:22px}
        .qfm-modal-header p{margin:6px 0 0;color:#d4dfeb;font-size:13px}
        .qfm-close{background:transparent;border:0;color:#fff;font-size:28px;cursor:pointer}
        .qfm-modal-body{padding:26px;max-height:calc(100vh - 150px);overflow:auto}
        .qfm-intro{background:#f3f7fb;border:1px solid #e1e9f1;border-radius:12px;padding:18px;margin-bottom:20px;line-height:1.65}
        .qfm-meta{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px;margin-bottom:20px}
        .qfm-meta div{background:#f7f9fc;border:1px solid #e7edf3;border-radius:9px;padding:12px}
        .qfm-meta small{display:block;color:#758397;margin-bottom:5px}
        .qfm-meta strong{font-size:14px;overflow-wrap:anywhere}
        .qfm-score-row{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin:18px 0}
        .qfm-score{border:1px solid #e4eaf0;border-radius:10px;padding:15px}
        .qfm-score small{display:block;color:#718096;margin-bottom:5px}
        .qfm-score strong{font-size:24px}
        .qfm-block{border:1px solid #e3eaf1;border-radius:12px;margin:22px 0;overflow:hidden}
        .qfm-block-title{background:#edf3f8;padding:15px 18px;display:flex;justify-content:space-between;align-items:center;gap:12px}
        .qfm-block-title h3{margin:0;font-size:17px}
        .qfm-item{padding:16px 18px;border-top:1px solid #edf0f4}
        .qfm-item-top{display:flex;justify-content:space-between;gap:12px;align-items:flex-start}
        .qfm-item-name{font-weight:700}
        .qfm-item-details{font-size:13px;color:#718096;margin-top:5px}
        .qfm-status{font-size:12px;font-weight:700;border-radius:20px;padding:5px 10px;white-space:nowrap}
        .qfm-ok{background:#e5f5ed;color:#14764c}
        .qfm-ko{background:#fff0ee;color:#b33b31}
        .qfm-na{background:#eef1f4;color:#667085}
        .qfm-subitem{background:#fff6f4;border-left:3px solid #d76b5e;padding:10px 12px;margin-top:10px;border-radius:5px;font-size:13px}
        .qfm-narrative{white-space:pre-wrap;line-height:1.65;background:#f8fafc;padding:15px;border-radius:9px;border:1px solid #e8edf2}
        .qfm-tip-ok{color:#14764c;font-weight:700}
        .qfm-tip-ko{color:#b33b31;font-weight:700}
        .qfm-edit-grid{display:grid;grid-template-columns:1fr 1fr;gap:14px}
        .qfm-edit-field label{display:block;font-weight:700;font-size:13px;margin-bottom:6px}
        .qfm-edit-field textarea{width:100%;min-height:95px;border:1px solid #ccd6e0;border-radius:8px;padding:10px;font:inherit;resize:vertical;box-sizing:border-box}
        .qfm-footer{display:flex;justify-content:flex-end;gap:10px;padding-top:20px;margin-top:20px;border-top:1px solid #e7edf3}
        .qfm-btn{border:0;border-radius:8px;padding:11px 17px;font-weight:700;cursor:pointer}
        .qfm-btn-primary{background:#2878c7;color:#fff}
        .qfm-btn-secondary{background:#edf2f7;color:#344054}
        @media(max-width:700px){.qfm-modal-backdrop{padding:8px}.qfm-modal-body{padding:15px}.qfm-meta{grid-template-columns:repeat(2,minmax(0,1fr))}.qfm-score-row{grid-template-columns:1fr}.qfm-edit-grid{grid-template-columns:1fr}.qfm-item-top{display:block}.qfm-status{display:inline-block;margin-top:8px}}
        @media print{body *{visibility:hidden!important}.qfm-modal-backdrop,.qfm-modal-backdrop *{visibility:visible!important}.qfm-modal-backdrop{position:absolute;inset:0;background:#fff;padding:0}.qfm-modal{width:100%;box-shadow:none}.qfm-modal-body{max-height:none;overflow:visible}.qfm-close,.qfm-footer{display:none!important}}
    `;
    document.head.appendChild(style);
}

function crearContenedorFicha() {
    if (document.getElementById("qfm-modal-backdrop")) return;

    const contenedor = document.createElement("div");
    contenedor.id = "qfm-modal-backdrop";
    contenedor.className = "qfm-modal-backdrop";
    contenedor.style.display = "none";
    contenedor.innerHTML = `
        <div class="qfm-modal" role="dialog" aria-modal="true" aria-labelledby="qfm-title">
            <div class="qfm-modal-header">
                <div>
                    <h2 id="qfm-title">Feedback de calidad</h2>
                    <p>Ficha de consulta y preparación del feedback</p>
                </div>
                <button class="qfm-close" id="qfm-close" aria-label="Cerrar">&times;</button>
            </div>
            <div class="qfm-modal-body" id="qfm-modal-content"></div>
        </div>
    `;
    document.body.appendChild(contenedor);

    document.getElementById("qfm-close").addEventListener("click", cerrarFicha);
    contenedor.addEventListener("click", event => {
        if (event.target === contenedor) cerrarFicha();
    });
}

function cerrarFicha() {
    const modal = document.getElementById("qfm-modal-backdrop");
    if (modal) modal.style.display = "none";
}

document.addEventListener("keydown", event => {
    if (event.key === "Escape") cerrarFicha();
});

// ==========================================
// CONFIGURACIÓN DE ÍTEMS
// Las ponderaciones se leen de la fila 2 del Excel.
// Los subítems se leen de las tablas BL:CQ.
// ==========================================

const DEFINICION_ITEMS = {
    contenido: [
        { nombre: "Normativa", respuesta: 14, peso: 14, nota: 21, catalogo: 63 },
        { nombre: "Motivo de la llamada", respuesta: 15, peso: 15, nota: 22, catalogo: 65 },
        { nombre: "Tipificación", respuesta: 16, peso: 16, nota: 23, catalogo: 67 },
        { nombre: "Gestión adecuada de esperas", respuesta: 17, peso: 17, nota: 24, catalogo: 69 },
        { nombre: "Conocimientos", respuesta: 18, peso: 18, nota: 25, catalogo: 71 },
        { nombre: "Deriva a canales digitales", respuesta: 19, peso: 19, nota: 26, catalogo: 73 },
        { nombre: "Solución ofrecida", respuesta: 20, peso: 20, nota: 27, catalogo: 75 }
    ],
    forma: [
        { nombre: "Saludo corporativo y acogida", respuesta: 28, peso: 28, nota: 37, catalogo: 77 },
        { nombre: "Amabilidad, calidez y empatía", respuesta: 29, peso: 29, nota: 38, catalogo: 79 },
        { nombre: "Capacidad de expresión", respuesta: 30, peso: 30, nota: 39, catalogo: 81 },
        { nombre: "Tratamiento y personalización", respuesta: 31, peso: 31, nota: 40, catalogo: 83 },
        { nombre: "Dirección", respuesta: 32, peso: 32, nota: 41, catalogo: 85 },
        { nombre: "Escucha activa", respuesta: 33, peso: 33, nota: 42, catalogo: 87 },
        { nombre: "Responsabilidad corporativa", respuesta: 34, peso: 34, nota: 43, catalogo: 89 },
        { nombre: "Diálogos empáticos", respuesta: 35, peso: 35, nota: 44, catalogo: 91 },
        { nombre: "Cierre", respuesta: 36, peso: 36, nota: 45, catalogo: 93 }
    ]
};

function leerCatalogoSubitems(filas) {
    const resultado = { contenido: [], forma: [] };

    Object.entries(DEFINICION_ITEMS).forEach(([bloque, items]) => {
        items.forEach(item => {
            const subitems = [];

            // Excel filas 139 a 144: posiciones 138 a 143.
            for (let r = 138; r <= 143; r++) {
                const descripcion = obtenerTexto(obtenerColumna(filas[r] || [], item.catalogo));
                const penalizacion = convertirNota(obtenerColumna(filas[r] || [], item.catalogo + 1));

                if (descripcion) {
                    subitems.push({
                        descripcion,
                        penalizacion: penalizacion === null ? null : penalizacion
                    });
                }
            }

            resultado[bloque].push({
                nombre: item.nombre,
                subitems
            });
        });
    });

    return resultado;
}

// ==========================================
// CORREOS DE AGENTES Y PERSISTENCIA LOCAL
// ==========================================

const STORAGE_KEY = "qfm_demo_ficticia_v20";

function leerCorreosAgentes(libro) {
    const hojaAgentes = libro.SheetNames.find(nombre =>
        ["DATOS AGENTE", "DATOS AGENTES", "DATOS_AGENTE", "DATOS_AGENTES"]
            .includes(nombre.trim().toUpperCase().replace(/_/g, " "))
    );

    const mapa = new Map();
    if (!hojaAgentes) return mapa;

    const filas = XLSX.utils.sheet_to_json(libro.Sheets[hojaAgentes], {
        header: 1,
        defval: "",
        raw: true
    });

    // Localizar la fila de encabezados por Nombre y email, no depender de una fila fija.
    const filaCabecera = filas.findIndex(fila => {
        const celdas = fila.map(normalizarTexto);
        return celdas.some(v => v === "nombre") &&
               celdas.some(v => v === "email" || v === "correo" || v === "correo electronico");
    });

    if (filaCabecera < 0) return mapa;

    const cabeceras = filas[filaCabecera].map(normalizarTexto);
    const indiceNombre = cabeceras.findIndex(v => v === "nombre");
    const indiceEmail = cabeceras.findIndex(v =>
        v === "email" || v === "correo" || v === "correo electronico"
    );

    filas.slice(filaCabecera + 1).forEach(fila => {
        const nombre = normalizarTexto(fila[indiceNombre]);
        const email = obtenerTexto(fila[indiceEmail]);

        if (nombre && email && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
            mapa.set(nombre, email);
        }
    });

    return mapa;
}

function cargarHistoricoLocal() {
    try {
        const guardado = localStorage.getItem(STORAGE_KEY);
        const registros = guardado ? JSON.parse(guardado) : [];
        return registros.map(a => ({ ...a, mesArchivo: a.mesArchivo || obtenerClaveMes(a.fechaAuditoria) }));
    } catch (error) {
        console.warn("No se pudo leer el histórico local:", error);
        return [];
    }
}

function guardarHistoricoLocal() {
    try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(auditorias));
        return true;
    } catch (error) {
        console.error("No se pudo guardar el histórico local:", error);
        return false;
    }
}

function detectarMesArchivo(nombreArchivo) {
    const nombre = normalizarTexto(nombreArchivo);
    const meses = {
        enero: "01", febrero: "02", marzo: "03", abril: "04",
        mayo: "05", junio: "06", julio: "07", agosto: "08",
        septiembre: "09", setiembre: "09", octubre: "10",
        noviembre: "11", diciembre: "12"
    };
    const anio = nombre.match(/\b(20\d{2})\b/);
    const mesEncontrado = Object.keys(meses).find(m => nombre.includes(m));
    return anio && mesEncontrado ? `${anio[1]}-${meses[mesEncontrado]}` : "";
}

function mesRegistro(a) {
    const guardado = String(a.mesArchivo || "").trim();
    if (/^\d{4}-\d{2}$/.test(guardado)) return guardado;
    if (/^\d{1,2}$/.test(guardado)) {
        const fecha = obtenerClaveMes(a.fechaAuditoria);
        return fecha ? `${fecha.slice(0, 4)}-${guardado.padStart(2, "0")}` : "";
    }
    return obtenerClaveMes(a.fechaAuditoria);
}

function fusionarAuditorias(importadas) {
    // La clave combina mes e ID: el mismo ID en meses distintos no se mezcla.
    const mapa = new Map();
    auditorias.forEach(a => {
        const mes = mesRegistro(a);
        const clave = `${mes}__${String(a.idLlamada)}`;
        mapa.set(clave, a);
    });

    importadas.forEach(nueva => {
        const mes = mesRegistro(nueva);
        const clave = `${mes}__${String(nueva.idLlamada)}`;
        const anterior = mapa.get(clave);
        mapa.set(clave, {
            ...(anterior || {}),
            ...nueva,
            mesArchivo: mes,
            emailAgente: nueva.emailAgente || anterior?.emailAgente || "",
            feedbackMejoras: anterior?.feedbackMejoras || "",
            feedbackRecomendacion: anterior?.feedbackRecomendacion || ""
        });
    });

    auditorias = Array.from(mapa.values());
    guardarHistoricoLocal();
}

// ==========================================
// MÓDULO DE EVOLUCIÓN
// ==========================================

function instalarModuloEvolucion() {
    if (document.getElementById("qfm-evolution-nav")) return;

    const nav = document.querySelector(".nav-item")?.parentElement;
    const contenedorSecciones = document.querySelector(".page-section")?.parentElement;
    if (!nav || !contenedorSecciones) return;

    const boton = document.createElement("button");
    boton.type = "button";
    boton.className = "nav-item";
    boton.dataset.section = "evolucion";
    boton.id = "qfm-evolution-nav";
    boton.textContent = "Evolución";
    boton.addEventListener("click", () => mostrarSeccion("evolucion"));
    nav.appendChild(boton);

    const seccion = document.createElement("section");
    seccion.className = "page-section";
    seccion.id = "evolucion";
    seccion.innerHTML = `
        <div class="qfm-evolution-page">
            <h2>Evolución de calidad</h2>
            <p class="qfm-evolution-subtitle">Consulta la evolución mensual de las notas por agente.</p>
            <div class="qfm-evolution-filters">
                <label>Agente
                    <select id="qfm-filter-agent"><option value="">Todos los agentes</option></select>
                </label>
                <label>Periodo
                    <select id="qfm-filter-period">
                        <option value="1">Mes concreto</option>
                        <option value="3" selected>Últimos 3 meses</option>
                        <option value="6">Últimos 6 meses</option>
                        <option value="all">Todo el histórico</option>
                    </select>
                </label>
                <label id="qfm-month-wrap">Mes
                    <select id="qfm-filter-month"></select>
                </label>
            </div>
            <div id="qfm-evolution-result">
                <div class="qfm-evolution-empty">Importa los archivos mensuales y selecciona un agente para consultar su evolución.</div>
            </div>
        </div>
    `;
    contenedorSecciones.appendChild(seccion);

    const style = document.createElement("style");
    style.id = "qfm-evolution-styles";
    style.textContent = `
        #evolucion{padding:24px}
        .qfm-evolution-page{max-width:1200px;margin:auto}
        .qfm-evolution-subtitle{color:#7b8794;margin-top:4px}
        .qfm-evolution-filters{display:grid;grid-template-columns:2fr 1fr 1fr;gap:14px;background:#fff;border:1px solid #e3eaf1;border-radius:12px;padding:18px;margin:20px 0}
        .qfm-evolution-filters label{font-size:13px;font-weight:700;color:#536273}
        .qfm-evolution-filters select{display:block;width:100%;margin-top:7px;padding:11px;border:1px solid #ccd6e0;border-radius:8px;background:#fff;font:inherit}
        .qfm-evolution-empty{padding:30px;background:#fff;border:1px solid #e3eaf1;border-radius:12px;color:#718096}
        .qfm-evolution-cards{display:grid;grid-template-columns:repeat(3,1fr);gap:14px;margin-bottom:18px}
        .qfm-evolution-card,.qfm-evolution-chart,.qfm-evolution-table{background:#fff;border:1px solid #e3eaf1;border-radius:12px;padding:18px}
        .qfm-evolution-card small{display:block;color:#718096;margin-bottom:7px}
        .qfm-evolution-card strong{font-size:25px;color:#1d3047}
        .qfm-evolution-chart{margin-bottom:18px;overflow-x:auto}
        .qfm-evolution-chart svg{width:100%;min-width:600px;height:auto}
        .qfm-evolution-table table{width:100%;border-collapse:collapse}
        .qfm-evolution-table th,.qfm-evolution-table td{text-align:left;padding:11px;border-bottom:1px solid #edf0f4;font-size:13px}
        .qfm-evolution-table th{color:#718096;background:#f6f8fa}
        @media(max-width:700px){.qfm-evolution-filters,.qfm-evolution-cards{grid-template-columns:1fr}}
    `;
    document.head.appendChild(style);

    document.getElementById("qfm-filter-agent").addEventListener("change", actualizarEvolucion);
    document.getElementById("qfm-filter-period").addEventListener("change", () => {
        document.getElementById("qfm-month-wrap").style.display =
            document.getElementById("qfm-filter-period").value === "1" ? "block" : "none";
        actualizarEvolucion();
    });
    document.getElementById("qfm-filter-month").addEventListener("change", actualizarEvolucion);
}

function obtenerClaveMes(fecha) {
    const texto = obtenerTexto(fecha);
    const match = texto.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (!match) return "";
    return `${match[3]}-${String(match[2]).padStart(2, "0")}`;
}

function etiquetaMes(clave) {
    const [anio, mes] = clave.split("-");
    const fecha = new Date(Number(anio), Number(mes) - 1, 1);
    return fecha.toLocaleDateString("es-ES", { month: "long", year: "numeric" });
}

function actualizarFiltrosEvolucion() {
    const agenteSelect = document.getElementById("qfm-filter-agent");
    const mesSelect = document.getElementById("qfm-filter-month");
    if (!agenteSelect || !mesSelect) return;

    const agenteActual = agenteSelect.value;
    const mesActual = mesSelect.value;

    const agentes = [...new Map(
        auditorias.map(a => [normalizarTexto(a.agente), a.agente])
    ).entries()].sort((a, b) => a[1].localeCompare(b[1], "es"));

    agenteSelect.innerHTML = '<option value="">Todos los agentes</option>' +
        agentes.map(([clave, nombre]) =>
            `<option value="${escaparHTML(clave)}">${escaparHTML(nombre)}</option>`
        ).join("");

    if (agentes.some(([clave]) => clave === agenteActual)) agenteSelect.value = agenteActual;

    const meses = [...new Set(auditorias.map(a => mesRegistro(a)).filter(Boolean))].sort();
    mesSelect.innerHTML = meses.map(mes =>
        `<option value="${mes}">${escaparHTML(etiquetaMes(mes))}</option>`
    ).join("");

    if (meses.includes(mesActual)) mesSelect.value = mesActual;
    else if (meses.length) mesSelect.value = meses[meses.length - 1];

    document.getElementById("qfm-month-wrap").style.display =
        document.getElementById("qfm-filter-period").value === "1" ? "block" : "none";
}

function calcularPromedio(lista, campo) {
    const valores = lista.map(a => a[campo]).filter(v => v !== null && v !== undefined && Number.isFinite(Number(v)));
    return valores.length ? valores.reduce((s, v) => s + Number(v), 0) / valores.length : null;
}

function crearGraficoEvolucion(datos) {

    const ancho = Math.max(640, datos.length * 190);
    const alto = 340;

    const margen = {
        arriba: 35,
        derecha: 25,
        abajo: 65,
        izquierda: 48
    };

    const anchoUtil = ancho - margen.izquierda - margen.derecha;
    const altoUtil = alto - margen.arriba - margen.abajo;
    const anchoGrupo = anchoUtil / Math.max(datos.length, 1);
    const anchoBarra = Math.min(42, anchoGrupo / 4);
    const separacion = 5;

    const y = v => margen.arriba + (100 - v) * altoUtil / 100;

    const series = [
        {
            campo: "contenido",
            nombre: "Contenido",
            color: "#2878C8"
        },
        {
            campo: "forma",
            nombre: "Forma",
            color: "#15966A"
        },
        {
            campo: "global",
            nombre: "Global",
            color: "#F28C45"
        }
    ];

    let svg = `
        <div style="width:100%;overflow-x:auto;">
        <svg
            viewBox="0 0 ${ancho} ${alto}"
            style="width:100%;min-width:600px;height:auto;display:block;"
            role="img"
            aria-label="Evolución mensual de calidad">
    `;

    // Líneas horizontales y escala

    [0, 20, 40, 60, 80, 100].forEach(valor => {

        svg += `
            <line
                x1="${margen.izquierda}"
                y1="${y(valor)}"
                x2="${ancho - margen.derecha}"
                y2="${y(valor)}"
                stroke="#E2E8F0"
                stroke-width="1"
            />

            <text
                x="${margen.izquierda - 10}"
                y="${y(valor) + 4}"
                text-anchor="end"
                font-size="12"
                fill="#64748B">
                ${valor}
            </text>
        `;
    });

    // Barras agrupadas por mes

    datos.forEach((d, i) => {

        const centro =
            margen.izquierda +
            anchoGrupo * (i + 0.5);

        const inicio =
            centro -
            (anchoBarra * 3 + separacion * 2) / 2;

        series.forEach((serie, j) => {

            const valor = d[serie.campo];

            if (
                valor === null ||
                valor === undefined ||
                !Number.isFinite(Number(valor))
            ) return;

            const nota = Number(valor);
            const notaGrafica = Math.max(0, Math.min(100, nota));

            const posicionX =
                inicio + j * (anchoBarra + separacion);

            const posicionY = y(notaGrafica);
            const alturaBarra = y(0) - posicionY;

            svg += `
                <rect
                    x="${posicionX}"
                    y="${posicionY}"
                    width="${anchoBarra}"
                    height="${alturaBarra}"
                    rx="4"
                    fill="${serie.color}">

                    <title>
                        ${escaparHTML(d.etiqueta)} -
                        ${serie.nombre}: ${nota.toFixed(2)}
                    </title>

                </rect>

                <text
                    x="${posicionX + anchoBarra / 2}"
                    y="${posicionY - 8}"
                    text-anchor="middle"
                    font-size="11"
                    font-weight="600"
                    fill="#263445">
                    ${nota.toFixed(2)}
                </text>
            `;
        });

        svg += `
            <text
                x="${centro}"
                y="${y(0) + 25}"
                text-anchor="middle"
                font-size="12"
                font-weight="500"
                fill="#64748B">
                ${escaparHTML(d.etiqueta)}
            </text>
        `;
    });

    svg += `</svg></div>`;

    // Leyenda del gráfico

    svg += `
        <div style="
            display:flex;
            justify-content:center;
            flex-wrap:wrap;
            gap:25px;
            padding:10px 0 15px;
        ">

            ${series.map(serie => `
                <div style="
                    display:flex;
                    align-items:center;
                    gap:7px;
                    font-size:12px;
                    color:#64748B;
                ">
                    <span style="
                        width:12px;
                        height:12px;
                        border-radius:3px;
                        background:${serie.color};
                        display:inline-block;
                    "></span>

                    ${serie.nombre}
                </div>
            `).join("")}

        </div>
    `;

    return svg;
}

function actualizarEvolucion() {
    const resultado = document.getElementById("qfm-evolution-result");
    const agente = document.getElementById("qfm-filter-agent")?.value;
    if (!resultado) return;

   

    const periodo = document.getElementById("qfm-filter-period").value;
    let lista = auditorias.filter(a =>
    (!agente || normalizarTexto(a.agente) === agente)
    && mesRegistro(a)
);

    if (periodo === "1") {
        const mes = document.getElementById("qfm-filter-month").value;
        lista = lista.filter(a => mesRegistro(a) === mes);
    } else if (periodo !== "all") {
        const meses = [...new Set(lista.map(a => mesRegistro(a)))].sort();
        const permitidos = meses.slice(-Number(periodo));
        lista = lista.filter(a => permitidos.includes(mesRegistro(a)));
    }

    if (!lista.length) {
        resultado.innerHTML = '<div class="qfm-evolution-empty">No hay auditorías del agente en el periodo seleccionado. Importa los Excel de los meses que quieras comparar.</div>';
        return;
    }

    const grupos = new Map();
    lista.forEach(a => {
        const mes = mesRegistro(a);
        if (!grupos.has(mes)) grupos.set(mes, []);
        grupos.get(mes).push(a);
    });

    const datos = [...grupos.entries()].sort((a, b) => a[0].localeCompare(b[0])).map(([mes, items]) => ({
        mes,
        etiqueta: etiquetaMes(mes),
        auditorias: items.length,
        agentes: new Set(
    items.map(a => normalizarTexto(a.agente))
).size,
        contenido: calcularPromedio(items, "contenido"),
        forma: calcularPromedio(items, "forma"),
        global: calcularPromedio(items, "global")
    }));

    const promedioGlobal = calcularPromedio(lista, "global");
    const ultimo = datos[datos.length - 1];
    const primero = datos[0];
    const variacion = datos.length > 1 && primero.global !== null && ultimo.global !== null
        ? ultimo.global - primero.global
        : null;

    resultado.innerHTML = `
        <div class="qfm-evolution-cards">
            <div class="qfm-evolution-card"><small>Auditorías del periodo</small><strong>${lista.length}</strong></div>
            <div class="qfm-evolution-card"><small>Media global del periodo</small><strong>${promedioGlobal === null ? "—" : promedioGlobal.toFixed(2)}</strong></div>
            <div class="qfm-evolution-card"><small>Variación entre primer y último mes</small><strong>${variacion === null ? "—" : `${variacion > 0 ? "+" : ""}${variacion.toFixed(2)} puntos`}</strong></div>
        </div>
        <div class="qfm-evolution-chart">
            <h3>Evolución mensual de las notas</h3>
            ${crearGraficoEvolucion(datos)}
        </div>
        <div class="qfm-evolution-table">
            <h3>Detalle por mes</h3>
            <table>
                <thead><tr><th>Mes</th><th>Agentes auditados</th>
<th>Auditorías</th><th>Contenido</th><th>Forma</th><th>Global</th></tr></thead>
                <tbody>
                    ${datos.map(d => `
                        <tr>
                            <td>${escaparHTML(d.etiqueta)}</td>
    <td>${d.agentes}</td>
<td>
    <button type="button"
        class="select-audit"
        onclick="qfmVerAuditoriasMes('${d.mes}')">
        ${d.auditorias} auditorías ↗
    </button>
</td>
                            <td>${d.contenido === null ? "—" : d.contenido.toFixed(2)}</td>
                            <td>${d.forma === null ? "—" : d.forma.toFixed(2)}</td>
                            <td><strong>${d.global === null ? "—" : d.global.toFixed(2)}</strong></td>
                        </tr>
                    `).join("")}
                </tbody>
            </table>
        </div>
    `;
}

// ==========================================
// IMPORTAR EXCEL
// ==========================================

const excelInput = document.getElementById("excel-file");
const fileName = document.getElementById("file-name");
const importStatus = document.getElementById("import-status");

if (excelInput) {
    excelInput.addEventListener("change", async function () {
        const archivo = this.files[0];
        if (!archivo) return;

        if (!/\.(xlsx|xls)$/i.test(archivo.name)) {
            importStatus.textContent = "Selecciona un archivo Excel válido.";
            return;
        }

        if (typeof XLSX === "undefined") {
            importStatus.textContent = "No se ha podido cargar la librería Excel. Comprueba tu conexión.";
            return;
        }

        fileName.textContent = "Archivo seleccionado: " + archivo.name;
        importStatus.textContent = "Leyendo archivo Excel...";

        try {
            const datos = await archivo.arrayBuffer();
            const libro = XLSX.read(datos, { type: "array", cellDates: true });

            const nombreHoja = libro.SheetNames.find(nombre =>
                nombre.trim().toUpperCase() === "AUDITORÍA 360"
            );

            if (!nombreHoja) throw new Error("No se encuentra la hoja AUDITORÍA 360.");

            const correosAgentes = leerCorreosAgentes(libro);
            const mesDelArchivo = detectarMesArchivo(archivo.name);

            const hoja = libro.Sheets[nombreHoja];
            const filas = XLSX.utils.sheet_to_json(hoja, {
                header: 1,
                defval: "",
                raw: true
            });

            // Leer catálogo de subítems y penalizaciones de la propia hoja.
            catalogoItems = leerCatalogoSubitems(filas);

            const registros = filas.slice(3);

            const preparados = registros.map((fila, indice) => ({
                filaExcel: indice + 4,
                fechaAuditoria: convertirFecha(obtenerColumna(fila, 0)),
                mesArchivo: mesDelArchivo || obtenerClaveMes(convertirFecha(obtenerColumna(fila, 0))),
                auditor: obtenerTexto(obtenerColumna(fila, 1)),
                fechaLlamada: convertirFecha(obtenerColumna(fila, 3)),
                horaLlamada: convertirHora(obtenerColumna(fila, 3)),
                duracion: obtenerTexto(obtenerColumna(fila, 4)),
                login: obtenerTexto(obtenerColumna(fila, 6)),
                agente: obtenerTexto(obtenerColumna(fila, 7)),
                emailAgente: correosAgentes.get(normalizarTexto(obtenerColumna(fila, 7))) || "",
                skill: obtenerTexto(obtenerColumna(fila, 9)),
                idLlamada: obtenerTexto(obtenerColumna(fila, 10)),
                motivo: obtenerTexto(obtenerColumna(fila, 11)),
                tipificacion: obtenerTexto(obtenerColumna(fila, 12)),

                respuestasContenido: fila.slice(14, 21),
                respuestasForma: fila.slice(28, 37),

                notasItemsContenido: fila.slice(21, 28).map(convertirNota),
                notasItemsForma: fila.slice(37, 46).map(convertirNota),

                pesosContenido: filas[1].slice(14, 21).map(convertirNota),
                pesosForma: filas[1].slice(28, 37).map(convertirNota),

                contenido: convertirNota(obtenerColumna(fila, 55)),
                forma: convertirNota(obtenerColumna(fila, 56)),
                global: convertirNota(obtenerColumna(fila, 57)),

                // AW: comentario descriptivo de la llamada.
                comentarios: obtenerTexto(obtenerColumna(fila, 48)),
                // AX: plan de acción registrado en Excel.
                planAccion: obtenerTexto(obtenerColumna(fila, 49)),
                // AY y AZ: comentarios reservados para CPC.
                comentariosForma: obtenerTexto(obtenerColumna(fila, 50)),
                comentariosContenido: obtenerTexto(obtenerColumna(fila, 51))
            }));

            const validos = preparados.filter(a =>
                a.idLlamada !== "" &&
                a.fechaAuditoria !== "" &&
                a.agente !== ""
            );

            const unicos = new Map();
            validos.forEach(a => {
                if (!unicos.has(a.idLlamada)) unicos.set(a.idLlamada, a);
            });

            const importacionActual = Array.from(unicos.values());

            if (!importacionActual.length) {
                throw new Error("No se han encontrado registros de auditoría válidos.");
            }

            // Acumular meses y actualizar registros si el ID ya existía.
            fusionarAuditorias(importacionActual);
            instalarModuloEvolucion();
            actualizarFiltrosEvolucion();

            instalarFiltroMesPrincipal();
            actualizarFiltroMesPrincipal();
            actualizarVistaPrincipal();

            const buscador = document.getElementById("buscar-auditoria");
            if (buscador) buscador.value = "";
            actualizarVistaPrincipal();

            const conCorreo = importacionActual.filter(a => a.emailAgente).length;
            const sinCorreo = importacionActual.length - conCorreo;
            importStatus.textContent =
                `Importación correcta: ${importacionActual.length} auditorías. ` +
                `${conCorreo} correos localizados y ${sinCorreo} sin correo. ` +
                `Histórico acumulado: ${auditorias.length}.`;
            importStatus.style.color = "#15966A";

            console.log("Auditorías importadas:", auditorias.length);
            console.log("IDs únicos:", new Set(auditorias.map(a => a.idLlamada)).size);
            console.log("Agentes distintos:", contarAgentes());

        } catch (error) {
            // Un error en un archivo nuevo nunca debe borrar el histórico ya guardado.
            actualizarResumen();
            mostrarAuditorias(auditorias);
            importStatus.textContent = "Error al importar: " + error.message;
            importStatus.style.color = "#C0392B";
            console.error(error);
        }
    });
}


// ==========================================
// FILTRO MENSUAL DE LA PÁGINA PRINCIPAL
// ==========================================

function instalarFiltroMesPrincipal() {
    if (document.getElementById("qfm-main-month-filter")) return;

    const buscador = document.getElementById("buscar-auditoria");
    if (!buscador || !buscador.parentElement) return;

    const zona = buscador.parentElement;
    const label = document.createElement("label");
    label.style.cssText = "display:flex;align-items:center;gap:8px;margin-right:12px;color:#718096;font-size:13px;";
    label.innerHTML = `
        Mes:
        <select id="qfm-main-month-filter" style="padding:10px 12px;border:1px solid #dce3ea;border-radius:8px;background:#fff;min-width:170px">
            <option value="all">Todos los meses</option>
        </select>
    `;
    zona.insertBefore(label, buscador);

    document.getElementById("qfm-main-month-filter")
        .addEventListener("change", actualizarVistaPrincipal);
}

function actualizarFiltroMesPrincipal() {
    const select = document.getElementById("qfm-main-month-filter");
    if (!select) return;

    const actual = select.value;
    const meses = [...new Set(auditorias.map(a => mesRegistro(a)).filter(Boolean))].sort();

    select.innerHTML = '<option value="all">Todos los meses</option>' +
        meses.map(m => `<option value="${m}">${escaparHTML(etiquetaMes(m))}</option>`).join("");

    if (meses.includes(actual) || actual === "all") {
        select.value = actual;
    } else if (meses.length) {
        select.value = meses[meses.length - 1];
    }
}

function actualizarVistaPrincipal() {
    const mes = document.getElementById("qfm-main-month-filter")?.value || "all";
    const texto = normalizarTexto(document.getElementById("buscar-auditoria")?.value || "");

    let filtradas = auditorias.filter(a => mes === "all" || mesRegistro(a) === mes);

    if (texto) {
        filtradas = filtradas.filter(a => {
            const contenido = [
                a.idLlamada, a.agente, a.login, a.skill, a.motivo, a.tipificacion
            ].map(normalizarTexto).join(" ");
            return contenido.includes(texto);
        });
    }

    actualizarResumen(filtradas);
    mostrarAuditorias(filtradas);
}

// ==========================================
// RESUMEN
// ==========================================

function contarAgentes() {
    return new Set(
        auditorias
            .map(a => normalizarTexto(a.agente))
            .filter(Boolean)
    ).size;
}

function actualizarResumen(lista = auditorias) {
    const total = lista.length;
    const agentes = new Set(lista.map(a => normalizarTexto(a.agente)).filter(Boolean)).size;

    const notas = lista
        .map(a => a.global)
        .filter(nota => nota !== null);

    const media = notas.length
        ? notas.reduce((suma, nota) => suma + nota, 0) / notas.length
        : 0;

    const valores = {
        "audit-total-auditorias": total,
        "audit-total-agentes": agentes,
        "nota-media": notas.length ? media.toFixed(2) : "—",
        "audit-total-pendientes": "—",
        "total-auditorias": total,
        "total-agentes": agentes,
        "total-pendientes": "—",
        "total-generados": 0
    };

    Object.entries(valores).forEach(([id, valor]) => {
        const elemento = document.getElementById(id);
        if (elemento) elemento.textContent = valor;
    });
}

// ==========================================
// TABLA DE AUDITORÍAS
// ==========================================

function mostrarAuditorias(lista) {
    const tbody = document.getElementById("audit-table-body");
    if (!tbody) return;

    if (!lista.length) {
        tbody.innerHTML = `
            <tr>
                <td colspan="8" class="empty-message">No hay auditorías para mostrar.</td>
            </tr>
        `;
        return;
    }

    tbody.innerHTML = lista.map(a => `
        <tr>
            <td>${escaparHTML(a.fechaAuditoria)}</td>
            <td>${escaparHTML(a.agente)}</td>
            <td>${escaparHTML(a.skill)}</td>
            <td>${escaparHTML(a.motivo || a.tipificacion)}</td>
            <td class="score-value">${a.contenido === null ? "—" : a.contenido.toFixed(2)}</td>
            <td class="score-value">${a.forma === null ? "—" : a.forma.toFixed(2)}</td>
            <td class="score-value">${a.global === null ? "—" : a.global.toFixed(2)}</td>
            <td>
                <button class="select-audit" data-id="${escaparHTML(`${mesRegistro(a)}__${a.idLlamada}`)}">
                    Ver auditoría
                </button>
            </td>
        </tr>
    `).join("");

    tbody.querySelectorAll(".select-audit").forEach(button => {
        button.addEventListener("click", () => {
            seleccionarAuditoria(button.dataset.id);
        });
    });
}

// ==========================================
// BUSCADOR
// ==========================================

const buscador = document.getElementById("buscar-auditoria");
if (buscador) {
    buscador.addEventListener("input", actualizarVistaPrincipal);
}

// ==========================================
// CONSTRUIR FICHA DE CADA ÍTEM
// ==========================================

function construirItems(auditoria, bloque) {
    const definiciones = DEFINICION_ITEMS[bloque];
    const respuestas = bloque === "contenido"
        ? auditoria.respuestasContenido
        : auditoria.respuestasForma;

    return definiciones.map((def, indice) => {
        const respuesta = obtenerTexto(respuestas[indice]);
        const respuestaNormalizada = normalizarTexto(respuesta);

        let estado = "Desviación";
        let clase = "qfm-ko";
        let detalle = "";

        if (respuestaNormalizada === "si") {
            estado = "Correcto";
            clase = "qfm-ok";
        } else if (respuestaNormalizada === "n/a") {
            estado = "No aplica";
            clase = "qfm-na";
        } else if (!respuesta) {
            estado = "Sin respuesta";
            clase = "qfm-na";
        } else {
            detalle = `<div class="qfm-subitem">${escaparHTML(respuesta)}</div>`;
        }

        // La tipificación correcta está en MOTIVO (columna L)
        // y la utilizada por el agente está en TIPIFICACION (columna M).
        if (bloque === "contenido" && def.nombre === "Tipificación") {
            const usada = obtenerTexto(auditoria.tipificacion);
            const correcta = obtenerTexto(auditoria.motivo);

            if (respuestaNormalizada === "tipologia incorrecta" ||
                (usada && correcta && normalizarTexto(usada) !== normalizarTexto(correcta))) {
                estado = "Desviación";
                clase = "qfm-ko";
                detalle = `
                    <div class="qfm-subitem">
                        <strong>Tipificación utilizada:</strong> ${escaparHTML(usada || "No disponible")}
                        <br>
                        <strong>Tipificación correcta:</strong> ${escaparHTML(correcta || "No indicada en el Excel")}
                    </div>
                `;
            } else if (respuestaNormalizada === "si") {
                estado = "Correcto";
                clase = "qfm-ok";
                detalle = "";
            }
        }

        return `
            <div class="qfm-item">
                <div class="qfm-item-top">
                    <div class="qfm-item-name">${escaparHTML(def.nombre)}</div>
                    <span class="qfm-status ${clase}">${estado}</span>
                </div>
                ${detalle}
            </div>
        `;
    }).join("");
}

// ==========================================
// ABRIR FICHA
// ==========================================

function seleccionarAuditoria(idLlamada) {
    const [mes, ...idPartes] = String(idLlamada).split("__");
    const id = idPartes.join("__");
    auditoriaSeleccionada = auditorias.find(a => mesRegistro(a) === mes && String(a.idLlamada) === id);
    if (!auditoriaSeleccionada) return;

    instalarEstilosFicha();
    crearContenedorFicha();
    mostrarFicha(auditoriaSeleccionada);
}

function mostrarFicha(a) {
    const hora = a.horaLlamada ? ` a las ${escaparHTML(a.horaLlamada)}` : "";
    const cuerpo = document.getElementById("qfm-modal-content");

    cuerpo.innerHTML = `
        <div class="qfm-intro">
            El día <strong>${escaparHTML(a.fechaLlamada || "fecha no disponible")}</strong>${hora},
            recibiste una llamada correspondiente al skill
            <strong>${escaparHTML(a.skill || "no disponible")}</strong>.
            Esta interacción ha sido revisada por el equipo de Calidad para reconocer
            las buenas prácticas e identificar oportunidades de mejora.
        </div>

        <div class="qfm-meta">
            <div><small>Agente</small><strong>${escaparHTML(a.agente)}</strong></div>
            <div><small>Fecha de auditoría</small><strong>${escaparHTML(a.fechaAuditoria)}</strong></div>
            <div><small>Skill</small><strong>${escaparHTML(a.skill || "No disponible")}</strong></div>
            <div><small>ID de llamada</small><strong>${escaparHTML(a.idLlamada)}</strong></div>
            <div><small>Correo del agente</small><strong>${escaparHTML(a.emailAgente || "No localizado")}</strong></div>
        </div>

        <h3>1. Resumen de la llamada</h3>
        <div class="qfm-narrative">
            ${escaparHTML(a.comentarios || "No se han registrado observaciones sobre la llamada.")}
        </div>

        <h3 style="margin-top:22px">2. Evaluación de calidad</h3>

        <section class="qfm-block">
            <div class="qfm-block-title">
                <h3>Contenido</h3>
            </div>
            ${construirItems(a, "contenido")}
        </section>

        <section class="qfm-block">
            <div class="qfm-block-title">
                <h3>Forma</h3>
            </div>
            ${construirItems(a, "forma")}
        </section>

        <div class="qfm-score-row">
            <div class="qfm-score">
                <small>Nota de Contenido</small>
                <strong>${notaTexto(a.contenido)}</strong>
            </div>
            <div class="qfm-score">
                <small>Nota de Forma</small>
                <strong>${notaTexto(a.forma)}</strong>
            </div>
            <div class="qfm-score">
                <small>Nota global</small>
                <strong>${notaTexto(a.global)}</strong>
            </div>
        </div>

        <h3>3. Puntos de mejora y recomendaciones</h3>
        <div class="qfm-edit-grid">
            <div class="qfm-edit-field">
                <label for="qfm-improvements">Puntos de mejora</label>
                <textarea id="qfm-improvements" placeholder="Resume las desviaciones que debe reconducir el agente...">${escaparHTML(a.planAccion || "")}</textarea>
            </div>
            <div class="qfm-edit-field">
                <label for="qfm-recommendation">Recomendación del auditor</label>
                <textarea id="qfm-recommendation" placeholder="Añade recomendaciones prácticas para futuras llamadas..."></textarea>
            </div>
        </div>

        <h3 style="margin-top:22px">Objetivo de este feedback</h3>
        <div class="qfm-narrative">
            Este feedback tiene un enfoque constructivo y formativo. Su objetivo es ayudarte
            a reconocer los aspectos que estás realizando correctamente y detectar aquellas
            desviaciones que puedes reconducir, aplicando las recomendaciones indicadas en
            futuras interacciones.

            Gracias por tu implicación y por contribuir a la mejora continua del servicio.
            <br><br><strong>Equipo de Calidad</strong>
        </div>

        <div class="qfm-footer">
            <button class="qfm-btn qfm-btn-secondary" id="qfm-close-bottom">Cerrar</button>
            <button class="qfm-btn qfm-btn-secondary" id="qfm-print">Imprimir ficha</button>
            <button class="qfm-btn qfm-btn-primary" id="qfm-preview">Preparar feedback</button>
        </div>
    `;

    document.getElementById("qfm-modal-backdrop").style.display = "flex";
    document.getElementById("qfm-close-bottom").addEventListener("click", cerrarFicha);
    document.getElementById("qfm-print").addEventListener("click", () => window.print());
    document.getElementById("qfm-preview").addEventListener("click", () => {
        const mejoras = document.getElementById("qfm-improvements").value;
        const recomendacion = document.getElementById("qfm-recommendation").value;

        alert(
            "Borrador de feedback preparado.\n\n" +
            "Puntos de mejora:\n" + (mejoras || "Sin completar") +
            "\n\nRecomendación:\n" + (recomendacion || "Sin completar") +
            "\n\nEl envío por correo se incorporará en la siguiente fase."
        );
    });
}

// ==========================================
// INICIALIZACIÓN
// ==========================================

auditorias = cargarHistoricoLocal();
instalarModuloEvolucion();
instalarFiltroMesPrincipal();
actualizarFiltroMesPrincipal();
actualizarVistaPrincipal();
actualizarFiltrosEvolucion();
mostrarSeccion("inicio");
console.log("QUALITY FEEDBACK MANAGER iniciado correctamente.");

// ======================================================
// QUALITY FEEDBACK MANAGER
// ACTUALIZACIÓN 1.7 - IDENTIFICADOR ÚNICO Y CONTROL DE DATOS
// ======================================================

function qfmIdUnico(valor) {
    return String(valor ?? "").trim();
}

function qfmNotaValida(valor) {
    return valor !== null &&
        valor !== undefined &&
        String(valor).trim() !== "" &&
        Number.isFinite(Number(valor)) &&
        Number(valor) >= 0 &&
        Number(valor) <= 100;
}

function qfmNotaVisible(valor) {
    return qfmNotaValida(valor)
        ? Number(valor).toFixed(2)
        : "—";
}

function qfmComplejidadRegistro(a) {
    let puntos = 0;

    ["contenido", "forma", "global"].forEach(campo => {
        if (qfmNotaValida(a[campo])) puntos += 10;
    });

    [
        "agente",
        "fechaAuditoria",
        "fechaLlamada",
        "skill",
        "comentarios",
        "tipificacion",
        "emailAgente"
    ].forEach(campo => {
        if (obtenerTexto(a[campo])) puntos++;
    });

    return puntos;
}

// ======================================================
// COPIA DE SEGURIDAD
// ======================================================

function qfmCrearCopiaSeguridad() {
    try {
        const datos = localStorage.getItem(STORAGE_KEY);

        if (datos !== null) {
            localStorage.setItem(
                STORAGE_KEY + "_backup",
                datos
            );
        }

        return true;

    } catch (error) {
        console.error("Error al crear copia:", error);
        return false;
    }
}

// ======================================================
// IDENTIFICACIÓN DEL MES
// ======================================================

function obtenerClaveMes(fecha) {
    const texto = obtenerTexto(fecha);

    let match = texto.match(
        /^(\d{1,2})\/(\d{1,2})\/(\d{4})/
    );

    if (match) {
        const mes = Number(match[2]);

        if (mes >= 1 && mes <= 12) {
            return `${match[3]}-${String(mes).padStart(2, "0")}`;
        }
    }

    match = texto.match(/^(\d{4})-(\d{2})/);

    if (match) {
        const mes = Number(match[2]);

        if (mes >= 1 && mes <= 12) {
            return `${match[1]}-${match[2]}`;
        }
    }

    return "";
}

function detectarMesArchivo(nombreArchivo) {
    const nombre = normalizarTexto(nombreArchivo);

    const meses = {
        enero: "01",
        febrero: "02",
        marzo: "03",
        abril: "04",
        mayo: "05",
        junio: "06",
        julio: "07",
        agosto: "08",
        septiembre: "09",
        setiembre: "09",
        octubre: "10",
        noviembre: "11",
        diciembre: "12"
    };

    const mes = Object.keys(meses).find(
        m => nombre.includes(m)
    );

    const anio = nombre.match(/20\d{2}/);

    if (!mes) return "";

    if (anio) {
        return `${anio[0]}-${meses[mes]}`;
    }

    return meses[mes];
}

function mesRegistro(a) {
    const guardado = String(a.mesArchivo || "").trim();

    if (/^\d{4}-(0[1-9]|1[0-2])$/.test(guardado)) {
        return guardado;
    }

    if (/^(0?[1-9]|1[0-2])$/.test(guardado)) {
        const fecha = obtenerClaveMes(a.fechaAuditoria);

        if (fecha) {
            return `${fecha.slice(0, 4)}-${guardado.padStart(2, "0")}`;
        }
    }

    return obtenerClaveMes(a.fechaAuditoria);
}

function etiquetaMes(clave) {
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(String(clave))) {
        return "Mes no identificado";
    }

    const [anio, mes] = clave.split("-");

    const fecha = new Date(
        Number(anio),
        Number(mes) - 1,
        1
    );

    const etiqueta = fecha.toLocaleDateString("es-ES", {
        month: "long",
        year: "numeric"
    });

    return etiqueta.charAt(0).toUpperCase() +
        etiqueta.slice(1);
}

// ======================================================
// LIMPIEZA DE DUPLICADOS EXISTENTES
// ======================================================

function qfmLimpiarDuplicados() {
    const mapa = new Map();

    let eliminados = 0;
    let invalidos = 0;

    auditorias.forEach(registro => {
        const id = qfmIdUnico(registro.idLlamada);

        if (!id) {
            invalidos++;
            return;
        }

        const actual = {
            ...registro,
            idLlamada: id,
            mesArchivo: mesRegistro(registro)
        };

        if (!mapa.has(id)) {
            mapa.set(id, actual);
            return;
        }

        eliminados++;

        const anterior = mapa.get(id);

        const mejor = qfmComplejidadRegistro(actual) >
            qfmComplejidadRegistro(anterior)
            ? actual
            : anterior;

        mapa.set(id, mejor);
    });

    auditorias = Array.from(mapa.values());

    return {
        eliminados,
        invalidos
    };
}

// ======================================================
// FUSIÓN DE AUDITORÍAS POR ID DE LLAMADA
// ======================================================

function fusionarAuditorias(importadas) {

    const mapa = new Map();

    auditorias.forEach(a => {
        const id = qfmIdUnico(a.idLlamada);

        if (id) mapa.set(id, a);
    });

    let nuevas = 0;
    let actualizadas = 0;
    let sinCambios = 0;
    let conflictos = 0;
    let rechazadas = 0;

    importadas.forEach(nueva => {

        const id = qfmIdUnico(nueva.idLlamada);

        if (!id) {
            rechazadas++;
            return;
        }

        const mes = mesRegistro(nueva);

        if (!mes) {
            rechazadas++;
            return;
        }

        const anterior = mapa.get(id);

        if (!anterior) {

            mapa.set(id, {
                ...nueva,
                idLlamada: id,
                mesArchivo: mes
            });

            nuevas++;
            return;
        }

        // Un mismo ID no puede pertenecer a dos meses.

        if (
            mesRegistro(anterior) &&
            mesRegistro(anterior) !== mes
        ) {
            conflictos++;
            return;
        }

        const registro = {
            ...anterior,
            ...nueva,
            idLlamada: id,
            mesArchivo: mes
        };

        // Conservar notas válidas si el nuevo Excel
        // contiene celdas vacías.

        ["contenido", "forma", "global"].forEach(campo => {

            if (qfmNotaValida(nueva[campo])) {

                registro[campo] = Number(nueva[campo]);

            } else if (qfmNotaValida(anterior[campo])) {

                registro[campo] = Number(anterior[campo]);

            } else {

                registro[campo] = null;

            }
        });

        // Conservar el correo y el feedback preparado.

        registro.emailAgente =
            nueva.emailAgente ||
            anterior.emailAgente ||
            "";

        registro.feedbackMejoras =
            anterior.feedbackMejoras || "";

        registro.feedbackRecomendacion =
            anterior.feedbackRecomendacion || "";

        if (
            JSON.stringify(anterior) ===
            JSON.stringify(registro)
        ) {
            sinCambios++;
        } else {
            actualizadas++;
        }

        mapa.set(id, registro);

    });

    const anteriores = auditorias;

    auditorias = Array.from(mapa.values());

    if (!guardarHistoricoLocal()) {
        auditorias = anteriores;

        throw new Error(
            "No se ha podido guardar el histórico."
        );
    }

    window.qfmUltimaImportacion = {
        nuevas,
        actualizadas,
        sinCambios,
        conflictos,
        rechazadas,
        total: auditorias.length
    };

    return window.qfmUltimaImportacion;
}

// ======================================================
// CÁLCULO DE MEDIAS
// ======================================================

function calcularPromedio(lista, campo) {

    const valores = lista
        .map(a => a[campo])
        .filter(qfmNotaValida)
        .map(Number);

    if (!valores.length) return null;

    return valores.reduce(
        (suma, nota) => suma + nota,
        0
    ) / valores.length;
}

// ======================================================
// CONTADORES DEL PANEL
// ======================================================

function actualizarResumen(lista = auditorias) {

    const agentesTotales = new Set(
        auditorias
            .map(a => normalizarTexto(a.agente))
            .filter(Boolean)
    ).size;

    const agentesFiltrados = new Set(
        lista
            .map(a => normalizarTexto(a.agente))
            .filter(Boolean)
    ).size;

    const media = calcularPromedio(lista, "global");

    const valores = {
        "audit-total-auditorias": auditorias.length,
        "audit-total-agentes": agentesTotales,
        "audit-total-pendientes": "—",
        "total-auditorias": lista.length,
        "total-agentes": agentesFiltrados,
        "nota-media": media === null
            ? "—"
            : media.toFixed(2),
        "total-pendientes": "—",
        "total-generados": 0
    };

    Object.entries(valores).forEach(([id, valor]) => {

        const elemento = document.getElementById(id);

        if (elemento) {
            elemento.textContent = valor;
        }
    });
}

// ======================================================
// TABLA DE AUDITORÍAS
// ======================================================

function mostrarAuditorias(lista) {

    const tbody = document.getElementById(
        "audit-table-body"
    );

    if (!tbody) return;

    if (!lista.length) {

        tbody.innerHTML = `
            <tr>
                <td colspan="8" class="empty-message">
                    No hay auditorías para mostrar.
                </td>
            </tr>
        `;

        return;
    }

    tbody.innerHTML = lista.map(a => `

        <tr>

            <td>${escaparHTML(a.fechaAuditoria)}</td>

            <td>${escaparHTML(a.agente)}</td>

            <td>${escaparHTML(a.skill)}</td>

            <td>${escaparHTML(
                a.motivo || a.tipificacion
            )}</td>

            <td class="score-value">
                ${qfmNotaVisible(a.contenido)}
            </td>

            <td class="score-value">
                ${qfmNotaVisible(a.forma)}
            </td>

            <td class="score-value">
                ${qfmNotaVisible(a.global)}
            </td>

            <td>

                <button
                    type="button"
                    class="select-audit"
                    data-id="${escaparHTML(a.idLlamada)}"
                >
                    Ver auditoría
                </button>

            </td>

        </tr>

    `).join("");

    tbody.querySelectorAll(".select-audit")
        .forEach(boton => {

            boton.addEventListener("click", () => {
                seleccionarAuditoria(boton.dataset.id);
            });

        });
}

// ======================================================
// ABRIR FICHA MEDIANTE ID ÚNICO
// ======================================================

function seleccionarAuditoria(idLlamada) {

    const id = qfmIdUnico(idLlamada);

    auditoriaSeleccionada = auditorias.find(
        a => qfmIdUnico(a.idLlamada) === id
    );

    if (!auditoriaSeleccionada) {
        alert("No se ha encontrado la auditoría.");
        return;
    }

    instalarEstilosFicha();
    crearContenedorFicha();
    mostrarFicha(auditoriaSeleccionada);
}

// ======================================================
// ACTUALIZACIÓN GENERAL
// ======================================================

function qfmActualizarTodo() {

    actualizarFiltroMesPrincipal();
    actualizarVistaPrincipal();
    actualizarFiltrosEvolucion();
    actualizarEvolucion();

}

// ======================================================
// REINICIAR DATOS DE PRUEBA
// ======================================================

function qfmReiniciarDatos() {

    const confirmar = window.confirm(
        "¿Quieres eliminar todas las auditorías " +
        "guardadas en esta aplicación?\n\n" +
        "Esta opción está destinada a las pruebas.\n\n" +
        "No se eliminarán tus archivos Excel originales."
    );

    if (!confirmar) return;

    if (!qfmCrearCopiaSeguridad()) {
        alert("No se ha podido crear la copia de seguridad.");
        return;
    }

    try {

        localStorage.removeItem(STORAGE_KEY);

    } catch (error) {

        alert("No se ha podido eliminar el histórico.");
        return;

    }

    auditorias = [];
    auditoriaSeleccionada = null;

    cerrarFicha();

    const input = document.getElementById("excel-file");

    if (input) input.value = "";

    const nombre = document.getElementById("file-name");

    if (nombre) {
        nombre.textContent = "Ningún archivo seleccionado.";
    }

    const estado = document.getElementById("import-status");

    if (estado) {

        estado.textContent =
            "Histórico reiniciado. Puedes importar los Excel.";

        estado.style.color = "#15966A";
    }

    const buscador = document.getElementById(
        "buscar-auditoria"
    );

    if (buscador) buscador.value = "";

    qfmActualizarTodo();

}

// ======================================================
// BOTONES DE GESTIÓN DE DATOS
// ======================================================

function qfmInstalarGestionDatos() {

    if (document.getElementById("qfm-reset-data")) return;

    const input = document.getElementById("excel-file");

    if (!input) return;

    const tarjeta = input.closest(".content-card");

    if (!tarjeta) return;

    const zona = document.createElement("div");

    zona.style.cssText = `
        display:flex;
        gap:10px;
        flex-wrap:wrap;
        margin-top:18px;
        padding-top:18px;
        border-top:1px solid #E5EAF0;
    `;

    const boton = document.createElement("button");

    boton.type = "button";
    boton.id = "qfm-reset-data";
    boton.textContent = "Reiniciar datos de prueba";

    boton.style.cssText = `
        padding:10px 15px;
        background:#FFF0EE;
        color:#B33B31;
        border:1px solid #F0C5C0;
        border-radius:7px;
        font-size:12px;
        font-weight:600;
        cursor:pointer;
    `;

    boton.addEventListener("click", qfmReiniciarDatos);

    zona.appendChild(boton);

    tarjeta.appendChild(zona);
}

// ======================================================
// INFORME DE IMPORTACIÓN
// ======================================================

function qfmMostrarInformeImportacion() {

    const informe = window.qfmUltimaImportacion;

    if (!informe) return;

    const estado = document.getElementById("import-status");

    if (!estado) return;

    const idsUnicos = new Set(
        auditorias.map(a => qfmIdUnico(a.idLlamada))
    ).size;

    const duplicados = auditorias.length - idsUnicos;

    estado.style.color = "#263445";

    estado.innerHTML = `

        <div style="
            margin-top:15px;
            padding:18px;
            background:#F8FAFC;
            border:1px solid #E5EAF0;
            border-radius:9px;
            line-height:1.9;
        ">

            <strong style="color:#15966A">
                Importación completada
            </strong>

            <br>

            Nuevas auditorías:
            <strong>${informe.nuevas}</strong>

            <br>

            Auditorías actualizadas:
            <strong>${informe.actualizadas}</strong>

            <br>

            Auditorías sin cambios:
            <strong>${informe.sinCambios}</strong>

            <br>

            Conflictos de ID entre meses:
            <strong>${informe.conflictos}</strong>

            <br>

            Registros rechazados:
            <strong>${informe.rechazadas}</strong>

            <br>

            Duplicados en el histórico:
            <strong>${duplicados}</strong>

            <br>

            Total histórico:
            <strong>${auditorias.length}</strong>

        </div>

    `;
}

// ======================================================
// CONTROL DE FINALIZACIÓN DE IMPORTACIONES
// ======================================================

function qfmInstalarControlImportacion() {

    const estado = document.getElementById("import-status");

    if (!estado) return;

    if (window.qfmObservadorImportacion) return;

    const observador = new MutationObserver(() => {

        const texto = estado.textContent.trim();

        if (!texto.startsWith("Importación correcta:")) {
            return;
        }

        const input = document.getElementById("excel-file");

        if (input) input.value = "";

        qfmActualizarTodo();

        qfmMostrarInformeImportacion();

    });

    observador.observe(estado, {
        childList: true,
        subtree: true,
        characterData: true
    });

    window.qfmObservadorImportacion = observador;
}

// ======================================================
// INICIALIZACIÓN DE LA ACTUALIZACIÓN 1.7
// ======================================================

function qfmIniciarActualizacion() {

    const ids = auditorias.map(
        a => qfmIdUnico(a.idLlamada)
    );

    const necesitaLimpieza =
        ids.some(id => !id) ||
        new Set(ids).size !== ids.length;

    if (necesitaLimpieza) {

        if (qfmCrearCopiaSeguridad()) {

            const anteriores = auditorias.slice();

            const resultado = qfmLimpiarDuplicados();

            if (!guardarHistoricoLocal()) {

                auditorias = anteriores;

                alert("No se ha podido guardar la limpieza.");

            } else {

                console.log(
                    "Duplicados eliminados:",
                    resultado.eliminados
                );

                console.log(
                    "Registros inválidos:",
                    resultado.invalidos
                );
            }

        } else {

            alert(
                "No se ha limpiado el histórico porque " +
                "no se ha podido crear una copia de seguridad."
            );
        }
    }

    qfmInstalarGestionDatos();

    qfmInstalarControlImportacion();

    qfmActualizarTodo();

    console.log(
        "QUALITY FEEDBACK MANAGER 1.7 iniciado."
    );

}

qfmIniciarActualizacion();

// ======================================================
// QUALITY FEEDBACK MANAGER
// VERSION 1.8 - ENVIO DIRECTO DE FEEDBACK
// ======================================================

const QFM_API = "";

let qfmEnvioEnCurso = false;

// ======================================================
// ESTADO DEL FEEDBACK
// ======================================================

function qfmFeedbackEnviado(a) {
    return Boolean(a.feedbackEnvio?.fecha);
}

function qfmFechaEnvio(fecha) {

    if (!fecha) return "No disponible";

    return new Date(fecha).toLocaleString("es-ES");
}

// ======================================================
// GENERAR CONTENIDO DEL CORREO
// ======================================================

function qfmGenerarCorreo(a) {

    const mejoras =
        document.getElementById("qfm-improvements")?.value || "";

    const recomendacion =
        document.getElementById("qfm-recommendation")?.value || "";

    const asunto =
        "Feedback de calidad - " + a.fechaAuditoria;

    const bloques = ["contenido", "forma"].map(bloque => {

        const titulo = bloque === "contenido"
            ? "Contenido"
            : "Forma";

        return `
            <h3 style="
                background:#EDF3F8;
                color:#102B49;
                padding:12px;
                border-radius:5px;
            ">
                ${titulo}
            </h3>

            ${construirItems(a, bloque)}
        `;

    }).join("");

    const html = `
        <div style="
            font-family:Arial,sans-serif;
            color:#243247;
            max-width:850px;
            margin:auto;
            line-height:1.6;
        ">

            <div style="
                background:#102B49;
                color:white;
                padding:22px;
                border-radius:8px;
            ">
                <h2 style="margin:0">
                    Feedback de calidad
                </h2>
                <p style="margin-bottom:0">
                    Evaluación individual de la interacción
                </p>
            </div>

            <p>Hola ${escaparHTML(a.agente)},</p>

            <p>
                El día
                <strong>
                    ${escaparHTML(a.fechaLlamada)}
                </strong>
                a las ${escaparHTML(a.horaLlamada)},
                recibiste una llamada correspondiente al skill
                <strong>${escaparHTML(a.skill)}</strong>.
            </p>

            <p>
                Esta interacción ha sido revisada por el equipo
                de Calidad para reconocer las buenas prácticas
                e identificar oportunidades de mejora.
            </p>

            <p>
                <strong>ID de llamada:</strong>
                ${escaparHTML(a.idLlamada)}
            </p>

            <h3>1. Resumen de la llamada</h3>

            <div style="
                background:#F5F7FA;
                padding:15px;
                border-radius:6px;
                white-space:pre-wrap;
            ">
                ${escaparHTML(a.comentarios || "Sin observaciones.")}
            </div>

            <h3>2. Evaluación de calidad</h3>

            ${bloques}

            <table style="
                width:100%;
                border-collapse:collapse;
                margin-top:20px;
                text-align:center;
            ">

                <tr style="
                    background:#102B49;
                    color:white;
                ">
                    <th style="padding:12px">Contenido</th>
                    <th style="padding:12px">Forma</th>
                    <th style="padding:12px">Global</th>
                </tr>

                <tr style="background:#EDF3F8">

                    <td style="padding:15px">
                        <strong>
                            ${qfmNotaVisible(a.contenido)}
                        </strong>
                    </td>

                    <td style="padding:15px">
                        <strong>
                            ${qfmNotaVisible(a.forma)}
                        </strong>
                    </td>

                    <td style="padding:15px">
                        <strong>
                            ${qfmNotaVisible(a.global)}
                        </strong>
                    </td>

                </tr>

            </table>

            <h3>3. Puntos de mejora</h3>

            <p style="white-space:pre-wrap">
                ${escaparHTML(mejoras || "Sin puntos adicionales.")}
            </p>

            <h3>4. Recomendaciones</h3>

            <p style="white-space:pre-wrap">
                ${escaparHTML(recomendacion || "Sin recomendaciones adicionales.")}
            </p>

            <p>
                Este feedback tiene un enfoque constructivo
                y formativo, orientado a la mejora continua.
            </p>

            <p>
                Gracias por tu implicación.
            </p>

            <strong>Equipo de Calidad</strong>

        </div>
    `;

    const documento = new DOMParser().parseFromString(
        html,
        "text/html"
    );

    const contenido = documento.body.textContent
        .replace(/[ \t]+/g, " ")
        .replace(/\n\s*\n/g, "\n\n")
        .trim();

    return {
        destinatario: a.emailAgente || "",
        asunto,
        contenido,
        html,
        mejoras,
        recomendacion
    };
}

// ======================================================
// ENVIAR CORREO AL SERVIDOR
// ======================================================

async function qfmEnviarCorreo(a, correo, boton, estado) {

    if (qfmEnvioEnCurso) return;

    if (qfmFeedbackEnviado(a)) {

        alert("Esta auditoría ya tiene un feedback enviado.");
        return;
    }

    if (!correo.destinatario) {

        alert("Introduce un correo de prueba válido.");
        return;
    }

    const confirmar = confirm(
        "¿Confirmas el envío del feedback?\n\n" +
        "Destinatario: " + correo.destinatario + "\n" +
        "Agente: " + a.agente + "\n" +
        "ID: " + a.idLlamada
    );

    if (!confirmar) return;

    qfmEnvioEnCurso = true;

    boton.disabled = true;
    boton.textContent = "Enviando...";

    estado.textContent = "Conectando con el servidor...";
    estado.style.color = "#536273";

    let solicitudEnviada = false;

    try {

        const respuestaEstado = await fetch(
            QFM_API + "/api/estado"
        );

        if (!respuestaEstado.ok) {
            throw new Error("Servidor no disponible.");
        }

        const servidor = await respuestaEstado.json();

        if (!servidor.correo_configurado) {
            throw new Error(
                "El correo no está configurado en el servidor."
            );
        }

        estado.textContent = "Enviando correo...";

        solicitudEnviada = true;

        const respuesta = await fetch(
            QFM_API + "/api/enviar-feedback",
            {
                method: "POST",

                headers: {
                    "Content-Type": "application/json",
                    "X-QFM-Token": servidor.token
                },

                body: JSON.stringify({
                    destinatario: correo.destinatario,
                    asunto: correo.asunto,
                    contenido: correo.contenido,
                    html: correo.html
                })
            }
        );

        const resultado = await respuesta.json();

        if (!respuesta.ok || !resultado.ok) {

            if (respuesta.status < 500) {
                solicitudEnviada = false;
            }

            throw new Error(
                resultado.mensaje || "Error de envío."
            );
        }

        // Registrar únicamente los envíos confirmados.

        a.feedbackMejoras = correo.mejoras;

        a.feedbackRecomendacion = correo.recomendacion;

        a.feedbackEnvio = {
            fecha: new Date().toISOString(),
            destinatario: correo.destinatario,
            asunto: correo.asunto,
            contenido: correo.contenido,
            html: correo.html,
            notaContenido: a.contenido,
            notaForma: a.forma,
            notaGlobal: a.global
        };

        const guardado = guardarHistoricoLocal();

        qfmActualizarTodo();
        qfmActualizarHistoricoEnvios();

        if (!guardado) {

            estado.textContent =
                "Correo aceptado, pero no se ha podido " +
                "guardar el histórico. No repitas el envío.";

            estado.style.color = "#C0392B";

            boton.textContent = "Envío aceptado";

            return;
        }

        estado.textContent =
            "Correo aceptado correctamente por Gmail.";

        estado.style.color = "#15966A";

        boton.textContent = "Feedback enviado";

        alert(
            "Feedback enviado correctamente al servidor de correo.\n\n" +
            "Destinatario: " + correo.destinatario
        );

    } catch (error) {

        estado.style.color = "#C0392B";

        if (solicitudEnviada) {

            estado.textContent =
                "No se ha podido confirmar el resultado. " +
                "Comprueba Gmail antes de repetir el envío.";

            boton.textContent = "Envío sin confirmar";

        } else {

            estado.textContent = error.message;

            boton.disabled = false;
            boton.textContent = "Confirmar y enviar";
        }

        console.error(error);

    } finally {

        qfmEnvioEnCurso = false;

    }
}

// ======================================================
// VENTANA DE VISTA PREVIA
// ======================================================

function qfmVistaPreviaCorreo(a) {

    if (qfmFeedbackEnviado(a)) {

        qfmVerEnvio(a);
        return;
    }

    const correo = qfmGenerarCorreo(a);

    const anterior = document.getElementById(
        "qfm-email-preview"
    );

    if (anterior) anterior.remove();

    const modal = document.createElement("div");

    modal.id = "qfm-email-preview";

    modal.style.cssText = `
        position:fixed;
        inset:0;
        background:rgba(15,27,45,.75);
        z-index:10001;
        display:flex;
        align-items:center;
        justify-content:center;
        padding:20px;
    `;

    modal.innerHTML = `

        <div style="
            background:white;
            width:min(950px,100%);
            max-height:94vh;
            border-radius:12px;
            overflow:auto;
            color:#243247;
        ">

            <div style="
                background:#102B49;
                color:white;
                padding:20px;
            ">
                <h2 style="margin:0">
                    Vista previa del feedback
                </h2>
            </div>

            <div style="padding:20px">

                <p style="
                    background:#FFF5DF;
                    padding:12px;
                    border-radius:6px;
                ">
                    Modo pruebas: utiliza únicamente
                    auditorías ficticias y tu correo autorizado.
                </p>

                <label>
                    <strong>Destinatario de prueba</strong>
                </label>

                <input
                    type="email"
                    id="qfm-email-to"
                    placeholder="Introduce tu correo de prueba"
                    style="
                        width:100%;
                        box-sizing:border-box;
                        padding:12px;
                        border:1px solid #CCD6E0;
                        border-radius:6px;
                        margin:8px 0 15px;
                    "
                >

                <p>
                    <strong>Asunto:</strong>
                    ${escaparHTML(correo.asunto)}
                </p>

                <div style="
                    border:1px solid #E1E7EF;
                    padding:20px;
                    border-radius:8px;
                ">
                    ${correo.html}
                </div>

                <p id="qfm-send-status"></p>

                <div style="
                    display:flex;
                    justify-content:flex-end;
                    gap:10px;
                    margin-top:20px;
                ">

                    <button
                        id="qfm-email-cancel"
                        class="qfm-btn qfm-btn-secondary"
                    >
                        Cerrar
                    </button>

                    <button
                        id="qfm-email-send"
                        class="qfm-btn qfm-btn-primary"
                    >
                        Confirmar y enviar
                    </button>

                </div>

            </div>

        </div>
    `;

    document.body.appendChild(modal);

    document.getElementById("qfm-email-cancel")
        .addEventListener("click", () => {

            if (!qfmEnvioEnCurso) modal.remove();

        });

    const boton = document.getElementById("qfm-email-send");

    boton.addEventListener("click", () => {

        const destinatario =
            document.getElementById("qfm-email-to");

        if (!destinatario.reportValidity()) return;

        correo.destinatario = destinatario.value.trim();

        qfmEnviarCorreo(
            a,
            correo,
            boton,
            document.getElementById("qfm-send-status")
        );

    });
}

// ======================================================
// CONECTAR EL BOTON DE LA FICHA
// ======================================================

const qfmMostrarFichaAnterior = mostrarFicha;

mostrarFicha = function(a) {

    qfmMostrarFichaAnterior(a);

    const mejoras = document.getElementById(
        "qfm-improvements"
    );

    const recomendacion = document.getElementById(
        "qfm-recommendation"
    );

    if (mejoras && a.feedbackMejoras !== undefined) {

        mejoras.value =
            a.feedbackMejoras || a.planAccion || "";

    }

    if (recomendacion) {

        recomendacion.value =
            a.feedbackRecomendacion || "";

    }

    const anterior = document.getElementById(
        "qfm-preview"
    );

    if (!anterior) return;

    const boton = anterior.cloneNode(true);

    anterior.replaceWith(boton);

    boton.textContent = qfmFeedbackEnviado(a)
        ? "Ver feedback enviado"
        : "Enviar feedback";

    boton.addEventListener("click", () => {

        qfmVistaPreviaCorreo(a);

    });

};

// ======================================================
// CONSULTAR FEEDBACK ENVIADO
// ======================================================

function qfmVerEnvio(a) {

    const envio = a.feedbackEnvio;

    if (!envio) return;

    const modal = document.createElement("div");

    modal.style.cssText = `
        position:fixed;
        inset:0;
        z-index:10002;
        background:rgba(15,27,45,.75);
        display:flex;
        align-items:center;
        justify-content:center;
        padding:20px;
    `;

    modal.innerHTML = `

        <div style="
            background:white;
            width:min(900px,100%);
            max-height:90vh;
            overflow:auto;
            padding:25px;
            border-radius:12px;
        ">

            <h2>Feedback enviado</h2>

            <p>
                <strong>Fecha de envío:</strong>
                ${escaparHTML(qfmFechaEnvio(envio.fecha))}
            </p>

            <p>
                <strong>Destinatario:</strong>
                ${escaparHTML(envio.destinatario)}
            </p>

            <p>
                <strong>Asunto:</strong>
                ${escaparHTML(envio.asunto)}
            </p>

            <hr>

            <div style="
                white-space:pre-wrap;
                line-height:1.6;
            ">
                ${escaparHTML(envio.contenido)}
            </div>

            <button
                class="qfm-btn qfm-btn-secondary"
                data-cerrar-envio
            >
                Cerrar
            </button>

        </div>
    `;

    document.body.appendChild(modal);

    modal.querySelector("[data-cerrar-envio]")
        .addEventListener("click", () => modal.remove());
}

// ======================================================
// ACTUALIZAR CONTADORES
// ======================================================

const qfmResumenAnterior = actualizarResumen;

actualizarResumen = function(lista = auditorias) {

    qfmResumenAnterior(lista);

    const enviados = auditorias.filter(
        qfmFeedbackEnviado
    ).length;

    const pendientes = auditorias.length - enviados;

    const pendientesFiltrados = lista.filter(
        a => !qfmFeedbackEnviado(a)
    ).length;

    const valores = {

        "audit-total-pendientes": pendientes,

        "total-pendientes": pendientesFiltrados,

        "total-generados": enviados

    };

    Object.entries(valores).forEach(([id, valor]) => {

        const elemento = document.getElementById(id);

        if (elemento) elemento.textContent = valor;

    });

};

// ======================================================
// TABLA CON ESTADO Y BOTON DE ENVIO
// ======================================================

mostrarAuditorias = function(lista) {

    const tbody = document.getElementById(
        "audit-table-body"
    );

    if (!tbody) return;

    if (!lista.length) {

        tbody.innerHTML = `
            <tr>
                <td colspan="8">
                    No hay auditorías para mostrar.
                </td>
            </tr>
        `;

        return;
    }

    tbody.innerHTML = lista.map(a => {

        const enviado = qfmFeedbackEnviado(a);

        return `

            <tr>

                <td>${escaparHTML(a.fechaAuditoria)}</td>

                <td>${escaparHTML(a.agente)}</td>

                <td>${escaparHTML(a.skill)}</td>

                <td>
                    ${escaparHTML(a.motivo || a.tipificacion)}
                </td>

                <td class="score-value">
                    ${qfmNotaVisible(a.contenido)}
                </td>

                <td class="score-value">
                    ${qfmNotaVisible(a.forma)}
                </td>

                <td class="score-value">
                    ${qfmNotaVisible(a.global)}
                </td>

                <td>

                    <div style="
                        display:flex;
                        flex-direction:column;
                        gap:6px;
                        min-width:140px;
                    ">

                        <span style="
                            font-size:11px;
                            font-weight:700;
                            color:${enviado ? "#15966A" : "#B7791F"};
                        ">
                            ${enviado ? "● Enviado" : "● Pendiente"}
                        </span>

                        <button
                            class="select-audit"
                            data-id="${escaparHTML(a.idLlamada)}"
                        >
                            Ver auditoría
                        </button>

                        <button
                            class="qfm-btn qfm-btn-primary"
                            data-feedback-id="${escaparHTML(a.idLlamada)}"
                            style="
                                font-size:11px;
                                padding:8px;
                                border-radius:6px;
                                background:${enviado ? "#15966A" : "#2878C7"};
                                color:white;
                            "
                        >
                            ${enviado ? "Ver envío" : "Enviar feedback"}
                        </button>

                    </div>

                </td>

            </tr>
        `;

    }).join("");

    tbody.querySelectorAll(".select-audit")
        .forEach(boton => {

            boton.addEventListener("click", () => {

                seleccionarAuditoria(boton.dataset.id);

            });

        });

    tbody.querySelectorAll("[data-feedback-id]")
        .forEach(boton => {

            boton.addEventListener("click", () => {

                const a = auditorias.find(registro =>
                    qfmIdUnico(registro.idLlamada) ===
                    qfmIdUnico(boton.dataset.feedbackId)
                );

                if (!a) return;

                if (qfmFeedbackEnviado(a)) {

                    qfmVerEnvio(a);

                } else {

                    seleccionarAuditoria(a.idLlamada);

                }

            });

        });
};

// ======================================================
// HISTORICO DE ENVIOS
// ======================================================

function qfmActualizarHistoricoEnvios() {

    const seccion = document.getElementById("historico");

    if (!seccion) return;

    let panel = document.getElementById(
        "qfm-historico-envios"
    );

    if (!panel) {

        panel = document.createElement("div");

        panel.id = "qfm-historico-envios";

        panel.style.cssText = `
            background:white;
            border:1px solid #E3EAF1;
            border-radius:12px;
            padding:22px;
            margin:20px 0;
            overflow-x:auto;
        `;

        seccion.appendChild(panel);
    }

    const enviados = auditorias
        .filter(qfmFeedbackEnviado)
        .sort((a, b) =>
            b.feedbackEnvio.fecha.localeCompare(
                a.feedbackEnvio.fecha
            )
        );

    panel.innerHTML = `

        <h2>Histórico de feedback enviados</h2>

        <p>Total de envíos registrados: ${enviados.length}</p>

        <table style="
            width:100%;
            border-collapse:collapse;
            text-align:left;
        ">

            <thead style="background:#EDF3F8">

                <tr>
                    <th style="padding:12px">Fecha de envío</th>
                    <th style="padding:12px">Agente</th>
                    <th style="padding:12px">Destinatario</th>
                    <th style="padding:12px">Nota global</th>
                    <th style="padding:12px">Acción</th>
                </tr>

            </thead>

            <tbody>

                ${enviados.length ? enviados.map(a => `

                    <tr style="border-bottom:1px solid #E5EAF0">

                        <td style="padding:12px">
                            ${escaparHTML(
                                qfmFechaEnvio(a.feedbackEnvio.fecha)
                            )}
                        </td>

                        <td style="padding:12px">
                            ${escaparHTML(a.agente)}
                        </td>

                        <td style="padding:12px">
                            ${escaparHTML(a.feedbackEnvio.destinatario)}
                        </td>

                        <td style="padding:12px">
                            ${qfmNotaVisible(a.feedbackEnvio.notaGlobal)}
                        </td>

                        <td style="padding:12px">

                            <button
                                class="select-audit"
                                data-envio-id="${escaparHTML(a.idLlamada)}"
                            >
                                Ver feedback
                            </button>

                        </td>

                    </tr>

                `).join("") : `

                    <tr>
                        <td colspan="5" style="padding:20px">
                            Todavía no hay feedback enviados.
                        </td>
                    </tr>

                `}

            </tbody>

        </table>
    `;

    panel.querySelectorAll("[data-envio-id]")
        .forEach(boton => {

            boton.addEventListener("click", () => {

                const a = auditorias.find(registro =>
                    qfmIdUnico(registro.idLlamada) ===
                    qfmIdUnico(boton.dataset.envioId)
                );

                if (a) qfmVerEnvio(a);

            });

        });
}

// ======================================================
// INICIALIZACION VERSION 1.8
// ======================================================

qfmActualizarTodo();

qfmActualizarHistoricoEnvios();

console.log(
    "QUALITY FEEDBACK MANAGER - VERSION 1.8"
);


// ======================================================
// QUALITY FEEDBACK MANAGER
// VERSION 1.9 - PLANTILLA PROFESIONAL DE FEEDBACK
// ======================================================

function qfmTextoCorreo(valor) {

    return escaparHTML(valor).replace(/\r?\n/g, "<br>");

}

// ======================================================
// EVALUACION DE ITEMS PARA CORREO
// ======================================================

function qfmItemsCorreo(a, bloque) {

    const definiciones = DEFINICION_ITEMS[bloque];

    const respuestas = bloque === "contenido"
        ? a.respuestasContenido || []
        : a.respuestasForma || [];

    return definiciones.map((def, indice) => {

        const respuesta = obtenerTexto(respuestas[indice]);

        const normalizada = normalizarTexto(respuesta)
            .normalize("NFD")
            .replace(/[\u0300-\u036f]/g, "");

        let estado = "Desviación";
        let color = "#B33B31";
        let fondo = "#FFF2F0";
        let detalle = respuesta;

        if (normalizada === "si") {

            estado = "Correcto";
            color = "#14764C";
            fondo = "#E8F5EE";
            detalle = "";

        } else if (
            ["n/a", "na", "no aplica", "n.a."]
                .includes(normalizada)
        ) {

            estado = "No aplica";
            color = "#667085";
            fondo = "#EEF1F4";
            detalle = "";

        } else if (!respuesta) {

            estado = "Sin evaluar";
            color = "#667085";
            fondo = "#EEF1F4";
            detalle = "";

        }

        let detalleHTML = qfmTextoCorreo(detalle);

        // CONTROL DE TIPIFICACION

        if (
            bloque === "contenido" &&
            def.nombre === "Tipificación"
        ) {

            const utilizada = obtenerTexto(a.tipificacion);
            const correcta = obtenerTexto(a.motivo);

            if (
                normalizada.includes("incorrecta") ||
                (
                    correcta &&
                    normalizarTexto(correcta) !==
                    normalizarTexto(utilizada)
                )
            ) {

                estado = "Desviación";
                color = "#B33B31";
                fondo = "#FFF2F0";

                detalleHTML = `
                    <strong>Tipificación utilizada:</strong>
                    ${escaparHTML(utilizada || "No disponible")}
                    <br>
                    <strong>Tipificación correcta:</strong>
                    ${escaparHTML(correcta || "No indicada en Excel")}
                `;

            } else if (estado === "Correcto") {

                detalleHTML = utilizada
                    ? "Tipificación utilizada: " +
                        escaparHTML(utilizada)
                    : "";

            }

        }

        return `

            <table role="presentation" style="
                width:100%;
                border-collapse:collapse;
                border-bottom:1px solid #E5EAF0;
                margin:0;
            ">

                <tr>

                    <td style="
                        padding:12px 8px;
                        font-size:14px;
                        color:#243247;
                    ">
                        <strong>
                            ${escaparHTML(def.nombre)}
                        </strong>
                    </td>

                    <td style="
                        padding:12px 8px;
                        text-align:right;
                        width:115px;
                    ">

                        <span style="
                            display:inline-block;
                            background:${fondo};
                            color:${color};
                            padding:5px 10px;
                            border-radius:5px;
                            font-size:12px;
                            font-weight:bold;
                        ">
                            ${estado}
                        </span>

                    </td>

                </tr>

                ${detalleHTML ? `

                    <tr>

                        <td colspan="2" style="
                            padding:0 8px 12px;
                        ">

                            <div style="
                                background:${fondo};
                                color:${color};
                                border-left:3px solid ${color};
                                padding:10px 12px;
                                font-size:13px;
                                line-height:1.6;
                            ">
                                ${detalleHTML}
                            </div>

                        </td>

                    </tr>

                ` : ""}

            </table>

        `;

    }).join("");

}

// ======================================================
// TITULOS DE SECCIONES
// ======================================================

function qfmTituloCorreo(titulo) {

    return `

        <h3 style="
            background:#EDF3F8;
            color:#102B49;
            border-left:4px solid #2878C7;
            padding:12px 15px;
            margin-top:26px;
            margin-bottom:10px;
            font-size:16px;
        ">
            ${escaparHTML(titulo)}
        </h3>

    `;

}

// ======================================================
// NOTAS CON DOS DECIMALES
// ======================================================

function qfmNotaCorreo(valor) {

    if (!qfmNotaValida(valor)) {

        return "—";

    }

    return Number(valor).toLocaleString("es-ES", {

        minimumFractionDigits:2,
        maximumFractionDigits:2

    });

}

// ======================================================
// NUEVA PLANTILLA DE FEEDBACK
// ======================================================

qfmGenerarCorreo = function(a) {

    const resumen = obtenerTexto(
        document.getElementById("qfm-resumen-editable")?.value
        ?? a.comentarios
    );

    const mejoras = obtenerTexto(
        document.getElementById("qfm-improvements")?.value
        ?? a.feedbackMejoras
        ?? a.planAccion
    );

    const recomendacion = obtenerTexto(
        document.getElementById("qfm-recommendation")?.value
        ?? a.feedbackRecomendacion
    );

    const asunto =

        "Feedback Auditoría | " +
        a.agente +
        " - " +
        a.fechaAuditoria;

    const fechaLlamada = [

        a.fechaLlamada,
        a.horaLlamada

    ].filter(Boolean).join(" ");

    const html = `

        <div style="
            font-family:Arial,Helvetica,sans-serif;
            font-size:14px;
            color:#243247;
            max-width:850px;
            margin:auto;
            line-height:1.65;
            background:#FFFFFF;
        ">

            <!-- CABECERA -->

            <div style="
                background:#102B49;
                color:#FFFFFF;
                padding:25px;
                border-radius:8px;
            ">

                <div style="
                    font-size:11px;
                    letter-spacing:1.5px;
                    color:#C6D9EB;
                ">
                    QUALITY FEEDBACK MANAGER
                </div>

                <h2 style="
                    font-size:25px;
                    margin:8px 0;
                    color:#FFFFFF;
                ">
                    Feedback de calidad
                </h2>

                <p style="
                    margin:0;
                    color:#D4DFEB;
                ">
                    Evaluación individual de la interacción
                </p>

            </div>

            <!-- INTRODUCCION -->

            <p style="margin-top:24px">

                Hola, <strong>${escaparHTML(a.agente)}</strong>:

            </p>

            <p>

                Te trasladamos los resultados de la auditoría
                realizada sobre tu interacción con el cliente,
                con el objetivo de reconocer las buenas prácticas
                e identificar oportunidades de mejora.

            </p>

            <!-- DATOS DE LA AUDITORIA -->

            <table role="presentation" style="
                width:100%;
                border-collapse:collapse;
                background:#F5F8FB;
                border:1px solid #E1E7EF;
            ">

                ${[
                    ["Fecha de auditoría", a.fechaAuditoria],
                    ["Fecha y hora de llamada", fechaLlamada],
                    ["Skill", a.skill],
                    ["ID de llamada", a.idLlamada]
                ].map(([nombre, valor]) => `

                    <tr>

                        <td style="
                            padding:10px 14px;
                            color:#687789;
                            border-bottom:1px solid #E1E7EF;
                            width:40%;
                        ">
                            ${escaparHTML(nombre)}
                        </td>

                        <td style="
                            padding:10px 14px;
                            border-bottom:1px solid #E1E7EF;
                        ">

                            <strong>
                                ${escaparHTML(valor || "No disponible")}
                            </strong>

                        </td>

                    </tr>

                `).join("")}

            </table>

            <!-- RESUMEN -->

            ${qfmTituloCorreo("1. Resumen de la interacción")}

            <div style="
                background:#F7F9FC;
                border:1px solid #E1E7EF;
                border-radius:6px;
                padding:16px;
                line-height:1.8;
            ">

                ${qfmTextoCorreo(
                    resumen || "No se han registrado observaciones."
                )}

            </div>

            <!-- CONTENIDO -->

            ${qfmTituloCorreo("2. Evaluación de contenido")}

            <p style="color:#687789;font-size:13px">

                Valoración del cumplimiento de la normativa,
                el conocimiento operativo y la adecuación
                de la solución ofrecida.

            </p>

            ${qfmItemsCorreo(a, "contenido")}

            <!-- FORMA -->

            ${qfmTituloCorreo("3. Evaluación de forma")}

            <p style="color:#687789;font-size:13px">

                Valoración de las habilidades comunicativas,
                la actitud, la empatía y la conducción
                de la conversación.

            </p>

            ${qfmItemsCorreo(a, "forma")}

            <!-- RESULTADOS -->

            ${qfmTituloCorreo("4. Resultados de la auditoría")}

            <table role="presentation" style="
                width:100%;
                border-collapse:collapse;
                text-align:center;
                margin-top:15px;
            ">

                <tr style="
                    background:#102B49;
                    color:#FFFFFF;
                ">

                    <th style="padding:12px">
                        Contenido
                    </th>

                    <th style="padding:12px">
                        Forma
                    </th>

                    <th style="padding:12px">
                        Nota global
                    </th>

                </tr>

                <tr style="background:#EDF3F8">

                    ${[
                        a.contenido,
                        a.forma,
                        a.global
                    ].map(nota => `

                        <td style="
                            padding:20px 8px;
                            border:1px solid #E1E7EF;
                        ">

                            <strong style="
                                font-size:25px;
                                color:#102B49;
                            ">
                                ${qfmNotaCorreo(nota)}
                            </strong>

                            <br>

                            <span style="
                                font-size:11px;
                                color:#687789;
                            ">
                                sobre 100
                            </span>

                        </td>

                    `).join("")}

                </tr>

            </table>

            <!-- PUNTOS DE MEJORA -->

            ${mejoras ? `

                ${qfmTituloCorreo("5. Puntos de mejora")}

                <div style="
                    background:#FFF8ED;
                    border-left:4px solid #D69E2E;
                    padding:15px;
                    line-height:1.8;
                ">
                    ${qfmTextoCorreo(mejoras)}
                </div>

            ` : ""}

            <!-- RECOMENDACIONES -->

            ${recomendacion ? `

                ${qfmTituloCorreo(
                    mejoras
                        ? "6. Recomendaciones"
                        : "5. Recomendaciones"
                )}

                <div style="
                    background:#F0F6FC;
                    border-left:4px solid #2878C7;
                    padding:15px;
                    line-height:1.8;
                ">
                    ${qfmTextoCorreo(recomendacion)}
                </div>

            ` : ""}

            <!-- CIERRE -->

            <div style="
                border-top:1px solid #E1E7EF;
                margin-top:28px;
                padding-top:18px;
            ">

                <p>

                    Este feedback tiene un enfoque constructivo
                    y formativo, orientado a consolidar las buenas
                    prácticas y reforzar aquellos aspectos
                    susceptibles de mejora.

                </p>

                <p>

                    Quedamos a tu disposición para resolver
                    cualquier duda o acompañarte en el
                    proceso de mejora.

                </p>

                <p>

                    Gracias por tu implicación.

                </p>

                <p>

                    Un saludo,<br>

                    <strong style="color:#102B49">

                        Equipo de Calidad

                    </strong>

                </p>

            </div>

            <div style="
                background:#102B49;
                color:#D4DFEB;
                text-align:center;
                font-size:11px;
                padding:12px;
                border-radius:5px;
            ">

                QUALITY FEEDBACK MANAGER
                · Mejora continua del servicio

            </div>

        </div>

    `;

    const documento = new DOMParser().parseFromString(
        html,
        "text/html"
    );

    const contenido = documento.body.textContent
        .replace(/[ \t]+/g, " ")
        .replace(/\n\s*\n/g, "\n\n")
        .trim();

    return {

        destinatario: a.emailAgente || "",
        asunto,
        contenido,
        html,
        mejoras,
        recomendacion

    };

};

// ======================================================
// PERMITIR EDITAR EL RESUMEN ANTES DEL ENVIO
// ======================================================

const qfmMostrarFichaV19 = mostrarFicha;

mostrarFicha = function(a) {

    qfmMostrarFichaV19(a);

    // Los feedback enviados conservan su versión original.

    if (qfmFeedbackEnviado(a)) return;

    const cuerpo = document.getElementById(
        "qfm-modal-content"
    );

    if (!cuerpo) return;

    const resumen = cuerpo.querySelector(
        ".qfm-narrative"
    );

    if (!resumen) return;

    const editor = document.createElement("textarea");

    editor.id = "qfm-resumen-editable";

    editor.value = a.comentarios || "";

    editor.placeholder =
        "Introduce el resumen de la interacción...";

    editor.style.cssText = `
        width:100%;
        min-height:180px;
        padding:15px;
        box-sizing:border-box;
        border:1px solid #CCD6E0;
        border-radius:8px;
        background:#F8FAFC;
        color:#243247;
        font:inherit;
        line-height:1.7;
        resize:vertical;
    `;

    const aviso = document.createElement("p");

    aviso.textContent =
        "Puedes revisar y editar este resumen antes de enviar el feedback.";

    aviso.style.cssText = `
        font-size:12px;
        color:#718096;
        margin:5px 0 12px;
    `;

    resumen.replaceWith(editor);

    editor.before(aviso);

};

// ======================================================
// FIN DE LA ACTUALIZACION 1.9
// ======================================================

console.log(
    "QUALITY FEEDBACK MANAGER - VERSION 1.9 ACTIVA"
);
// ======================================================
// QUALITY FEEDBACK MANAGER
// VERSION DEMO 2.0
// ======================================================

// ENVIO SIMULADO - SIN SERVIDOR NI GMAIL

qfmEnviarCorreo = async function(a, correo, boton, estado) {

    if (qfmFeedbackEnviado(a)) return;

    boton.disabled = true;
    boton.textContent = "Procesando...";

    estado.textContent = "Simulando envio de feedback...";

    a.feedbackMejoras = correo.mejoras;
    a.feedbackRecomendacion = correo.recomendacion;

    a.feedbackEnvio = {
        fecha: new Date().toISOString(),
        destinatario: "agente@example.invalid",
        asunto: correo.asunto,
        contenido: correo.contenido,
        html: correo.html,
        notaContenido: a.contenido,
        notaForma: a.forma,
        notaGlobal: a.global,
        simulado: true
    };

    const guardado = guardarHistoricoLocal();

    qfmActualizarTodo();
    qfmActualizarHistoricoEnvios();

    estado.textContent = guardado
        ? "Envio simulado correctamente. Registrado en el historico."
        : "Envio simulado, pero no se pudo guardar el historico.";

    estado.style.color = guardado
        ? "#15966A"
        : "#C0392B";

    boton.textContent = "Feedback simulado";

};

// ======================================================
// GENERAR DATOS FICTICIOS
// ======================================================

function qfmDatosDemo() {

    const lista = [];

    for (let m = 9; m <= 11; m++) {

        for (let i = 1; i <= 12; i++) {

            for (let j = 0; j < 2; j++) {

                const id = `DEMO-${m}-${i}-${j}`;

                const contenido =
                    70 + ((i * 7 + j * 3 + (m - 9) * 5) % 31);

                const forma =
                    70 + ((i * 3 + j * 7 + (m - 9) * 8) % 31);

                const fecha = `${10 + j * 10}/${m}/2026`;

                const agente =
                    `Agente Demo ${String(i).padStart(2, "0")}`;

                const skills = [
                    "ATC_TARJETAS",
                    "ATC_PRESTAMOS",
                    "ATC_GENERAL"
                ];

                const motivos = [
                    "Consulta de saldo",
                    "Consulta de cuota",
                    "Informacion general"
                ];

                lista.push({

                    idLlamada: id,

                    agente: agente,

                    emailAgente:
                        `agente${i}@example.invalid`,

                    login: `demo${i}`,

                    auditor: "Equipo de Calidad",

                    fechaAuditoria: fecha,

                    fechaLlamada: fecha,

                    horaLlamada: "10:30",

                    mesArchivo:
                        `2026-${String(m).padStart(2, "0")}`,

                    skill: skills[i % 3],

                    motivo: "",

                    tipificacion: motivos[i % 3],

                    contenido: contenido,

                    forma: forma,

                    global: (contenido + forma) / 2,

                    respuestasContenido: [
                        "si",
                        "si",
                        "si",
                        "si",
                        contenido < 85
                            ? "Informacion incompleta"
                            : "si",
                        "si",
                        "si"
                    ],

                    respuestasForma: [
                        "si",
                        "si",
                        "si",
                        "si",
                        "si",
                        "si",
                        "si",
                        "si",
                        forma < 85
                            ? "Reforzar el cierre"
                            : "si"
                    ],

                    notasItemsContenido: [],

                    notasItemsForma: [],

                    pesosContenido: [],

                    pesosForma: [],

                    comentarios:
                        "Caso ficticio de demostracion. " +
                        "El cliente contacta para solicitar " +
                        "informacion sobre su contrato. " +
                        "El agente verifica la solicitud, " +
                        "consulta los sistemas y ofrece " +
                        "una respuesta al cliente.",

                    planAccion:
                        "Confirmar que el cliente comprende " +
                        "la solucion ofrecida antes de " +
                        "finalizar la llamada.",

                    comentariosForma: "",

                    comentariosContenido: "",

                    feedbackMejoras: "",

                    feedbackRecomendacion: ""

                });

            }

        }

    }

    return lista;

}

// ======================================================
// CARGAR DATOS DE DEMOSTRACION
// ======================================================

function qfmCargarDemo() {

    auditorias = qfmDatosDemo();

    guardarHistoricoLocal();

    qfmActualizarTodo();

    qfmActualizarHistoricoEnvios();

}

if (
    !auditorias.length ||
    auditorias.some(a =>
        !String(a.idLlamada).startsWith("DEMO-")
    )
) {

    qfmCargarDemo();

}

// ======================================================
// IDENTIFICACION VISUAL DE LA DEMO
// ======================================================

const demoBanner = document.createElement("div");

demoBanner.textContent =
    "DEMO CORPORATIVA | Datos ficticios | Envios simulados";

demoBanner.style.cssText = `
    padding:12px 40px;
    background:#EAF3FC;
    color:#14243A;
    font-weight:600;
    font-size:12px;
    border-bottom:1px solid #DCE7F2;
`;

document.querySelector(".topbar").after(demoBanner);

document.querySelector(".sidebar-footer small")
    .textContent = "Version DEMO 2.0";

// ======================================================
// DESACTIVAR IMPORTACION DE DATOS REALES
// ======================================================

const demoImport = document
    .getElementById("excel-file")
    .closest(".content-card");

demoImport.insertAdjacentHTML("beforeend", `

    <h2>Datos de demostracion</h2>

    <p>
        72 auditorias ficticias, 12 agentes
        y 3 meses de seguimiento.
        Puedes importar archivos Excel con datos
ficticios para probar la herramienta.
    </p>

    <button
        class="upload-button"
        id="demo-reset"
        type="button"
        style="border:0"
    >
        Restaurar datos de demostracion
    </button>

`);

document.getElementById("demo-reset").onclick = () => {

    qfmCargarDemo();

};

// ======================================================
// FIN VERSION DEMO 2.0
// ======================================================

console.log("QUALITY FEEDBACK MANAGER - DEMO 2.0 ACTIVA");
// ======================================================
// CONSULTAR AUDITORIAS DESDE EVOLUCION
// ======================================================

function qfmVerAuditoriasMes(mes) {

    const agente = document.getElementById(
        "qfm-filter-agent"
    ).value;

   const lista = auditorias.filter(a =>
    (!agente || normalizarTexto(a.agente) === agente) &&
    mesRegistro(a) === mes
);

    if (!lista.length) return;

    document.getElementById(
        "qfm-detalle-mensual"
    )?.remove();

    const ventana = document.createElement("div");

    ventana.id = "qfm-detalle-mensual";

    ventana.style.cssText = `
        position:fixed;
        inset:0;
        background:rgba(15,30,50,.65);
        z-index:9999;
        display:flex;
        align-items:center;
        justify-content:center;
        padding:25px;
    `;

    const nota = valor =>
        valor == null ? "—" : Number(valor).toFixed(2);

    ventana.innerHTML = `

        <div style="
            background:white;
            width:1050px;
            max-width:95%;
            max-height:85vh;
            overflow:auto;
            border-radius:14px;
            box-shadow:0 20px 60px rgba(0,0,0,.2);
        ">

            <div style="
                background:#14243A;
                color:white;
                padding:25px;
                border-radius:14px 14px 0 0;
                display:flex;
                justify-content:space-between;
                align-items:center;
            ">

                <div>
                    <h2>Detalle de auditorías</h2>

                    <p style="
                        margin-top:8px;
                        color:#C4D5E6;
                    ">
                        ${escaparHTML(lista[0].agente)}
                        · ${escaparHTML(etiquetaMes(mes))}
                    </p>
                </div>

                <button type="button"
                    id="qfm-cerrar-detalle"
                    style="
                        background:transparent;
                        border:0;
                        color:white;
                        font-size:26px;
                    ">
                    ×
                </button>

            </div>

            <div style="padding:25px">

                <p style="
                    color:#718096;
                    margin-bottom:20px;
                ">
                    ${lista.length} auditorías realizadas
                    durante el periodo seleccionado.
                </p>

                <div class="table-container">

                    <table class="audit-table">

                        <thead>
                            <tr>
                                <th>Fecha</th>
                                <th>Skill</th>
                                <th>Motivo</th>
                                <th>Contenido</th>
                                <th>Forma</th>
                                <th>Global</th>
                                <th>Acción</th>
                            </tr>
                        </thead>

                        <tbody>

                            ${lista.map((a, i) => `

                                <tr>

                                    <td>
                                        ${escaparHTML(a.fechaAuditoria)}
                                    </td>

                                    <td>
                                        ${escaparHTML(a.skill)}
                                    </td>

                                    <td>
                                        ${escaparHTML(
                                            a.motivo || a.tipificacion
                                        )}
                                    </td>

                                    <td>
                                        ${nota(a.contenido)}
                                    </td>

                                    <td>
                                        ${nota(a.forma)}
                                    </td>

                                    <td>
                                        <strong>
                                            ${nota(a.global)}
                                        </strong>
                                    </td>

                                    <td>
                                        <button type="button"
                                            class="select-audit"
                                            data-detalle="${i}">
                                            Ver auditoría
                                        </button>
                                    </td>

                                </tr>

                            `).join("")}

                        </tbody>

                    </table>

                </div>

            </div>

        </div>

    `;

    document.body.appendChild(ventana);

    ventana.querySelector(
        "#qfm-cerrar-detalle"
    ).onclick = () => ventana.remove();

    ventana.addEventListener("click", e => {
        if (e.target === ventana) ventana.remove();
    });

    ventana.querySelectorAll(
        "[data-detalle]"
    ).forEach(boton => {

        boton.onclick = () => {

            const a = lista[
                Number(boton.dataset.detalle)
            ];

            ventana.remove();

          seleccionarAuditoria(a.idLlamada);

        };

    });

}
// REACTIVAR IMPORTACION EXCEL EN DEMO

function qfmActivarImportacionDemo() {

    const input = document.getElementById("excel-file");

    if (!input) return;

    const tarjeta = input.closest(".content-card");

    if (tarjeta) {
        tarjeta.hidden = false;
        tarjeta.style.setProperty(
            "display", "block", "important"
        );
    }

    const boton = document.querySelector(
        'label[for="excel-file"]'
    );

    if (boton) {
        boton.hidden = false;
        boton.style.display = "inline-block";
        boton.textContent = "Seleccionar Excel de prueba";
    }

}
// REACTIVAR IMPORTACION EXCEL EN DEMO

function qfmActivarImportacionDemo() {

    const input = document.getElementById("excel-file");

    if (!input) return;

    const tarjeta = input.closest(".content-card");

    if (tarjeta) {
        tarjeta.hidden = false;
        tarjeta.style.setProperty(
            "display", "block", "important"
        );
    }

    const boton = document.querySelector(
        'label[for="excel-file"]'
    );

    if (boton) {
        boton.hidden = false;
        boton.style.display = "inline-block";
        boton.textContent = "Seleccionar Excel de prueba";
    }

}// REACTIVAR IMPORTACION EXCEL EN DEMO

function qfmActivarImportacionDemo() {

    const input = document.getElementById("excel-file");

    if (!input) return;

    const tarjeta = input.closest(".content-card");

    if (tarjeta) {
        tarjeta.hidden = false;
        tarjeta.style.setProperty(
            "display", "block", "important"
        );
    }

    const boton = document.querySelector(
        'label[for="excel-file"]'
    );

    if (boton) {
        boton.hidden = false;
        boton.style.display = "inline-block";
        boton.textContent = "Seleccionar Excel de prueba";
    }

}
// REACTIVAR IMPORTACION EXCEL EN DEMO

function qfmActivarImportacionDemo() {

    const input = document.getElementById("excel-file");

    if (!input) return;

    const tarjeta = input.closest(".content-card");

    if (tarjeta) {
        tarjeta.hidden = false;
        tarjeta.style.setProperty(
            "display", "block", "important"
        );
    }

    const boton = document.querySelector(
        'label[for="excel-file"]'
    );

    if (boton) {
        boton.hidden = false;
        boton.style.display = "inline-block";
        boton.textContent = "Seleccionar Excel de prueba";
    }

}

qfmActivarImportacionDemo();
