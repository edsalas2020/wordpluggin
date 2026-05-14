/* global Office, Word */

const API = "https://apisaddin.brulee.com.pe/api";

let documentosOriginales = [];
let rutaActual = [];
let documentoSeleccionado = null;

Office.onReady(function () {
    iniciar();
});

function iniciar() {
    setEstado("Add-in iniciado correctamente.");

    document.getElementById("btnInicio").onclick = irInicio;
    document.getElementById("btnAtras").onclick = volverAtras;
    document.getElementById("btnRecargar").onclick = cargarExplorador;
    document.getElementById("btnAbrirWord").onclick = abrirDocumentoWord;
    document.getElementById("btnSobrescribir").onclick = sobrescribirDocumento;
    document.getElementById("btnNuevaVersion").onclick = crearNuevaVersion;

    document.getElementById("txtBuscar").addEventListener("input", renderizarExplorador);

    cargarExplorador();
    detectarDocumentoAbiertoConReintentos();
}

async function detectarDocumentoAbiertoConReintentos() {
    for (let i = 1; i <= 8; i++) {
        const detectado = await detectarDocumentoAbierto();

        if (detectado) {
            return;
        }

        await esperar(1500);
    }

    setEstado("No se detectó el documento abierto. Puede seleccionarlo manualmente desde el explorador.", true);
}

async function detectarDocumentoAbierto() {
    try {
        const urlDocumento = Office.context.document.url;

        if (!urlDocumento) {
            console.log("Intento sin URL todavía...");
            return false;
        }

        console.log("URL documento Word:", urlDocumento);

        setEstado("Detectando documento abierto desde SharePoint...");

        const res = await fetch(
            `${API}/WordDocumentos/obtener-por-url?url=${encodeURIComponent(urlDocumento)}`
        );

        if (!res.ok) {
            console.log("Documento no encontrado por URL.");
            return false;
        }

        const data = await res.json();

        documentoSeleccionado = {
            tipo: "archivo",
            idDocumento: data.idDocumento,
            nombre: data.nombreArchivo,
            doc: data
        };

        document.getElementById("documentoSeleccionado").innerHTML =
            `<strong>${escapeHtml(data.nombreArchivo)}</strong><br>ID: ${data.idDocumento}`;

        await cargarVersiones(data.idDocumento);

        setEstado("✅ Documento detectado correctamente. Ya puede sobrescribir o crear nueva versión.");

        return true;

    } catch (error) {
        console.error(error);
        return false;
    }
}

function esperar(ms) {
    return new Promise(resolve => setTimeout(resolve, ms));
}

async function cargarExplorador() {
    try {
        setEstado("Cargando documentos...");

        const res = await fetch(`${API}/Documentos/explorador`);

        if (!res.ok) throw new Error(await res.text());

        documentosOriginales = await res.json();
        rutaActual = [];

        renderizarExplorador();

        setEstado("Documentos cargados correctamente.");
    } catch (error) {
        setEstado("❌ Error cargando explorador: " + error.message, true);
    }
}

function construirArbol() {
    const raiz = [];

    documentosOriginales.forEach(doc => {
        const cliente = limpiarTexto(doc.cliente || "Sin Cliente");
        const caso = limpiarTexto(doc.caso || "Sin Caso");
        const proyecto = limpiarTexto(doc.proyecto || "General");
        const tipo = limpiarTexto(doc.tipoDocumento || "Documentos");

        agregarCarpeta(raiz, cliente);
        agregarCarpeta(obtenerCarpeta(raiz, cliente).hijos, caso);
        agregarCarpeta(obtenerCarpeta(obtenerCarpeta(raiz, cliente).hijos, caso).hijos, proyecto);

        const carpetaProyecto = obtenerCarpeta(
            obtenerCarpeta(
                obtenerCarpeta(raiz, cliente).hijos,
                caso
            ).hijos,
            proyecto
        );

        agregarCarpeta(carpetaProyecto.hijos, tipo);

        const carpetaTipo = obtenerCarpeta(carpetaProyecto.hijos, tipo);

        if (doc.idDocumento > 0 && doc.nombreArchivo) {
            carpetaTipo.hijos.push({
                tipo: "archivo",
                idDocumento: doc.idDocumento,
                nombre: doc.nombreArchivo,
                doc: doc
            });
        }
    });

    ordenarNodos(raiz);
    return raiz;
}

function agregarCarpeta(lista, nombre) {
    if (!lista.some(x => x.tipo === "carpeta" && x.nombre === nombre)) {
        lista.push({
            tipo: "carpeta",
            nombre: nombre,
            hijos: []
        });
    }
}

function obtenerCarpeta(lista, nombre) {
    return lista.find(x => x.tipo === "carpeta" && x.nombre === nombre);
}

function ordenarNodos(lista) {
    lista.sort((a, b) => {
        if (a.tipo !== b.tipo) return a.tipo === "carpeta" ? -1 : 1;
        return a.nombre.localeCompare(b.nombre);
    });

    lista.forEach(x => {
        if (x.tipo === "carpeta") ordenarNodos(x.hijos);
    });
}

function obtenerNodosRuta() {
    let nodos = construirArbol();

    for (const parte of rutaActual) {
        const carpeta = nodos.find(x => x.tipo === "carpeta" && x.nombre === parte);
        if (!carpeta) return [];
        nodos = carpeta.hijos;
    }

    return nodos;
}

function renderizarExplorador() {
    const lista = document.getElementById("listaExplorador");
    const buscar = document.getElementById("txtBuscar").value.trim().toLowerCase();

    let nodos = buscar
        ? buscarEnArbol(construirArbol(), buscar)
        : obtenerNodosRuta();

    document.getElementById("rutaActual").innerHTML = "Ruta: /" + rutaActual.join("/");

    if (!nodos || nodos.length === 0) {
        lista.innerHTML = `<div class="item">No se encontraron documentos.</div>`;
        return;
    }

    let html = "";

    nodos.forEach((nodo, index) => {
        if (nodo.tipo === "carpeta") {
            html += `
                <div class="item item-carpeta" data-index="${index}">
                    📁 <strong>${escapeHtml(nodo.nombre)}</strong>
                </div>
            `;
        } else {
            html += `
                <div class="item item-archivo"
                     data-index="${index}"
                     data-id="${nodo.idDocumento}">
                    📄 <strong>${escapeHtml(nodo.nombre)}</strong><br>
                    <span class="small">ID: ${nodo.idDocumento}</span>
                </div>
            `;
        }
    });

    lista.innerHTML = html;

    document.querySelectorAll(".item-carpeta").forEach(el => {
        el.onclick = function () {
            const index = parseInt(this.getAttribute("data-index"));
            const carpeta = nodos[index];

            if (buscar) {
                document.getElementById("txtBuscar").value = "";
                rutaActual = [carpeta.nombre];
            } else {
                rutaActual.push(carpeta.nombre);
            }

            renderizarExplorador();
        };
    });

    document.querySelectorAll(".item-archivo").forEach(el => {
        el.onclick = function () {
            document.querySelectorAll(".item-archivo").forEach(x => x.classList.remove("selected"));
            this.classList.add("selected");

            const index = parseInt(this.getAttribute("data-index"));
            documentoSeleccionado = nodos[index];

            document.getElementById("documentoSeleccionado").innerHTML =
                `<strong>${escapeHtml(documentoSeleccionado.nombre)}</strong><br>ID: ${documentoSeleccionado.idDocumento}`;

            cargarVersiones(documentoSeleccionado.idDocumento);
            setEstado("Documento seleccionado.");
        };
    });
}

function buscarEnArbol(nodos, texto) {
    let resultado = [];

    nodos.forEach(nodo => {
        if (nodo.nombre.toLowerCase().includes(texto)) {
            resultado.push(nodo);
        }

        if (nodo.tipo === "carpeta") {
            resultado = resultado.concat(buscarEnArbol(nodo.hijos, texto));
        }
    });

    return resultado;
}

function irInicio() {
    rutaActual = [];
    document.getElementById("txtBuscar").value = "";
    renderizarExplorador();
}

function volverAtras() {
    if (rutaActual.length > 0) {
        rutaActual.pop();
        document.getElementById("txtBuscar").value = "";
        renderizarExplorador();
    }
}

async function abrirDocumentoWord() {
    try {
        if (!documentoSeleccionado) {
            setEstado("Debe seleccionar un documento.", true);
            return;
        }

        setEstado("Cargando documento en este Word...");

        const res = await fetch(`${API}/Documentos/descargar/${documentoSeleccionado.idDocumento}`);

        if (!res.ok) {
            throw new Error(await res.text());
        }

        const blob = await res.blob();
        const base64 = await blobToBase64(blob);

        await Word.run(async function (context) {
            context.document.body.insertFileFromBase64(
                base64,
                Word.InsertLocation.replace
            );

            await context.sync();
        });

        setEstado(
            "✅ Documento cargado en este Word.<br>" +
            "Ahora puede editarlo y luego usar Sobrescribir o Crear nueva versión."
        );

    } catch (error) {
        setEstado("❌ Error cargando documento: " + error.message, true);
    }
}

async function sobrescribirDocumento() {
    if (!documentoSeleccionado) {
        setEstado("Debe seleccionar o abrir un documento registrado.", true);
        return;
    }

    await enviarDocumentoActual(
        `${API}/WordDocumentos/sobrescribir/${documentoSeleccionado.idDocumento}`,
        "Sobrescribiendo documento seleccionado..."
    );
}

async function crearNuevaVersion() {
    if (!documentoSeleccionado) {
        setEstado("Debe seleccionar o abrir un documento registrado.", true);
        return;
    }

    await enviarDocumentoActual(
        `${API}/WordDocumentos/nueva-version/${documentoSeleccionado.idDocumento}`,
        "Creando nueva versión..."
    );
}

async function enviarDocumentoActual(url, mensaje) {
    try {
        setEstado("Leyendo documento Word actual...");

        const archivoBase64 = await obtenerDocumentoWordBase64();

        const body = {
            archivoBase64: archivoBase64,
            comentario: document.getElementById("txtComentario").value || "",
            nombreArchivo: documentoSeleccionado.nombre
        };

        setEstado(mensaje);

        const res = await fetch(url, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(body)
        });

        const texto = await res.text();

        if (!res.ok) throw new Error(texto);

        const data = JSON.parse(texto);

        if (data.idDocumentoNuevo) {
            documentoSeleccionado = {
                tipo: "archivo",
                idDocumento: data.idDocumentoNuevo,
                nombre: data.archivo,
                doc: data
            };

            document.getElementById("documentoSeleccionado").innerHTML =
                `<strong>${escapeHtml(data.archivo)}</strong><br>ID: ${data.idDocumentoNuevo}`;
        }

        setEstado(
            "✅ Operación realizada correctamente.<br>" +
            "Versión: " + (data.version || "") + "<br>" +
            "<a href='" + data.url + "' target='_blank'>Abrir en SharePoint</a>"
        );

        await cargarExplorador();
        await cargarVersiones(documentoSeleccionado.idDocumento);

    } catch (error) {
        setEstado("❌ Error: " + error.message, true);
    }
}

async function cargarVersiones(idDocumento) {
    try {
        const res = await fetch(`${API}/WordDocumentos/versiones/${idDocumento}`);

        if (!res.ok) {
            document.getElementById("listaVersiones").innerHTML = "Sin versiones registradas.";
            return;
        }

        const data = await res.json();

        if (!data || data.length === 0) {
            document.getElementById("listaVersiones").innerHTML = "Sin versiones registradas.";
            return;
        }

        let html = "";

        data.forEach(v => {
            html += `
                <div class="version-item">
                    <strong>v${v.versionNumero}</strong> - ${escapeHtml(v.nombreArchivo || "")}<br>
                    <span class="small">${escapeHtml(v.comentario || "")}</span><br>
                    <span class="small">${escapeHtml(v.usuarioRegistro || "")} - ${escapeHtml(v.fechaRegistro || "")}</span>
                </div>
            `;
        });

        document.getElementById("listaVersiones").innerHTML = html;
    } catch {
        document.getElementById("listaVersiones").innerHTML = "No se pudo cargar historial.";
    }
}

function obtenerDocumentoWordBase64() {
    return new Promise((resolve, reject) => {
        Office.context.document.getFileAsync(
            Office.FileType.Compressed,
            { sliceSize: 65536 },
            function (result) {
                if (result.status !== Office.AsyncResultStatus.Succeeded) {
                    reject(new Error("No se pudo obtener el archivo Word."));
                    return;
                }

                const file = result.value;
                const slices = [];
                let recibidos = 0;

                if (file.sliceCount === 0) {
                    file.closeAsync();
                    reject(new Error("El documento no tiene contenido."));
                    return;
                }

                for (let i = 0; i < file.sliceCount; i++) {
                    file.getSliceAsync(i, function (sliceResult) {
                        if (sliceResult.status !== Office.AsyncResultStatus.Succeeded) {
                            file.closeAsync();
                            reject(new Error("No se pudo leer una parte del documento."));
                            return;
                        }

                        slices[i] = sliceResult.value.data;
                        recibidos++;

                        if (recibidos === file.sliceCount) {
                            file.closeAsync();

                            const bytes = [];

                            for (let s = 0; s < slices.length; s++) {
                                for (let b = 0; b < slices[s].length; b++) {
                                    bytes.push(slices[s][b]);
                                }
                            }

                            let binary = "";
                            const chunkSize = 8192;

                            for (let i = 0; i < bytes.length; i += chunkSize) {
                                const chunk = bytes.slice(i, i + chunkSize);
                                binary += String.fromCharCode.apply(null, chunk);
                            }

                            resolve(btoa(binary));
                        }
                    });
                }
            }
        );
    });
}

function blobToBase64(blob) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();

        reader.onloadend = function () {
            const dataUrl = String(reader.result);
            resolve(dataUrl.split(",")[1]);
        };

        reader.onerror = reject;
        reader.readAsDataURL(blob);
    });
}

function setEstado(msg, error = false) {
    const el = document.getElementById("estado");

    if (!el) {
        console.log(msg);
        return;
    }

    el.innerHTML = msg;

    el.classList.remove("estado-ok");
    el.classList.remove("estado-error");

    if (error) {
        el.classList.add("estado-error");
    } else {
        el.classList.add("estado-ok");
    }
}

function limpiarTexto(valor) {
    return String(valor || "").trim();
}

function escapeHtml(texto) {
    return String(texto || "")
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;")
        .replaceAll("'", "&#039;");
}
