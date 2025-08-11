document.addEventListener('DOMContentLoaded', () => {

    // --- SELECCIÓN DE ELEMENTOS DEL DOM ---
    const form = document.getElementById('planificacionForm');
    const gradoSelect = document.getElementById('grado');
    const btnGenerarSituacion = document.getElementById('btnGenerarSituacion');
    const btnGuardar = document.getElementById('btnGuardar');
    const btnCargar = document.getElementById('btnCargar');
    const btnExportarDocx = document.getElementById('btnExportarDocx');
    const btnExportarPdf = document.getElementById('btnExportarPdf');
    const btnLimpiar = document.getElementById('btnLimpiar');
    const btnAnadirSecuencia = document.getElementById('btnAnadirSecuencia');
    const contenedorSecuencias = document.getElementById('contenedor-secuencias');
    const loadingOverlay = document.getElementById('loading-overlay');
    const notification = document.getElementById('notification');

    // --- CONFIGURACIÓN Y ESTADO GLOBAL ---
    const API_KEY = 'TU_API_KEY_DE_GOOGLE_GEMINI';
    let datosGradoSeleccionado = null;
    let panelSugerenciasActivo = null;

    // --- LÓGICA DE SUGERENCIAS CURRICULARES ---

    const limpiarTextoParaComparacion = (texto) => {
        if (!texto || typeof texto !== 'string') return '';
        return texto
            .replace(/<strong>/g, '')
            .replace(/<\/strong>/g, '')
            .replace(/<b>/g, '')
            .replace(/<\/b>/g, '')
            .replace(/\s+/g, ' ') // Normaliza espacios y saltos de línea a un solo espacio
            .trim();
    };

    const mostrarSugerencias = (inputElement) => {
        ocultarSugerencias();
        if (!datosGradoSeleccionado) return;
        const tipoDato = inputElement.dataset.tipo;
        const panel = inputElement.parentElement.querySelector('.panel-sugerencias');
        if (!panel) return;

        let opciones = [];
        if (tipoDato === 'titulosUnidad') {
            opciones = datosGradoSeleccionado.titulosUnidad || [];
        } else if (tipoDato.startsWith('indicadores_')) {
            const compKey = tipoDato.replace('indicadores_', '');
            opciones = datosGradoSeleccionado.competencias[compKey]?.indicadores || [];
        } else if (['conceptos', 'procedimientos', 'actitudesValores', 'ejesTransversales'].includes(tipoDato)) {
            opciones = (datosGradoSeleccionado.contenidos && datosGradoSeleccionado.contenidos[tipoDato]) || datosGradoSeleccionado[tipoDato] || [];
        }

        // Corrección: Limpiar todo el texto existente a la vez para una comparación robusta
        const textoCompletoExistenteLimpio = limpiarTextoParaComparacion(inputElement.value);

        if (!opciones || opciones.length === 0) return;

        panel.innerHTML = opciones.map(opcion => {
            const opcionLimpia = limpiarTextoParaComparacion(opcion);
            // Corrección: Comprobar si la opción limpia ya está incluida en el texto completo
            const estaUsado = textoCompletoExistenteLimpio.includes(opcionLimpia) && opcionLimpia.length > 0;
            const claseItem = estaUsado ? 'item-sugerencia usado' : 'item-sugerencia';
            const valorOriginal = opcion.replace(/<strong>/g, '<b>').replace(/<\/strong>/g, '</b>').replace(/"/g, '&quot;');
            const valorHtml = opcion.replace(/<b>(.*?)<\/b>/g, '<strong>$1</strong>');
            
            return `<div class="${claseItem}" data-valor="${valorOriginal}">${valorHtml}</div>`;
        }).join('');

        panel.classList.add('visible');
        panelSugerenciasActivo = panel;
    };

    const ocultarSugerencias = () => { if (panelSugerenciasActivo) { panelSugerenciasActivo.classList.remove('visible'); panelSugerenciasActivo = null; } };

    const limpiarCamposCurriculares = () => {
        const idsParaLimpiar = [ 'titulo_unidad', 'ejes_transversales', 'contenidos_conceptos', 'contenidos_procedimientos', 'contenidos_actitudes', 'estrategias', 'situacion_aprendizaje' ];
        for (let i = 1; i <= 7; i++) { idsParaLimpiar.push(`indicadores_cef${i}`); idsParaLimpiar.push(`competencia_cef${i}`); }
        idsParaLimpiar.forEach(id => { const el = document.getElementById(id); if (el) el.value = ''; });
    };

    const handleGradeChange = () => {
        ocultarSugerencias();
        limpiarCamposCurriculares();
        const gradoKey = gradoSelect.value;
        if (!gradoKey || !CURRICULUM_DATA[gradoKey] || Object.keys(CURRICULUM_DATA[gradoKey]).length === 0) { datosGradoSeleccionado = null; return; }
        datosGradoSeleccionado = CURRICULUM_DATA[gradoKey];
        showNotification(`Datos para '${datosGradoSeleccionado.nombre}' cargados.`);
        for (const compKey in datosGradoSeleccionado.competencias) {
            const compTextarea = document.getElementById(`competencia_${compKey}`);
            if (compTextarea) compTextarea.value = datosGradoSeleccionado.competencias[compKey]?.descripcion || '';
        }
    };
    
    // --- LÓGICA DE SECUENCIAS Y FORMULARIO ---
    const anadirSecuenciaDidactica = () => {
        const ultimoContenedor = contenedorSecuencias.querySelector('.secuencia-container:last-child');
        const nuevoIndex = parseInt(ultimoContenedor.dataset.sequenceIndex) + 1;
        const nuevoContenedor = ultimoContenedor.cloneNode(true);
        nuevoContenedor.dataset.sequenceIndex = nuevoIndex;
        nuevoContenedor.querySelectorAll('input, textarea').forEach(el => {
            const oldName = el.getAttribute('name');
            if (oldName) { const newName = oldName.replace(`secuencia_${nuevoIndex - 1}_`, `secuencia_${nuevoIndex}_`); el.name = newName; if (el.id) el.id = newName; }
            el.value = '';
            if (el.classList.contains('input-titulo-secuencia')) el.placeholder = "Escribe el título aquí...";
        });
        const numSpan = nuevoContenedor.querySelector('.seq-num');
        if (numSpan) numSpan.textContent = nuevoIndex;
        contenedorSecuencias.appendChild(nuevoContenedor);
        showNotification(`Secuencia Didáctica #${nuevoIndex} añadida.`);
    };

    const getFormDataForStorage = () => {
        const formData = new FormData(form);
        const data = Object.fromEntries(formData.entries());
        data.secuencias = [];
        const secuenciasContainers = document.querySelectorAll('.secuencia-container');
        secuenciasContainers.forEach((container, index) => {
            const seqIndex = index + 1;
            const seqData = {};
            const campos = ['fecha', 'titulo', 'inicio_act', 'inicio_evi', 'inicio_tec', 'inicio_rec', 'inicio_meta', 'desarrollo_act', 'desarrollo_evi', 'desarrollo_tec', 'desarrollo_rec', 'desarrollo_meta', 'cierre_act', 'cierre_evi', 'cierre_tec', 'cierre_rec', 'cierre_meta'];
            campos.forEach(campo => { seqData[campo] = formData.get(`secuencia_${seqIndex}_${campo}`); });
            seqData.num = seqIndex;
            data.secuencias.push(seqData);
        });
        return data;
    };

    const setFormData = (data) => {
        limpiarFormulario(false);
        for (const key in data) {
            // Limpiamos el HTML para la visualización en el formulario
            if (typeof data[key] === 'string') {
                 let textoLimpio = data[key].replace(/<b>/g, '').replace(/<\/b>/g, '').replace(/<strong>/g, '').replace(/<\/strong>/g, '');
                 if (form.elements[key] && key !== 'secuencias') { form.elements[key].value = textoLimpio || ''; }
            } else {
                 if (form.elements[key] && key !== 'secuencias') { form.elements[key].value = data[key] || ''; }
            }
        }
        if (data.grado) { gradoSelect.value = data.grado; handleGradeChange(); }
        if (data.secuencias && data.secuencias.length > 0) {
            while (contenedorSecuencias.children.length < data.secuencias.length) {
                anadirSecuenciaDidactica();
            }
            const allContainers = contenedorSecuencias.querySelectorAll('.secuencia-container');
            allContainers.forEach((container, index) => {
                const seqData = data.secuencias[index];
                if (!seqData) return;
                const seqIndex = index + 1;
                for (const key in seqData) {
                    const inputName = `secuencia_${seqIndex}_${key}`;
                    const input = container.querySelector(`[name="${inputName}"]`);
                    if (input) input.value = seqData[key] || '';
                }
            });
        }
    };
    
    const limpiarFormulario = (recargar = true) => {
        if (recargar) { window.location.reload(); }
        else {
            form.reset();
            const primerContenedor = contenedorSecuencias.querySelector('.secuencia-container:first-child')?.cloneNode(true);
            contenedorSecuencias.innerHTML = '';
            if (primerContenedor) {
                primerContenedor.querySelectorAll('input, textarea').forEach(el => el.value = '');
                primerContenedor.querySelector('.seq-num').textContent = '1';
                contenedorSecuencias.appendChild(primerContenedor);
            }
            handleGradeChange();
        }
    };
    
    // --- GUARDADO Y CARGA ---
    const getPlanificacionesGuardadas = () => JSON.parse(localStorage.getItem('mis_planificaciones_v2.8')) || [];
    const guardarPlanificacionesEnStorage = (planificaciones) => localStorage.setItem('mis_planificaciones_v2.8', JSON.stringify(planificaciones));
    
    const guardarPlanificacionActual = () => {
        const nombrePlan = prompt("Introduce un nombre para esta planificación:", document.getElementById('titulo_unidad').value || "Sin Título");
        if (!nombrePlan) return;
        const planificaciones = getPlanificacionesGuardadas();
        // Para el guardado, obtenemos los datos originales CON HTML
        const datosConHtml = getFormDataForStorage();
        // Reconstruimos el contenido con formato para guardarlo correctamente
        const camposConFormato = ['contenidos_conceptos', 'contenidos_procedimientos', 'contenidos_actitudes', 'ejes_transversales'];
        for(let i=1; i<=7; i++) camposConFormato.push(`indicadores_cef${i}`);
        
        camposConFormato.forEach(key => {
            const el = document.getElementById(key);
            if (el) {
                const tipoDato = el.dataset.tipo;
                datosConHtml[key] = reconstruirContenidoConFormato(el.value, tipoDato, false); // Guardar con HTML
            }
        });

        planificaciones.push({ id: Date.now(), nombre: nombrePlan, fecha: new Date().toLocaleString(), datos: datosConHtml });
        guardarPlanificacionesEnStorage(planificaciones);
        showNotification(`Planificación "${nombrePlan}" guardada.`);
    };

    const crearYMostrarModalRecuperacion = () => {
        const planificaciones = getPlanificacionesGuardadas();
        if (planificaciones.length === 0) { showNotification("No hay planificaciones guardadas.", "error"); return; }
        let listaHtml = planificaciones.map(p => `<div class="plan-guardada"><span>${p.nombre} (${p.fecha})</span><div><button data-id="${p.id}" class="btn-cargar-item">Cargar</button><button data-id="${p.id}" class="btn-borrar-item">Borrar</button></div></div>`).join('');
        const modalHtml = `<div class="modal-overlay" id="modal-recuperacion"><div class="modal-contenido"><h2>Cargar Planificación</h2><div id="lista-planificaciones">${listaHtml}</div><button id="btn-cerrar-modal">Cerrar</button></div></div>`;
        document.body.insertAdjacentHTML('beforeend', modalHtml);
        const modal = document.getElementById('modal-recuperacion');
        modal.addEventListener('click', (e) => {
            if (e.target.id === 'btn-cerrar-modal' || e.target.classList.contains('modal-overlay')) { modal.remove(); }
            else if (e.target.matches('.btn-cargar-item')) {
                const planId = e.target.dataset.id;
                const plan = getPlanificacionesGuardadas().find(p => p.id == planId);
                if (plan) { setFormData(plan.datos); showNotification(`Planificación "${plan.nombre}" cargada.`); modal.remove(); }
            } else if (e.target.matches('.btn-borrar-item')) {
                if (!confirm("¿Estás seguro de que quieres borrar esta planificación?")) return;
                const planId = e.target.dataset.id;
                const nuevasPlanificaciones = getPlanificacionesGuardadas().filter(p => p.id != planId);
                guardarPlanificacionesEnStorage(nuevasPlanificaciones);
                modal.remove();
                crearYMostrarModalRecuperacion();
                showNotification("Planificación borrada.");
            }
        });
    };

    // --- IA Y EXPORTACIÓN ---
    const generarSituacionAprendizaje = async () => { /* Código sin cambios, depende de implementación de API */ };
    
    function generateWordProcessingML(text) {
        if (!text || typeof text !== 'string') return '';
        const escapeXml = (str) => str.replace(/[<>&'"]/g, c => ({'<':'&lt;','>':'&gt;','&':'&amp;','\'':'&apos;','"':'&quot;'})[c]);
        const sanitizedText = text.replace(/<strong>/g, '<b>').replace(/<\/strong>/g, '</b>');
        const lines = sanitizedText.split('\n');
        return lines.map(line => {
            if (line.trim() === '') return '<w:p/>';
            const segments = line.split(/(<b>|<\/b>)/g).filter(Boolean);
            let runsXml = ''; let isBold = false;
            segments.forEach(segment => {
                if (segment === '<b>') isBold = true;
                else if (segment === '</b>') isBold = false;
                else {
                    const properties = isBold ? '<w:rPr><w:b/></w:rPr>' : '';
                    runsXml += `<w:r>${properties}<w:t xml:space="preserve">${escapeXml(segment)}</w:t></w:r>`;
                }
            });
            return `<w:p>${runsXml}</w:p>`;
        }).join('');
    }

    const reconstruirContenidoConFormato = (textoDelTextarea, tipoDato, paraWord = true) => {
    if (!textoDelTextarea || !datosGradoSeleccionado) {
        return paraWord ? generateWordProcessingML(textoDelTextarea) : textoDelTextarea;
    }

    let opcionesOriginales = [];
    if (tipoDato.startsWith('indicadores_')) {
        const compKey = tipoDato.replace('indicadores_', '');
        opcionesOriginales = datosGradoSeleccionado.competencias[compKey]?.indicadores || [];
    } else if (['conceptos', 'procedimientos', 'actitudesValores', 'ejesTransversales'].includes(tipoDato)) {
        opcionesOriginales = (datosGradoSeleccionado.contenidos && datosGradoSeleccionado.contenidos[tipoDato]) || datosGradoSeleccionado[tipoDato] || [];
    } else {
        // Para campos sin lista de sugerencias, simplemente procesar.
        return paraWord ? generateWordProcessingML(textoDelTextarea) : textoDelTextarea;
    }

    // --- INICIO DE LA NUEVA LÓGICA DE RECONSTRUCCIÓN ---
    let contenidoReconstruido = textoDelTextarea;

    // Iteramos sobre cada opción posible de la base de datos
    opcionesOriginales.forEach(opcionConFormato => {
        // Creamos la versión limpia de la opción de la BD
        const opcionLimpia = opcionConFormato.replace(/<b>|<\/b>|<strong>|<\/strong>/g, '');
        
        // Si el texto del textarea contiene la versión limpia de la opción,
        // reemplazamos esa parte limpia con la versión que sí tiene formato <b>.
        if (contenidoReconstruido.includes(opcionLimpia)) {
            contenidoReconstruido = contenidoReconstruido.replace(opcionLimpia, opcionConFormato);
        }
    });
    // --- FIN DE LA NUEVA LÓGICA DE RECONSTRUCCIÓN ---

    // Finalmente, convertimos el resultado a XML de Word si es necesario.
    return paraWord ? generateWordProcessingML(contenidoReconstruido) : contenidoReconstruido;
};

    const getFormDataForExport = () => {
    // 1. Obtiene TODOS los datos del formulario en un objeto plano inicial.
    const formData = getFormDataForStorage(); 
    const dataParaExportar = {};

    // 2. Procesa los campos principales del formulario
    const camposConFormato = [
        'situacion_aprendizaje', 'ejes_transversales', 'contenidos_conceptos',
        'contenidos_procedimientos', 'contenidos_actitudes', 'estrategias'
    ];
    for (let i = 1; i <= 7; i++) {
        camposConFormato.push(`indicadores_cef${i}`);
    }

    for (const key in formData) {
        if (key === 'secuencias' || key.startsWith('secuencia_')) continue; // Ignoramos secuencias y grado por ahora

        // ---- INICIO DE LA CORRECCIÓN CLAVE ----
        if (key === 'grado') {
            const gradoSelectEl = document.getElementById('grado');
            if (gradoSelectEl.selectedIndex >= 0) {
                dataParaExportar.grado = gradoSelectEl.options[gradoSelectEl.selectedIndex].text;
            }
            continue; // Saltamos a la siguiente iteración para no sobreescribirlo
        }
        // ---- FIN DE LA CORRECCIÓN CLAVE ----

        if (camposConFormato.includes(key)) {
            const el = document.getElementById(key);
            const tipoDato = el ? el.dataset.tipo : key;
            dataParaExportar[key] = reconstruirContenidoConFormato(formData[key], tipoDato);
        } else {
            // Copia campos simples
            dataParaExportar[key] = formData[key];
        }
    }
    
    // 3. Construye el array 'secuencias' de forma correcta.
    dataParaExportar.secuencias = [];
    if (formData.secuencias) {
        formData.secuencias.forEach(seqData => {
            const nuevaSecuencia = {};
            for (const campo in seqData) {
                if (campo === 'num') {
                    nuevaSecuencia.num = seqData.num;
                } else if (seqData[campo]) {
                    nuevaSecuencia[campo] = generateWordProcessingML(seqData[campo]);
                } else {
                     nuevaSecuencia[campo] = '';
                }
            }
            dataParaExportar.secuencias.push(nuevaSecuencia);
        });
    }

    // 4. Depuración (puedes comentarlo o eliminarlo una vez que todo funcione)
    console.log('--- DATOS FINALES (VERSIÓN FINAL) ---');
    console.log(JSON.parse(JSON.stringify(dataParaExportar)));

    return dataParaExportar;
};


    function saveAs(blob, filename) {
        const link = document.createElement('a');
        const url = URL.createObjectURL(blob);
        link.href = url;
        link.download = filename;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        URL.revokeObjectURL(url);
    }

    const exportarAWord = () => {
        showLoading();
        fetch('template.docx')
            .then(response => {
                if (!response.ok) {
                    throw new Error("No se pudo cargar la plantilla 'template.docx'. Asegúrate de que el archivo existe en la misma carpeta que 'index.html'.");
                }
                return response.arrayBuffer();
            })
            .then(content => {
                const zip = new PizZip(content);
                const doc = new docxtemplater(zip, {
                    paragraphLoop: true,
                    // El parser es crucial para que las etiquetas {@raw} funcionen correctamente
                    parser: (tag) => ({
                        get(scope) {
                            if (tag === '.') return scope;
                            return scope[tag];
                        },
                    }),
                });

                const data = getFormDataForExport();
                // ---- INICIO DE CÓDIGO DE DEPURACIÓN ----
console.log('--- DATOS FINALES PARA EXPORTAR (lo que ve docxtemplater) ---');
console.log(JSON.parse(JSON.stringify(data)));
// ---- FIN DE CÓDIGO DE DEPURACIÓN --
                doc.render(data);

                const out = doc.getZip().generate({
                    type: "blob",
                    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                });
                
                const nombreArchivo = (document.getElementById('titulo_unidad').value || 'planificacion') + '.docx';
                saveAs(out, nombreArchivo);
                showNotification("¡Exportación a .DOCX completada!");
            })
            .catch(error => {
                console.error("Error al exportar a DOCX: ", error);
                showNotification(error.message, "error");
            })
            .finally(() => {
                hideLoading();
            });
    };
    
    // --- FUNCIONES DE UI ---
    const exportarAPdf = () => { showNotification("Prepara la ventana de impresión para guardar como PDF."); window.print(); };
    const showLoading = () => loadingOverlay.classList.remove('hidden');
    const hideLoading = () => loadingOverlay.classList.add('hidden');
    const showNotification = (message, type = 'success') => {
        notification.textContent = message;
        notification.className = type === 'error' ? 'error' : 'success';
        notification.classList.remove('hidden');
        setTimeout(() => notification.classList.add('hidden'), 5000);
    };

    // --- EVENT LISTENERS ---
    gradoSelect.addEventListener('change', handleGradeChange);
    
    form.addEventListener('focusin', e => {
        if (e.target.matches('.con-sugerencia')) {
            mostrarSugerencias(e.target);
        }
    });

    form.addEventListener('mousedown', e => {
        if (e.target.matches('.item-sugerencia') && !e.target.classList.contains('usado')) {
            e.preventDefault(); 
            const panel = e.target.parentElement;
            const inputDestino = panel.parentElement.querySelector('.con-sugerencia');
            if (inputDestino) {
                const textoOriginalConHtml = e.target.dataset.valor;
                // Mejora: Insertar siempre el texto limpio en el textarea
                const textoLimpioParaMostrar = textoOriginalConHtml.replace(/<b>|<\/b>|<strong>|<\/strong>/g, '');

                const valorActual = inputDestino.value;
                if (inputDestino.tagName === 'INPUT') {
                    inputDestino.value = textoLimpioParaMostrar;
                } else {
                    inputDestino.value = (valorActual.trim() ? valorActual + '\n' : '') + textoLimpioParaMostrar;
                }
                mostrarSugerencias(inputDestino);
            }
        }
    });
    
    document.addEventListener('click', e => {
        const esInputWrapper = e.target.closest('.input-wrapper');
        const esPanelSugerencias = e.target.closest('.panel-sugerencias');
        if (!esInputWrapper && !esPanelSugerencias) {
            ocultarSugerencias();
        }
    });
    
    // Para que los cambios se reflejen en tiempo real al escribir
    form.addEventListener('input', e => {
        if (e.target.matches('.con-sugerencia')) {
             mostrarSugerencias(e.target);
        }
    });

    btnAnadirSecuencia.addEventListener('click', anadirSecuenciaDidactica);
    btnGuardar.addEventListener('click', guardarPlanificacionActual);
    btnCargar.addEventListener('click', crearYMostrarModalRecuperacion);
    btnLimpiar.addEventListener('click', () => { if (confirm("¿Estás seguro de que quieres limpiar todo el formulario? Se perderán los datos no guardados.")) { limpiarFormulario(true); } });
    btnGenerarSituacion.addEventListener('click', generarSituacionAprendizaje);
    btnExportarDocx.addEventListener('click', exportarAWord);
    btnExportarPdf.addEventListener('click', exportarAPdf);
});