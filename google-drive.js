// ==================== INTEGRACIÓN CON GOOGLE DRIVE API ====================
// Archivo: google-drive.js
// Descripción: Manejo completo de autenticación y sincronización con Google Drive

// ==================== CONFIGURACIÓN DE LA API ====================

// IMPORTANTE: Reemplaza estos valores con tus credenciales de Google Cloud Console
const GOOGLE_CONFIG = {
    // ID de cliente OAuth 2.0 (obtener en Google Cloud Console)
    CLIENT_ID: '736950376547-5e6ot6i5menbqag1ucbb0p9p2maj5e10.apps.googleusercontent.com',
    
    // API Key (obtener en Google Cloud Console)
    API_KEY: 'AIzaSyBd0s8g2t3bSMpOmUjfVgwEp2YataXvJjc',
    
    // Alcances de permisos necesarios
    SCOPES: 'https://www.googleapis.com/auth/drive.file',
    
    // Discovery docs para la API de Drive
    DISCOVERY_DOCS: ['https://www.googleapis.com/discovery/v1/apis/drive/v3/rest']
};

// ==================== VARIABLES GLOBALES DE GOOGLE DRIVE ====================

let gapiIniciado = false;
let gisIniciado = false;
let tokenClient;
let accessToken = null;
let driveFileId = null; // ID del archivo de inventario en Drive

// ==================== INICIALIZACIÓN DE GOOGLE API ====================

/**
 * Inicializa la biblioteca GAPI (Google API)
 */
function inicializarGAPI() {
    gapi.load('client', async () => {
        try {
            await gapi.client.init({
                apiKey: GOOGLE_CONFIG.API_KEY,
                discoveryDocs: GOOGLE_CONFIG.DISCOVERY_DOCS
            });
            gapiIniciado = true;
            debugLog('✅ GAPI inicializado correctamente');
            verificarEstadoGoogleDrive();
        } catch (error) {
            console.error('Error al inicializar GAPI:', error);
            mostrarToast('Error al inicializar Google Drive', 'error');
        }
    });
}

/**
 * Inicializa el cliente de identidad de Google (GIS)
 */
function inicializarGIS() {
    tokenClient = google.accounts.oauth2.initTokenClient({
        client_id: GOOGLE_CONFIG.CLIENT_ID,
        scope: GOOGLE_CONFIG.SCOPES,
        callback: manejarRespuestaAutorizacion
    });
    gisIniciado = true;
    debugLog('✅ GIS inicializado correctamente');
}

/**
 * Verifica si las APIs de Google están listas
 * @returns {boolean} True si están listas
 */
function googleAPIListos() {
    return gapiIniciado && gisIniciado;
}

// ==================== AUTENTICACIÓN ====================

/**
 * Conecta con Google Drive (solicita permisos al usuario)
 */
function conectarGoogleDrive() {
    if (!googleAPIListos()) {
        mostrarToast('Google Drive no está disponible. Verifica la configuración.', 'warning');
        return;
    }

    // Solicitar el token de acceso
    tokenClient.requestAccessToken();
}

/**
 * Maneja la respuesta de autorización de Google
 * @param {Object} response - Respuesta de autorización
 */
function manejarRespuestaAutorizacion(response) {
    if (response.error) {
        console.error('Error de autorización:', response);
        mostrarToast('Error al conectar con Google Drive', 'error');
        actualizarEstadoDrive(false);
        return;
    }

    accessToken = response.access_token;
    debugLog('✅ Autenticación exitosa con Google Drive');
    mostrarToast('Conectado a Google Drive exitosamente', 'success');
    
    // Actualizar UI
    actualizarEstadoDrive(true);
    
    // Habilitar botón de sincronización
    const btnSync = document.getElementById('btn-sync-drive');
    if (btnSync) {
        btnSync.disabled = false;
    }

    // Buscar o crear archivo de inventario
    buscarArchivoInventario();
}

/**
 * Desconecta de Google Drive (revoca el token)
 */
function desconectarGoogleDrive() {
    if (accessToken) {
        google.accounts.oauth2.revoke(accessToken, () => {
            debugLog('Token revocado');
        });
        accessToken = null;
        driveFileId = null;
        actualizarEstadoDrive(false);
        mostrarToast('Desconectado de Google Drive', 'info');
    }
}

/**
 * Verifica si está conectado a Google Drive
 * @returns {boolean} True si está conectado
 */
function estaConectadoDrive() {
    return accessToken !== null;
}

// ==================== ACTUALIZACIÓN DE UI ====================

/**
 * Actualiza el indicador visual de estado de Google Drive
 * @param {boolean} conectado - True si está conectado
 */
function actualizarEstadoDrive(conectado) {
    const driveStatus = document.getElementById('drive-status');
    const driveStatusText = document.getElementById('drive-status-text');
    const syncIndicator = document.getElementById('sync-indicator');

    if (conectado) {
        driveStatus.classList.add('connected');
        driveStatusText.textContent = 'Conectado a Drive';
        syncIndicator.classList.remove('syncing');
        syncIndicator.classList.add('synced');
    } else {
        driveStatus.classList.remove('connected');
        driveStatusText.textContent = 'No conectado';
        syncIndicator.classList.remove('synced', 'syncing');
    }
}

/**
 * Muestra indicador de sincronización en progreso
 */
function mostrarSincronizando() {
    const syncIndicator = document.getElementById('sync-indicator');
    const driveStatusText = document.getElementById('drive-status-text');
    
    syncIndicator.classList.add('syncing');
    syncIndicator.classList.remove('synced');
    driveStatusText.textContent = 'Sincronizando...';
}

/**
 * Muestra indicador de sincronización completada
 */
function mostrarSincronizado() {
    const syncIndicator = document.getElementById('sync-indicator');
    const driveStatusText = document.getElementById('drive-status-text');
    
    syncIndicator.classList.remove('syncing');
    syncIndicator.classList.add('synced');
    driveStatusText.textContent = 'Sincronizado';
}

// ==================== OPERACIONES CON ARCHIVOS ====================

/**
 * Busca el archivo de inventario en Google Drive
 */
async function buscarArchivoInventario() {
    if (!estaConectadoDrive()) {
        mostrarToast('Debes conectarte a Google Drive primero', 'warning');
        return;
    }

    try {
        const response = await gapi.client.drive.files.list({
            q: "name='inventario_sistema_ventas.xlsx' and trashed=false",
            fields: 'files(id, name)',
            spaces: 'drive'
        });

        const files = response.result.files;
        if (files && files.length > 0) {
            driveFileId = files[0].id;
            debugLog('📁 Archivo de inventario encontrado:', driveFileId);
            mostrarToast('Archivo de inventario encontrado en Drive', 'info');
        } else {
            debugLog('📁 No se encontró archivo de inventario');
        }
    } catch (error) {
        console.error('Error al buscar archivo:', error);
        mostrarToast('Error al buscar archivo en Drive', 'error');
    }
}

/**
 * Crea un nuevo archivo de inventario en Google Drive
 * @param {Blob} fileBlob - Blob del archivo Excel
 * @returns {Promise<string>} ID del archivo creado
 */
async function crearArchivoEnDrive(fileBlob) {
    const metadata = {
        name: 'inventario_sistema_ventas.xlsx',
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    };

    const form = new FormData();
    form.append('metadata', new Blob([JSON.stringify(metadata)], { type: 'application/json' }));
    form.append('file', fileBlob);

    try {
        const response = await fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', {
            method: 'POST',
            headers: {
                'Authorization': `Bearer ${accessToken}`
            },
            body: form
        });

        const data = await response.json();
        driveFileId = data.id;
        debugLog('✅ Archivo creado en Drive:', driveFileId);
        return data.id;
    } catch (error) {
        console.error('Error al crear archivo:', error);
        throw error;
    }
}

/**
 * Actualiza el archivo existente en Google Drive
 * @param {Blob} fileBlob - Blob del archivo Excel
 */
async function actualizarArchivoEnDrive(fileBlob) {
    if (!driveFileId) {
        debugLog('No hay archivo existente, creando uno nuevo...');
        await crearArchivoEnDrive(fileBlob);
        return;
    }

    try {
        const response = await fetch(`https://www.googleapis.com/upload/drive/v3/files/${driveFileId}?uploadType=media`, {
            method: 'PATCH',
            headers: {
                'Authorization': `Bearer ${accessToken}`,
                'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            },
            body: fileBlob
        });

        if (response.ok) {
            debugLog('✅ Archivo actualizado en Drive');
        } else {
            throw new Error('Error al actualizar archivo');
        }
    } catch (error) {
        console.error('Error al actualizar archivo:', error);
        throw error;
    }
}

/**
 * Descarga el archivo de inventario desde Google Drive
 * @returns {Promise<ArrayBuffer>} Contenido del archivo
 */
async function descargarArchivoDeDrive() {
    if (!driveFileId) {
        throw new Error('No hay archivo de inventario en Drive');
    }

    try {
        const response = await fetch(`https://www.googleapis.com/drive/v3/files/${driveFileId}?alt=media`, {
            headers: {
                'Authorization': `Bearer ${accessToken}`
            }
        });

        if (response.ok) {
            return await response.arrayBuffer();
        } else {
            throw new Error('Error al descargar archivo');
        }
    } catch (error) {
        console.error('Error al descargar archivo:', error);
        throw error;
    }
}

// ==================== SINCRONIZACIÓN DE DATOS ====================

/**
 * Sincroniza el inventario actual con Google Drive
 * @param {Array} productos - Array de productos a sincronizar
 */
async function sincronizarInventarioConDrive(productos) {
    if (!estaConectadoDrive()) {
        mostrarToast('Debes conectarte a Google Drive primero', 'warning');
        return;
    }

    mostrarSincronizando();

    try {
        // Convertir productos a formato Excel
        const datosExcel = productosAExcel(productos);
        
        // Crear workbook
        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.aoa_to_sheet(datosExcel);
        ws['!cols'] = configurarColumnasExcel();
        XLSX.utils.book_append_sheet(wb, ws, 'Inventario');
        
        // Generar blob del archivo Excel
        const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
        const blob = new Blob([wbout], { 
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' 
        });

        // Subir o actualizar en Drive
        if (driveFileId) {
            await actualizarArchivoEnDrive(blob);
        } else {
            await crearArchivoEnDrive(blob);
        }

        mostrarSincronizado();
        mostrarToast('Inventario sincronizado con Google Drive', 'success');
        
    } catch (error) {
        console.error('Error en sincronización:', error);
        mostrarToast('Error al sincronizar con Google Drive', 'error');
        actualizarEstadoDrive(true); // Mantener conectado pero mostrar error
    }
}

/**
 * Carga el inventario desde Google Drive
 * @returns {Promise<Array>} Array de productos cargados
 */
async function cargarInventarioDesdeDrive() {
    if (!estaConectadoDrive()) {
        throw new Error('No estás conectado a Google Drive');
    }

    if (!driveFileId) {
        await buscarArchivoInventario();
        if (!driveFileId) {
            throw new Error('No se encontró archivo de inventario en Drive');
        }
    }

    mostrarSincronizando();

    try {
        // Descargar archivo
        const arrayBuffer = await descargarArchivoDeDrive();
        
        // Leer Excel
        const workbook = XLSX.read(arrayBuffer, { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(firstSheet);

        // Convertir a formato de productos
        const productos = jsonData.map((row, index) => ({
            id: generarIdConIndex(index),
            codigo: row['Código'] || row['Codigo'] || row['codigo'] || '',
            nombre: row['Nombre'] || row['nombre'] || '',
            categoria: row['Categoría'] || row['Categoria'] || row['categoria'] || 'Sin categoría',
            precio: aDecimal(row['Precio'] || row['precio'] || 0),
            stock: aEntero(row['Stock'] || row['stock'] || 0)
        }));

        mostrarSincronizado();
        mostrarToast(`${productos.length} productos cargados desde Drive`, 'success');
        
        return productos;
        
    } catch (error) {
        console.error('Error al cargar desde Drive:', error);
        mostrarToast('Error al cargar inventario desde Drive', 'error');
        actualizarEstadoDrive(true);
        throw error;
    }
}

/**
 * Sincronización automática en segundo plano
 * @param {Array} productos - Productos a sincronizar
 */
function sincronizacionAutomatica(productos) {
    if (!estaConectadoDrive()) {
        return;
    }

    debugLog('🔄 Iniciando sincronización automática...');
    sincronizarInventarioConDrive(productos);
}

// ==================== CONFIGURACIÓN DE AUTO-SYNC ====================

let intervaloAutoSync = null;

/**
 * Activa la sincronización automática periódica
 * @param {Function} obtenerProductos - Función que retorna el array de productos
 * @param {number} intervaloMinutos - Intervalo en minutos (por defecto 5)
 */
function activarSincronizacionAutomatica(obtenerProductos, intervaloMinutos = 5) {
    if (intervaloAutoSync) {
        clearInterval(intervaloAutoSync);
    }

    intervaloAutoSync = setInterval(() => {
        const productos = obtenerProductos();
        if (productos && productos.length > 0) {
            sincronizacionAutomatica(productos);
        }
    }, intervaloMinutos * 60 * 1000);

    debugLog(`✅ Auto-sync activado cada ${intervaloMinutos} minutos`);
}

/**
 * Desactiva la sincronización automática
 */
function desactivarSincronizacionAutomatica() {
    if (intervaloAutoSync) {
        clearInterval(intervaloAutoSync);
        intervaloAutoSync = null;
        debugLog('❌ Auto-sync desactivado');
    }
}

// ==================== VERIFICACIÓN DE ESTADO ====================

/**
 * Verifica el estado de la conexión con Google Drive
 */
function verificarEstadoGoogleDrive() {
    if (estaConectadoDrive()) {
        actualizarEstadoDrive(true);
    } else {
        actualizarEstadoDrive(false);
    }
}

/**
 * Obtiene información del archivo en Drive
 * @returns {Promise<Object>} Información del archivo
 */
async function obtenerInfoArchivoDrive() {
    if (!driveFileId) {
        return null;
    }

    try {
        const response = await gapi.client.drive.files.get({
            fileId: driveFileId,
            fields: 'id, name, modifiedTime, size'
        });

        return response.result;
    } catch (error) {
        console.error('Error al obtener info del archivo:', error);
        return null;
    }
}

// ==================== MANEJO DE ERRORES Y RECONEXIÓN ====================

/**
 * Maneja errores de API y token expirado
 * @param {Error} error - Error a manejar
 */
function manejarErrorDrive(error) {
    if (error.status === 401) {
        // Token expirado
        debugLog('⚠️ Token expirado, solicitando renovación...');
        accessToken = null;
        conectarGoogleDrive();
    } else {
        console.error('Error de Google Drive:', error);
        mostrarToast('Error de Google Drive', 'error');
    }
}

// ==================== EXPORTAR ARCHIVOS ADICIONALES ====================

/**
 * Exporta reportes a Google Drive
 * @param {Object} reportesData - Datos de reportes
 */
async function exportarReportesADrive(reportesData) {
    if (!estaConectadoDrive()) {
        mostrarToast('Debes conectarte a Google Drive primero', 'warning');
        return;
    }

    mostrarSincronizando();

    try {
        // Crear workbook con múltiples hojas
        const wb = XLSX.utils.book_new();

        // Hoja 1: Ventas por día
        if (reportesData.ventasPorDia) {
            const ws1 = XLSX.utils.aoa_to_sheet(reportesData.ventasPorDia);
            XLSX.utils.book_append_sheet(wb, ws1, 'Ventas por Día');
        }

        // Hoja 2: Ventas por categoría
        if (reportesData.ventasPorCategoria) {
            const ws2 = XLSX.utils.aoa_to_sheet(reportesData.ventasPorCategoria);
            XLSX.utils.book_append_sheet(wb, ws2, 'Ventas por Categoría');
        }

        // Hoja 3: Detalle de ventas
        if (reportesData.detalleVentas) {
            const ws3 = XLSX.utils.aoa_to_sheet(reportesData.detalleVentas);
            XLSX.utils.book_append_sheet(wb, ws3, 'Detalle Ventas');
        }

        // Generar blob
        const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
        const blob = new Blob([wbout], { 
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' 
        });

        // Crear archivo con nombre único
        const fecha = new Date().toISOString().split('T')[0];
        const metadata = {
            name: `reportes_ventas_${fecha}.xlsx`,
            mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        };

        const form = new FormData();
        form.append('metadata', new Blob([JSON.stringify(metadata)], { type: 'application/json' }));
        form.append('file', blob);

        const response = await fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', {
            method: 'POST',
            headers: {
                'Authorization': `Bearer ${accessToken}`
            },
            body: form
        });

        if (response.ok) {
            mostrarSincronizado();
            mostrarToast('Reportes exportados a Google Drive', 'success');
        }

    } catch (error) {
        console.error('Error al exportar reportes:', error);
        mostrarToast('Error al exportar reportes a Drive', 'error');
    }
}

// ==================== INICIALIZACIÓN AUTOMÁTICA ====================

// Inicializar cuando se carga la página
window.addEventListener('load', () => {
    // Verificar si las credenciales están configuradas
    if (GOOGLE_CONFIG.CLIENT_ID.includes('TU_CLIENT_ID')) {
        console.warn('⚠️ Configura tus credenciales de Google Drive en google-drive.js');
        console.log('📖 Instrucciones: https://developers.google.com/drive/api/quickstart/js');
    } else {
        // Inicializar APIs de Google
        if (typeof gapi !== 'undefined') {
            inicializarGAPI();
        }
        if (typeof google !== 'undefined') {
            inicializarGIS();
        }
    }
});

console.log('✅ google-drive.js cargado correctamente');
