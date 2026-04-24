// ==================== FUNCIONES AUXILIARES DEL SISTEMA ====================
// Archivo: utils.js
// Descripción: Funciones de utilidad, validación, formateo y notificaciones

// ==================== SISTEMA DE NOTIFICACIONES TOAST ====================

/**
 * Muestra una notificación toast
 * @param {string} mensaje - Mensaje a mostrar
 * @param {string} tipo - Tipo de notificación: 'success', 'error', 'info', 'warning'
 */
function mostrarToast(mensaje, tipo = 'success') {
    const container = document.getElementById('toast-container');
    const toast = document.createElement('div');
    toast.className = `toast ${tipo}`;
    
    const iconos = {
        success: '✅',
        error: '❌',
        info: 'ℹ️',
        warning: '⚠️'
    };
    
    toast.innerHTML = `
        <span style="font-size: 24px;">${iconos[tipo]}</span>
        <span style="flex: 1;">${mensaje}</span>
    `;
    
    container.appendChild(toast);
    
    // Remover después de 3 segundos
    setTimeout(() => {
        toast.style.animation = 'slideIn 0.3s ease reverse';
        setTimeout(() => toast.remove(), 300);
    }, 3000);
}

// ==================== FORMATEO DE DATOS ====================

/**
 * Formatea un número como moneda
 * @param {number} valor - Valor numérico
 * @returns {string} Valor formateado como moneda
 */
function formatearMoneda(valor) {
    return parseFloat(valor).toFixed(2);
}

/**
 * Formatea una fecha a formato legible
 * @param {Date|string} fecha - Fecha a formatear
 * @returns {string} Fecha formateada
 */
function formatearFecha(fecha) {
    const f = new Date(fecha);
    return f.toLocaleDateString('es-ES', {
        year: 'numeric',
        month: 'long',
        day: 'numeric'
    });
}

/**
 * Formatea fecha y hora
 * @param {Date|string} fecha - Fecha a formatear
 * @returns {string} Fecha y hora formateada
 */
function formatearFechaHora(fecha) {
    const f = new Date(fecha);
    return f.toLocaleString('es-ES', {
        year: 'numeric',
        month: 'long',
        day: 'numeric',
        hour: '2-digit',
        minute: '2-digit'
    });
}

// ==================== VALIDACIONES ====================

/**
 * Valida si un código de producto es válido
 * @param {string} codigo - Código a validar
 * @returns {boolean} True si es válido
 */
function validarCodigo(codigo) {
    return codigo && codigo.trim().length >= 3;
}

/**
 * Valida si un nombre es válido
 * @param {string} nombre - Nombre a validar
 * @returns {boolean} True si es válido
 */
function validarNombre(nombre) {
    return nombre && nombre.trim().length >= 2;
}

/**
 * Valida si un precio es válido
 * @param {number} precio - Precio a validar
 * @returns {boolean} True si es válido
 */
function validarPrecio(precio) {
    return !isNaN(precio) && parseFloat(precio) >= 0;
}

/**
 * Valida si un stock es válido
 * @param {number} stock - Stock a validar
 * @returns {boolean} True si es válido
 */
function validarStock(stock) {
    return !isNaN(stock) && parseInt(stock) >= 0;
}

/**
 * Valida todos los campos de un producto
 * @param {Object} producto - Objeto producto a validar
 * @returns {Object} Objeto con resultado de validación {valido: boolean, errores: string[]}
 */
function validarProducto(producto) {
    const errores = [];
    
    if (!validarCodigo(producto.codigo)) {
        errores.push('El código debe tener al menos 3 caracteres');
    }
    
    if (!validarNombre(producto.nombre)) {
        errores.push('El nombre debe tener al menos 2 caracteres');
    }
    
    if (!producto.categoria) {
        errores.push('Debe seleccionar una categoría');
    }
    
    if (!validarPrecio(producto.precio)) {
        errores.push('El precio debe ser un número válido mayor o igual a 0');
    }
    
    if (!validarStock(producto.stock)) {
        errores.push('El stock debe ser un número entero mayor o igual a 0');
    }
    
    return {
        valido: errores.length === 0,
        errores: errores
    };
}

// ==================== MANEJO DE EXCEL ====================

/**
 * Genera una plantilla de Excel con ejemplos
 * @returns {Array} Datos de ejemplo para Excel
 */
function generarDatosPlantillaExcel() {
    return [
        ['Código', 'Nombre', 'Categoría', 'Precio', 'Stock'],
        ['LAP001', 'Laptop HP', 'Electrónicos', 850, 15],
        ['MOU001', 'Mouse Logitech', 'Accesorios', 25, 50],
        ['TEC001', 'Teclado Mecánico', 'Accesorios', 120, 30],
        ['MON001', 'Monitor 24"', 'Electrónicos', 180, 20],
        ['AUR001', 'Audífonos Sony', 'Audio', 45, 35]
    ];
}

/**
 * Convierte productos a formato para Excel
 * @param {Array} productos - Array de productos
 * @returns {Array} Datos formateados para Excel
 */
function productosAExcel(productos) {
    const datos = [['Código', 'Nombre', 'Categoría', 'Precio', 'Stock']];
    
    productos.forEach(p => {
        datos.push([
            p.codigo,
            p.nombre,
            p.categoria,
            p.precio,
            p.stock
        ]);
    });
    
    return datos;
}

/**
 * Configura las columnas de un worksheet de Excel
 * @returns {Array} Configuración de columnas
 */
function configurarColumnasExcel() {
    return [
        { wch: 15 },  // Código
        { wch: 30 },  // Nombre
        { wch: 20 },  // Categoría
        { wch: 12 },  // Precio
        { wch: 12 }   // Stock
    ];
}

// ==================== PROCESAMIENTO DE DATOS ====================

/**
 * Extrae categorías únicas de un array de productos
 * @param {Array} productos - Array de productos
 * @returns {Array} Array de objetos categoría {id, nombre}
 */
function extraerCategoriasUnicas(productos) {
    const categoriasUnicas = [...new Set(productos.map(p => p.categoria))];
    return categoriasUnicas.map((cat, index) => ({
        id: Date.now() + index,
        nombre: cat
    }));
}

/**
 * Filtra productos por búsqueda
 * @param {Array} productos - Array de productos
 * @param {string} busqueda - Texto de búsqueda
 * @param {string} categoria - Categoría para filtrar (opcional)
 * @returns {Array} Productos filtrados
 */
function filtrarProductos(productos, busqueda = '', categoria = '') {
    return productos.filter(p => {
        const matchBusqueda = p.nombre.toLowerCase().includes(busqueda.toLowerCase()) || 
                             p.codigo.toLowerCase().includes(busqueda.toLowerCase());
        const matchCategoria = categoria === '' || p.categoria === categoria;
        return matchBusqueda && matchCategoria;
    });
}

/**
 * Calcula el valor total del inventario
 * @param {Array} productos - Array de productos
 * @returns {number} Valor total
 */
function calcularValorInventario(productos) {
    return productos.reduce((sum, p) => sum + (p.precio * p.stock), 0);
}

/**
 * Agrupa ventas por fecha
 * @param {Array} ventas - Array de ventas
 * @returns {Object} Ventas agrupadas por fecha
 */
function agruparVentasPorFecha(ventas) {
    const ventasPorDia = {};
    
    ventas.forEach(venta => {
        const fecha = new Date(venta.fecha).toLocaleDateString();
        if (!ventasPorDia[fecha]) {
            ventasPorDia[fecha] = { cantidad: 0, total: 0 };
        }
        ventasPorDia[fecha].cantidad++;
        ventasPorDia[fecha].total += venta.total;
    });
    
    return ventasPorDia;
}

/**
 * Agrupa ventas por categoría
 * @param {Array} ventas - Array de ventas
 * @returns {Object} Ventas agrupadas por categoría
 */
function agruparVentasPorCategoria(ventas) {
    const ventasPorCategoria = {};
    
    ventas.forEach(v => {
        v.items.forEach(item => {
            if (!ventasPorCategoria[item.categoria]) {
                ventasPorCategoria[item.categoria] = { cantidad: 0, total: 0 };
            }
            ventasPorCategoria[item.categoria].cantidad += item.cantidad;
            ventasPorCategoria[item.categoria].total += item.precio * item.cantidad;
        });
    });
    
    return ventasPorCategoria;
}

/**
 * Calcula estadísticas generales de ventas
 * @param {Array} ventas - Array de ventas
 * @returns {Object} Estadísticas calculadas
 */
function calcularEstadisticasVentas(ventas) {
    const totalVentas = ventas.length;
    const ingresosTotales = ventas.reduce((sum, v) => sum + v.total, 0);
    const promedio = totalVentas > 0 ? ingresosTotales / totalVentas : 0;
    
    let totalProductos = 0;
    ventas.forEach(v => {
        v.items.forEach(item => {
            totalProductos += item.cantidad;
        });
    });
    
    return {
        totalVentas,
        ingresosTotales,
        promedio,
        totalProductos
    };
}

// ==================== FILTROS DE FECHA ====================

/**
 * Filtra ventas por rango de fechas
 * @param {Array} ventas - Array de ventas
 * @param {Date} fechaInicio - Fecha de inicio (opcional)
 * @param {Date} fechaFin - Fecha de fin (opcional)
 * @returns {Array} Ventas filtradas
 */
function filtrarVentasPorFecha(ventas, fechaInicio = null, fechaFin = null) {
    if (!fechaInicio && !fechaFin) {
        return ventas;
    }
    
    return ventas.filter(v => {
        const fechaVenta = new Date(v.fecha);
        
        if (fechaInicio && fechaFin) {
            return fechaVenta >= fechaInicio && fechaVenta <= fechaFin;
        } else if (fechaInicio) {
            return fechaVenta >= fechaInicio;
        } else if (fechaFin) {
            return fechaVenta <= fechaFin;
        }
        
        return true;
    });
}

/**
 * Filtra ventas por categoría
 * @param {Array} ventas - Array de ventas
 * @param {string} categoria - Categoría a filtrar
 * @returns {Array} Ventas filtradas
 */
function filtrarVentasPorCategoria(ventas, categoria) {
    if (!categoria) return ventas;
    
    return ventas.filter(v => 
        v.items.some(item => item.categoria === categoria)
    );
}

// ==================== GENERADORES DE IDs ====================

/**
 * Genera un ID único basado en timestamp
 * @returns {number} ID único
 */
function generarId() {
    return Date.now();
}

/**
 * Genera un ID único con un índice adicional
 * @param {number} index - Índice adicional
 * @returns {number} ID único
 */
function generarIdConIndex(index) {
    return Date.now() + index;
}

// ==================== MANEJO DE ERRORES ====================

/**
 * Muestra errores de validación como toast
 * @param {Array} errores - Array de mensajes de error
 */
function mostrarErroresValidacion(errores) {
    errores.forEach((error, index) => {
        setTimeout(() => {
            mostrarToast(error, 'error');
        }, index * 500);
    });
}

/**
 * Maneja errores de carga de Excel
 * @param {Error} error - Objeto de error
 */
function manejarErrorExcel(error) {
    console.error('Error al procesar Excel:', error);
    mostrarToast('Error al leer el archivo Excel. Verifica el formato.', 'error');
}

// ==================== UTILIDADES DE ORDENAMIENTO ====================

/**
 * Ordena productos por nombre
 * @param {Array} productos - Array de productos
 * @param {boolean} ascendente - True para orden ascendente
 * @returns {Array} Productos ordenados
 */
function ordenarProductosPorNombre(productos, ascendente = true) {
    return [...productos].sort((a, b) => {
        if (ascendente) {
            return a.nombre.localeCompare(b.nombre);
        }
        return b.nombre.localeCompare(a.nombre);
    });
}

/**
 * Ordena productos por precio
 * @param {Array} productos - Array de productos
 * @param {boolean} ascendente - True para orden ascendente
 * @returns {Array} Productos ordenados
 */
function ordenarProductosPorPrecio(productos, ascendente = true) {
    return [...productos].sort((a, b) => {
        if (ascendente) {
            return a.precio - b.precio;
        }
        return b.precio - a.precio;
    });
}

/**
 * Ordena productos por stock
 * @param {Array} productos - Array de productos
 * @param {boolean} ascendente - True para orden ascendente
 * @returns {Array} Productos ordenados
 */
function ordenarProductosPorStock(productos, ascendente = true) {
    return [...productos].sort((a, b) => {
        if (ascendente) {
            return a.stock - b.stock;
        }
        return b.stock - a.stock;
    });
}

// ==================== UTILIDADES DE IMPRESIÓN ====================

/**
 * Prepara la ventana para impresión
 */
function prepararImpresion() {
    window.print();
}

/**
 * Genera contenido HTML para ticket de venta
 * @param {Object} venta - Objeto de venta
 * @returns {string} HTML del ticket
 */
function generarHTMLTicket(venta) {
    const fecha = new Date(venta.fecha);
    const metodoPago = venta.metodoPago || 'efectivo';
    const iconoMetodo = metodoPago === 'efectivo' ? '💵' : '🏦';
    const nombreMetodo = metodoPago === 'efectivo' ? 'Efectivo' : 'Transferencia';
    
    return `
        <div class="ticket">
            <div class="ticket-header">
                <h2>MI TIENDA</h2>
                <p>Sistema de Ventas</p>
            </div>
            <div class="ticket-info">
                <p><strong>Ticket #:</strong> ${venta.id}</p>
                <p><strong>Fecha:</strong> ${fecha.toLocaleDateString()}</p>
                <p><strong>Hora:</strong> ${fecha.toLocaleTimeString()}</p>
                <p><strong>Método de Pago:</strong> ${iconoMetodo} ${nombreMetodo}</p>
            </div>
            <div class="ticket-items">
                <table style="width: 100%; font-size: 12px;">
                    <thead>
                        <tr style="border-bottom: 1px solid #333;">
                            <th style="text-align: left;">Producto</th>
                            <th style="text-align: center;">Cant</th>
                            <th style="text-align: right;">Precio</th>
                            <th style="text-align: right;">Total</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${venta.items.map(item => `
                            <tr>
                                <td style="padding: 5px 0;">${item.nombre}</td>
                                <td style="text-align: center;">${item.cantidad}</td>
                                <td style="text-align: right;">$${item.precio.toFixed(2)}</td>
                                <td style="text-align: right;">$${(item.precio * item.cantidad).toFixed(2)}</td>
                            </tr>
                        `).join('')}
                    </tbody>
                </table>
            </div>
            <div class="ticket-total">
                <p>TOTAL: $${venta.total.toFixed(2)}</p>
            </div>
            <div class="ticket-footer">
                <p>¡Gracias por su compra!</p>
                <p>www.mitienda.com</p>
            </div>
        </div>
    `;
}

// ==================== UTILIDADES DE BÚSQUEDA ====================

/**
 * Busca un producto por ID
 * @param {Array} productos - Array de productos
 * @param {number} id - ID del producto
 * @returns {Object|null} Producto encontrado o null
 */
function buscarProductoPorId(productos, id) {
    return productos.find(p => p.id === parseInt(id)) || null;
}

/**
 * Busca un producto por código
 * @param {Array} productos - Array de productos
 * @param {string} codigo - Código del producto
 * @returns {Object|null} Producto encontrado o null
 */
function buscarProductoPorCodigo(productos, codigo) {
    return productos.find(p => p.codigo === codigo) || null;
}

/**
 * Verifica si un código ya existe
 * @param {Array} productos - Array de productos
 * @param {string} codigo - Código a verificar
 * @param {number} idActual - ID del producto actual (para edición)
 * @returns {boolean} True si el código ya existe
 */
function codigoYaExiste(productos, codigo, idActual = null) {
    return productos.some(p => 
        p.codigo === codigo && (!idActual || p.id !== parseInt(idActual))
    );
}

// ==================== UTILIDADES DE CONVERSIÓN ====================

/**
 * Convierte una cadena a número decimal
 * @param {string} valor - Valor a convertir
 * @returns {number} Número decimal
 */
function aDecimal(valor) {
    return parseFloat(valor) || 0;
}

/**
 * Convierte una cadena a número entero
 * @param {string} valor - Valor a convertir
 * @returns {number} Número entero
 */
function aEntero(valor) {
    return parseInt(valor) || 0;
}

/**
 * Sanitiza una cadena de texto
 * @param {string} texto - Texto a sanitizar
 * @returns {string} Texto sanitizado
 */
function sanitizarTexto(texto) {
    return texto.trim().replace(/\s+/g, ' ');
}

// ==================== UTILIDADES DE DEBUG ====================

/**
 * Log de debug con timestamp
 * @param {string} mensaje - Mensaje a mostrar
 * @param {*} datos - Datos adicionales (opcional)
 */
function debugLog(mensaje, datos = null) {
    const timestamp = new Date().toLocaleTimeString();
    console.log(`[${timestamp}] ${mensaje}`, datos || '');
}

/**
 * Muestra el estado actual del sistema en consola
 * @param {Object} state - Estado del sistema
 */
function mostrarEstadoSistema(state) {
    console.group('📊 Estado del Sistema');
    console.log('Productos:', state.productos?.length || 0);
    console.log('Ventas:', state.ventas?.length || 0);
    console.log('Categorías:', state.categorias?.length || 0);
    console.log('Carrito:', state.carritoActual?.length || 0);
    console.groupEnd();
}

// ==================== EXPORTAR FUNCIONES ====================
// Todas las funciones están disponibles globalmente
console.log('✅ utils.js cargado correctamente');