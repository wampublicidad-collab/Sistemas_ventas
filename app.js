// ==================== LÓGICA PRINCIPAL DEL SISTEMA ====================
// Archivo: app.js
// Descripción: Manejo de ventas, inventario, reportes con CANTIDADES DECIMALES

// ==================== CONFIGURACIÓN DE SEGURIDAD ====================
// CLAVE DE ADMINISTRADOR: Para modificar precios en el carrito
// Puedes cambiar esta clave en la función editarPrecioCarrito() (busca: const CLAVE_ADMINISTRADOR = '1234')
// Por defecto es: 1234

// ==================== ESTADO GLOBAL DE LA APLICACIÓN ====================

let productos = [];
let ventas = [];
let categorias = [];
let carritoActual = [];
let cantidadesCarrito = {};
let nombreArchivoExcel = 'inventario.xlsx';
let usandoExcel = false;
let fechaInicio = null;
let fechaFin = null;
let categoriaFiltro = '';
let categoriaFiltroVentas = '';
let metodoPagoFiltro = '';

// NUEVO: Set para productos seleccionados para imprimir
let productosSeleccionadosParaImprimir = new Set();

// ==================== INICIALIZACIÓN DE LA APLICACIÓN ====================

function init() {
    cargarDatosLocalStorage();
    inicializarEventos();
    
    if (productos.length > 0) {
        mostrarSistemaCompleto();
    }
    
    debugLog('Sistema iniciado', { productos: productos.length, ventas: ventas.length });
}

// ==================== ALMACENAMIENTO LOCAL ====================

function cargarDatosLocalStorage() {
    const productosGuardados = localStorage.getItem('productos');
    const ventasGuardadas = localStorage.getItem('ventas');
    const categoriasGuardadas = localStorage.getItem('categorias');
    const excelGuardado = localStorage.getItem('usandoExcel');
    const nombreExcel = localStorage.getItem('nombreArchivoExcel');
    
    if (productosGuardados) productos = JSON.parse(productosGuardados);
    if (ventasGuardadas) ventas = JSON.parse(ventasGuardadas);
    if (categoriasGuardadas) categorias = JSON.parse(categoriasGuardadas);
    if (excelGuardado) usandoExcel = JSON.parse(excelGuardado);
    if (nombreExcel) nombreArchivoExcel = nombreExcel;
}

function guardarDatosLocalStorage() {
    localStorage.setItem('productos', JSON.stringify(productos));
    localStorage.setItem('ventas', JSON.stringify(ventas));
    localStorage.setItem('categorias', JSON.stringify(categorias));
    localStorage.setItem('usandoExcel', JSON.stringify(usandoExcel));
    localStorage.setItem('nombreArchivoExcel', nombreArchivoExcel);
}

// ==================== INICIALIZACIÓN DE EVENTOS ====================

function inicializarEventos() {
    // Setup inicial
    document.getElementById('btn-descargar-plantilla').addEventListener('click', descargarPlantillaExcel);
    document.getElementById('btn-continuar-sin-excel').addEventListener('click', continuarSinExcel);
    document.getElementById('btn-connect-drive').addEventListener('click', conectarGoogleDrive);
    
    const dropzone = document.getElementById('dropzone');
    const inputExcelInicial = document.getElementById('archivo-excel-inicial');
    
    dropzone.addEventListener('click', () => inputExcelInicial.click());
    inputExcelInicial.addEventListener('change', (e) => cargarExcelInicial(e.target.files[0]));
    
    // Drag and drop
    dropzone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropzone.classList.add('dragover');
    });
    
    dropzone.addEventListener('dragleave', () => {
        dropzone.classList.remove('dragover');
    });
    
    dropzone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropzone.classList.remove('dragover');
        const file = e.dataTransfer.files[0];
        if (file) cargarExcelInicial(file);
    });

    // Tabs
    document.getElementById('btn-ventas').addEventListener('click', () => cambiarVista('ventas'));
    document.getElementById('btn-inventario').addEventListener('click', () => cambiarVista('inventario'));
    document.getElementById('btn-reportes').addEventListener('click', () => cambiarVista('reportes'));
    document.getElementById('btn-categorias').addEventListener('click', () => cambiarVista('categorias'));

    // Búsqueda
    document.getElementById('buscar-producto').addEventListener('keyup', buscarProducto);

    // Inventario
    document.getElementById('btn-guardar-excel').addEventListener('click', guardarExcelActualizado);
    document.getElementById('btn-sync-drive').addEventListener('click', sincronizarConDrive);
    document.getElementById('btn-agregar-producto').addEventListener('click', () => abrirModalProducto());
    document.getElementById('btn-imprimir-codigos').addEventListener('click', abrirModalCodigos);
    document.getElementById('btn-cargar-nuevo-excel').addEventListener('click', () => {
        document.getElementById('nuevo-excel-file').click();
    });
    document.getElementById('nuevo-excel-file').addEventListener('change', (e) => {
        cargarExcelInicial(e.target.files[0]);
    });

    // Reportes
    document.getElementById('btn-exportar-reportes').addEventListener('click', exportarReportesExcel);
    document.getElementById('btn-aplicar-filtros').addEventListener('click', aplicarFiltros);

    // Categorías
    document.getElementById('btn-agregar-categoria').addEventListener('click', abrirModalCategoria);

    // Modales - Producto
    document.getElementById('btn-guardar-producto').addEventListener('click', guardarProducto);
    document.getElementById('btn-cancelar-modal').addEventListener('click', cerrarModal);
    document.getElementById('btn-close-modal').addEventListener('click', cerrarModal);

    // Modales - Categoría
    document.getElementById('btn-guardar-categoria').addEventListener('click', guardarCategoria);
    document.getElementById('btn-cancelar-modal-cat').addEventListener('click', cerrarModalCategoria);
    document.getElementById('btn-close-modal-cat').addEventListener('click', cerrarModalCategoria);

    // Modales - Ticket
    document.getElementById('btn-close-ticket').addEventListener('click', cerrarModalTicket);
    document.getElementById('btn-imprimir-ticket').addEventListener('click', imprimirTicket);

    // Modales - Códigos
    document.getElementById('btn-close-codigos').addEventListener('click', cerrarModalCodigos);
    document.getElementById('btn-imprimir-codigos-barras').addEventListener('click', imprimirCodigos);

    // Cerrar modales al hacer clic fuera
    document.getElementById('modal-producto').addEventListener('click', (e) => {
        if (e.target.id === 'modal-producto') cerrarModal();
    });
    document.getElementById('modal-categoria').addEventListener('click', (e) => {
        if (e.target.id === 'modal-categoria') cerrarModalCategoria();
    });
    document.getElementById('modal-ticket').addEventListener('click', (e) => {
        if (e.target.id === 'modal-ticket') cerrarModalTicket();
    });
    document.getElementById('modal-codigos').addEventListener('click', (e) => {
        if (e.target.id === 'modal-codigos') cerrarModalCodigos();
    });
}

// ==================== MANEJO DE EXCEL ====================

function descargarPlantillaExcel() {
    const datosPlantilla = generarDatosPlantillaExcel();
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(datosPlantilla);
    ws['!cols'] = configurarColumnasExcel();
    XLSX.utils.book_append_sheet(wb, ws, 'Inventario');
    XLSX.writeFile(wb, 'plantilla_inventario.xlsx');
    mostrarToast('Plantilla descargada correctamente', 'success');
}

function cargarExcelInicial(file) {
    if (!file) return;

    nombreArchivoExcel = file.name;
    const reader = new FileReader();

    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
            const jsonData = XLSX.utils.sheet_to_json(firstSheet);

            productos = jsonData.map((row, index) => ({
                id: generarIdConIndex(index),
                codigo: row['Código'] || row['Codigo'] || row['codigo'] || '',
                nombre: row['Nombre'] || row['nombre'] || '',
                categoria: row['Categoría'] || row['Categoria'] || row['categoria'] || 'Sin categoría',
                precio: aDecimal(row['Precio'] || row['precio'] || 0),
                stock: aDecimal(row['Stock'] || row['stock'] || 0) // CAMBIADO: ahora acepta decimales
            }));

            categorias = extraerCategoriasUnicas(productos);

            usandoExcel = true;
            guardarDatosLocalStorage();
            mostrarSistemaCompleto();
            mostrarToast(`Excel cargado: ${productos.length} productos importados`, 'success');
        } catch (error) {
            manejarErrorExcel(error);
        }
    };

    reader.readAsArrayBuffer(file);
}

function continuarSinExcel() {
    categorias = [
        { id: 1, nombre: 'Electrónicos' },
        { id: 2, nombre: 'Accesorios' },
        { id: 3, nombre: 'Audio' }
    ];

    productos = [
        { id: 1, codigo: 'LAP001', nombre: 'Laptop HP', categoria: 'Electrónicos', precio: 850, stock: 15 },
        { id: 2, codigo: 'MOU001', nombre: 'Mouse Logitech', categoria: 'Accesorios', precio: 25, stock: 50 },
        { id: 3, codigo: 'TEC001', nombre: 'Teclado Mecánico', categoria: 'Accesorios', precio: 120, stock: 30 },
        { id: 4, codigo: 'MON001', nombre: 'Monitor 24"', categoria: 'Electrónicos', precio: 180, stock: 20 },
        { id: 5, codigo: 'AUR001', nombre: 'Audífonos Sony', categoria: 'Audio', precio: 45, stock: 35 }
    ];
    
    usandoExcel = false;
    guardarDatosLocalStorage();
    mostrarSistemaCompleto();
    mostrarToast('Sistema iniciado con productos de ejemplo', 'info');
}

function guardarExcelActualizado() {
    const datosExcel = productosAExcel(productos);
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(datosExcel);
    ws['!cols'] = configurarColumnasExcel();
    XLSX.utils.book_append_sheet(wb, ws, 'Inventario');
    
    const fecha = new Date().toISOString().split('T')[0];
    XLSX.writeFile(wb, `inventario_${fecha}.xlsx`);
    
    mostrarToast('Excel guardado correctamente', 'success');
}

async function sincronizarConDrive() {
    if (!estaConectadoDrive()) {
        mostrarToast('Debes conectarte a Google Drive primero', 'warning');
        return;
    }

    await sincronizarInventarioConDrive(productos);
}

// ==================== NAVEGACIÓN Y VISTAS ====================

function mostrarSistemaCompleto() {
    document.getElementById('setup').style.display = 'none';
    document.getElementById('main-tabs').style.display = 'flex';
    document.getElementById('main-content').style.display = 'block';
    renderizar();
}

function cambiarVista(vista) {
    document.querySelectorAll('.view').forEach(v => v.classList.remove('active'));
    document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
    
    document.getElementById(vista).classList.add('active');
    document.getElementById('btn-' + vista).classList.add('active');
    
    renderizar();
}

// ==================== RENDERIZADO GENERAL ====================

function renderizar() {
    actualizarSelectoresCategorias();
    renderizarFiltrosCategorias();
    renderizarProductos();
    renderizarCarrito();
    renderizarInventario();
    renderizarReportes();
    renderizarCategorias();
}

function actualizarSelectoresCategorias() {
    const selectProducto = document.getElementById('producto-categoria');
    const selectReportes = document.getElementById('filtro-categoria-reportes');
    
    const options = categorias.map(cat => `<option value="${cat.nombre}">${cat.nombre}</option>`).join('');
    
    selectProducto.innerHTML = '<option value="">Seleccionar categoría</option>' + options;
    selectReportes.innerHTML = '<option value="">Todas</option>' + options;
}

// ==================== VISTA DE VENTAS ====================

function renderizarFiltrosCategorias() {
    const container = document.getElementById('filtro-categorias-ventas');
    
    container.innerHTML = `
        <div class="categoria-badge ${categoriaFiltroVentas === '' ? 'active' : ''}" data-categoria="">
            Todas
        </div>
        ${categorias.map(cat => `
            <div class="categoria-badge ${categoriaFiltroVentas === cat.nombre ? 'active' : ''}" data-categoria="${cat.nombre}">
                ${cat.nombre}
            </div>
        `).join('')}
    `;

    container.querySelectorAll('.categoria-badge').forEach(badge => {
        badge.addEventListener('click', function() {
            categoriaFiltroVentas = this.getAttribute('data-categoria');
            renderizarFiltrosCategorias();
            renderizarProductos();
        });
    });
}

function renderizarProductos() {
    const container = document.getElementById('lista-productos');
    const busqueda = document.getElementById('buscar-producto').value.toLowerCase();
    
    const productosFiltrados = filtrarProductos(productos, busqueda, categoriaFiltroVentas);

    container.innerHTML = productosFiltrados.map(p => {
        const cantidadActual = cantidadesCarrito[p.id] || 1;
        return `
        <div class="producto-card">
            <div class="categoria-tag">${p.categoria}</div>
            <h3>${p.nombre}</h3>
            <p style="color: #666; font-size: 14px;">C&oacute;digo: ${p.codigo}</p>
            
            <div class="barcode-container">
                <svg id="barcode-${p.id}"></svg>
            </div>
            
            <div class="precio">${formatearMoneda(p.precio)}</div>
            <span class="stock ${p.stock < 10 ? 'bajo' : 'normal'}">
                Stock: ${formatearDecimal(p.stock)}
            </span>
            
            ${p.stock > 0 ? `
                <div class="cantidad-selector">
                    <button type="button" data-action="decrementar" data-producto-id="${p.id}">-</button>
                    <input type="number" 
                           id="cantidad-${p.id}" 
                           value="${cantidadActual}" 
                           min="0.01" 
                           step="0.01"
                           max="${p.stock}"
                           data-producto-id="${p.id}"
                           style="width: 80px;">
                    <button type="button" data-action="incrementar" data-producto-id="${p.id}">+</button>
                </div>
                <button class="btn btn-primary" style="width: 100%;" 
                        data-action="agregar" data-producto-id="${p.id}">
                    &#10133; Agregar
                </button>
            ` : `
                <br><br>
                <button class="btn btn-primary" style="width: 100%;" disabled>
                    &#10060; Sin Stock
                </button>
            `}
        </div>
    `}).join('');

    // Generar códigos de barras
    productosFiltrados.forEach(p => {
        try {
            JsBarcode(`#barcode-${p.id}`, p.codigo, {
                format: "CODE128",
                width: 2,
                height: 40,
                displayValue: false
            });
        } catch (e) {
            console.error('Error generando código de barras:', e);
        }
    });

    agregarEventosCantidad(container);
    agregarEventosAgregar(container);
}

function agregarEventosCantidad(container) {
    container.querySelectorAll('[data-action="incrementar"]').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = parseInt(this.getAttribute('data-producto-id'));
            const input = document.getElementById(`cantidad-${id}`);
            const producto = buscarProductoPorId(productos, id);
            const valorActual = parseFloat(input.value) || 0;
            const nuevoValor = redondearDecimal(valorActual + 0.25); // Incrementar de 0.25 en 0.25
            
            if (nuevoValor <= producto.stock) {
                input.value = nuevoValor;
                cantidadesCarrito[id] = nuevoValor;
            }
        });
    });

    container.querySelectorAll('[data-action="decrementar"]').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = parseInt(this.getAttribute('data-producto-id'));
            const input = document.getElementById(`cantidad-${id}`);
            const valorActual = parseFloat(input.value) || 0;
            const nuevoValor = redondearDecimal(valorActual - 0.25); // Decrementar de 0.25 en 0.25
            
            if (nuevoValor >= 0.01) {
                input.value = nuevoValor;
                cantidadesCarrito[id] = nuevoValor;
            }
        });
    });

    container.querySelectorAll('input[type="number"]').forEach(input => {
        input.addEventListener('change', function() {
            const id = parseInt(this.getAttribute('data-producto-id'));
            const producto = buscarProductoPorId(productos, id);
            let valor = parseFloat(this.value) || 0;
            
            if (valor < 0.01) valor = 0.01;
            if (valor > producto.stock) valor = producto.stock;
            
            valor = redondearDecimal(valor);
            
            this.value = valor;
            cantidadesCarrito[id] = valor;
        });
    });
}

function agregarEventosAgregar(container) {
    container.querySelectorAll('[data-action="agregar"]').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = parseInt(this.getAttribute('data-producto-id'));
            agregarAlCarrito(id);
        });
    });
}

function buscarProducto() {
    renderizarProductos();
}

function agregarAlCarrito(id) {
    const producto = buscarProductoPorId(productos, id);
    if (!producto || producto.stock === 0) return;

    const cantidad = redondearDecimal(parseFloat(cantidadesCarrito[id]) || 1);
    
    if (cantidad <= 0) {
        mostrarToast('La cantidad debe ser mayor a 0', 'warning');
        return;
    }
    
    const itemExistente = carritoActual.find(item => item.id === id);
    
    if (itemExistente) {
        const nuevaCantidad = redondearDecimal(itemExistente.cantidad + cantidad);
        if (nuevaCantidad > producto.stock) {
            mostrarToast(`Stock insuficiente. Disponible: ${formatearDecimal(producto.stock)}`, 'warning');
            return;
        }
        itemExistente.cantidad = nuevaCantidad;
        mostrarToast(`Cantidad actualizada: ${producto.nombre}`, 'info');
    } else {
        carritoActual.push({ ...producto, cantidad });
        mostrarToast(`Producto agregado: ${producto.nombre}`, 'success');
    }

    cantidadesCarrito[id] = 1;
    renderizarProductos();
    renderizarCarrito();
}

function renderizarCarrito() {
    const container = document.getElementById('carrito');
    
    if (carritoActual.length === 0) {
        container.innerHTML = `
            <div class="empty-state">
                <p style="font-size: 18px;">&#128722; Carrito vac&iacute;o</p>
                <p>Agrega productos para comenzar una venta</p>
            </div>
        `;
        return;
    }

    const total = carritoActual.reduce((sum, item) => sum + (item.precio * item.cantidad), 0);

    container.innerHTML = `
        ${carritoActual.map(item => `
            <div class="carrito-item">
                <div style="flex: 1;">
                    <strong>${item.nombre}</strong>
                    <p style="color: #666; font-size: 12px;">${item.categoria}</p>
                    <div style="display: flex; align-items: center; gap: 10px; margin-top: 10px;">
                        <button class="btn btn-small btn-secondary" data-action="decrementar-carrito" data-id="${item.id}">-</button>
                        <input type="number" 
                               value="${item.cantidad}" 
                               min="0.01" 
                               step="0.01" 
                               data-action="editar-cantidad-carrito" 
                               data-id="${item.id}"
                               style="width: 70px; font-weight: bold; text-align: center; padding: 5px;">
                        <button class="btn btn-small btn-secondary" data-action="incrementar-carrito" data-id="${item.id}">+</button>
                        <span style="color: #666; font-size: 14px;">
                            x <span style="cursor: pointer; text-decoration: underline; color: #667eea;" data-action="editar-precio" data-id="${item.id}" title="Click para editar precio">$${formatearMoneda(item.precio)}</span> = $${formatearMoneda(item.cantidad * item.precio)}
                        </span>
                    </div>
                </div>
                <div>
                    <button class="btn btn-danger btn-small" data-action="eliminar-carrito" data-id="${item.id}">
                        &#128465;
                    </button>
                </div>
            </div>
        `).join('')}
        
        <div class="carrito-total">
            <h3>Total a Pagar</h3>
            <div class="total-amount">${formatearMoneda(total)}</div>
            
            <div style="margin: 20px 0;">
                <label style="display: block; margin-bottom: 10px; font-weight: bold; color: #333;">
                    &#128179; Método de Pago
                </label>
                <select id="metodo-pago" style="width: 100%; padding: 10px; font-size: 16px; border: 2px solid #667eea; border-radius: 8px; background: white;">
                    <option value="efectivo">💵 Efectivo</option>
                    <option value="transferencia">🏦 Transferencia</option>
                </select>
            </div>
            
            <button class="btn btn-success" id="btn-finalizar-venta" style="font-size: 18px; padding: 15px 40px;">
                &#9989; Finalizar Venta
            </button>
        </div>
    `;

    agregarEventosCarrito(container);
}

function agregarEventosCarrito(container) {
    container.querySelectorAll('[data-action="incrementar-carrito"]').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = parseInt(this.getAttribute('data-id'));
            const item = carritoActual.find(i => i.id === id);
            const producto = buscarProductoPorId(productos, id);
            
            const nuevaCantidad = redondearDecimal(item.cantidad + 0.25);
            
            if (nuevaCantidad <= producto.stock) {
                item.cantidad = nuevaCantidad;
                renderizarCarrito();
            } else {
                mostrarToast('No hay más stock disponible', 'warning');
            }
        });
    });

    container.querySelectorAll('[data-action="decrementar-carrito"]').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = parseInt(this.getAttribute('data-id'));
            const item = carritoActual.find(i => i.id === id);
            
            const nuevaCantidad = redondearDecimal(item.cantidad - 0.25);
            
            if (nuevaCantidad >= 0.01) {
                item.cantidad = nuevaCantidad;
                renderizarCarrito();
            } else {
                eliminarDelCarrito(id);
            }
        });
    });

    container.querySelectorAll('[data-action="editar-cantidad-carrito"]').forEach(input => {
        input.addEventListener('change', function() {
            const id = parseInt(this.getAttribute('data-id'));
            const item = carritoActual.find(i => i.id === id);
            const producto = buscarProductoPorId(productos, id);
            
            let nuevaCantidad = parseFloat(this.value) || 0;
            
            if (nuevaCantidad < 0.01) {
                nuevaCantidad = 0.01;
            }
            
            if (nuevaCantidad > producto.stock) {
                nuevaCantidad = producto.stock;
                mostrarToast(`Stock máximo: ${formatearDecimal(producto.stock)}`, 'warning');
            }
            
            item.cantidad = redondearDecimal(nuevaCantidad);
            renderizarCarrito();
        });
    });

    container.querySelectorAll('[data-action="eliminar-carrito"]').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = parseInt(this.getAttribute('data-id'));
            eliminarDelCarrito(id);
        });
    });

    container.querySelectorAll('[data-action="editar-precio"]').forEach(span => {
        span.addEventListener('click', function() {
            const id = parseInt(this.getAttribute('data-id'));
            editarPrecioCarrito(id);
        });
    });

    const btnFinalizar = document.getElementById('btn-finalizar-venta');
    if (btnFinalizar) {
        btnFinalizar.addEventListener('click', finalizarVenta);
    }
}

function eliminarDelCarrito(id) {
    const producto = carritoActual.find(i => i.id === id);
    carritoActual = carritoActual.filter(item => item.id !== id);
    mostrarToast(`Producto eliminado: ${producto.nombre}`, 'info');
    renderizarCarrito();
}

function editarPrecioCarrito(id) {
    const item = carritoActual.find(i => i.id === id);
    if (!item) return;
    
    // Solicitar clave de seguridad
    const clave = prompt('🔒 Ingrese la clave de administrador para modificar el precio:');
    
    // Clave de seguridad - puedes cambiarla aquí
    const CLAVE_ADMINISTRADOR = '1234';
    
    if (clave !== CLAVE_ADMINISTRADOR) {
        if (clave !== null) { // Si no presionó cancelar
            mostrarToast('❌ Clave incorrecta. No se puede modificar el precio.', 'error');
        }
        return;
    }
    
    // Si la clave es correcta, solicitar el nuevo precio
    const precioActual = item.precio;
    const nuevoPrecioStr = prompt(`💰 Precio actual: $${formatearMoneda(precioActual)}\n\nIngrese el nuevo precio para "${item.nombre}":`);
    
    if (nuevoPrecioStr === null) return; // Canceló
    
    const nuevoPrecio = parseFloat(nuevoPrecioStr);
    
    if (isNaN(nuevoPrecio) || nuevoPrecio <= 0) {
        mostrarToast('❌ Precio inválido', 'error');
        return;
    }
    
    // Modificar el precio solo en el carrito (no afecta al producto original)
    item.precio = redondearDecimal(nuevoPrecio);
    renderizarCarrito();
    mostrarToast(`✅ Precio modificado: ${item.nombre} - $${formatearMoneda(nuevoPrecio)}`, 'success');
}

function finalizarVenta() {
    if (carritoActual.length === 0) return;

    const metodoPago = document.getElementById('metodo-pago')?.value || 'efectivo';
    const total = carritoActual.reduce((sum, item) => sum + (item.precio * item.cantidad), 0);
    const nuevaVenta = {
        id: generarId(),
        fecha: new Date().toISOString(),
        items: [...carritoActual],
        total,
        metodoPago
    };

    // Actualizar stock (con decimales)
    carritoActual.forEach(itemVendido => {
        const producto = buscarProductoPorId(productos, itemVendido.id);
        if (producto) {
            producto.stock = redondearDecimal(producto.stock - itemVendido.cantidad);
        }
    });

    ventas.push(nuevaVenta);
    
    mostrarTicket(nuevaVenta);
    
    carritoActual = [];
    
    guardarDatosLocalStorage();
    
    if (estaConectadoDrive()) {
        sincronizacionAutomatica(productos);
    }
    
    renderizar();
    
    mostrarToast(`Venta registrada por $${formatearMoneda(total)}`, 'success');
}

// ==================== FUNCIONES AUXILIARES PARA DECIMALES ====================

/**
 * Redondea un número decimal a 2 decimales
 */
function redondearDecimal(numero) {
    return Math.round(numero * 100) / 100;
}

/**
 * Formatea un número decimal para mostrar
 */
function formatearDecimal(numero) {
    return parseFloat(numero).toFixed(2);
}

// El resto del código continúa igual (modales, reportes, etc.)
// Solo se modificaron las partes relacionadas con cantidades

// ==================== MODALES - TICKET ====================

function mostrarTicket(venta) {
    const ticketContent = document.getElementById('ticket-content');
    ticketContent.innerHTML = generarHTMLTicket(venta);
    document.getElementById('modal-ticket').classList.add('active');
}

function imprimirTicket() {
    window.print();
}

function cerrarModalTicket() {
    document.getElementById('modal-ticket').classList.remove('active');
}

// ==================== MODALES - CÓDIGOS DE BARRAS ====================

function abrirModalCodigos() {
    const codigosContent = document.getElementById('codigos-content');
    
    productosSeleccionadosParaImprimir.clear();
    
    codigosContent.innerHTML = productos.map(p => `
        <div class="codigo-barras-item" data-producto-id="${p.id}">
            <strong>${p.nombre}</strong>
            <div class="barcode-container">
                <svg id="barcode-modal-${p.id}"></svg>
            </div>
            <p style="font-weight: bold; margin-top: 10px;">${p.codigo}</p>
            <p style="font-size: 18px; font-weight: bold; color: #667eea; margin-top: 5px;">$${formatearMoneda(p.precio)}</p>
        </div>
    `).join('');

    productos.forEach(p => {
        try {
            JsBarcode(`#barcode-modal-${p.id}`, p.codigo, {
                format: "CODE128",
                width: 2,
                height: 50,
                displayValue: false,
                fontSize: 12
            });
        } catch (e) {
            console.error('Error generando código:', e);
        }
    });

    codigosContent.querySelectorAll('.codigo-barras-item').forEach(item => {
        item.addEventListener('click', function() {
            const id = parseInt(this.getAttribute('data-producto-id'));
            toggleSeleccionProducto(this, id);
        });
    });

    document.getElementById('btn-seleccionar-todos').onclick = seleccionarTodos;
    document.getElementById('btn-deseleccionar-todos').onclick = deseleccionarTodos;
    
    actualizarContadorSeleccionados();
    
    document.getElementById('modal-codigos').classList.add('active');
}

function toggleSeleccionProducto(element, id) {
    if (productosSeleccionadosParaImprimir.has(id)) {
        productosSeleccionadosParaImprimir.delete(id);
        element.classList.remove('selected');
    } else {
        productosSeleccionadosParaImprimir.add(id);
        element.classList.add('selected');
    }
    actualizarContadorSeleccionados();
}

function seleccionarTodos() {
    productosSeleccionadosParaImprimir.clear();
    productos.forEach(p => productosSeleccionadosParaImprimir.add(p.id));
    
    document.querySelectorAll('.codigo-barras-item').forEach(item => {
        item.classList.add('selected');
    });
    
    actualizarContadorSeleccionados();
    mostrarToast('Todos los productos seleccionados', 'success');
}

function deseleccionarTodos() {
    productosSeleccionadosParaImprimir.clear();
    
    document.querySelectorAll('.codigo-barras-item').forEach(item => {
        item.classList.remove('selected');
    });
    
    actualizarContadorSeleccionados();
    mostrarToast('Selección limpiada', 'info');
}

function actualizarContadorSeleccionados() {
    const contador = document.getElementById('contador-seleccionados');
    const cantidad = productosSeleccionadosParaImprimir.size;
    contador.textContent = `${cantidad} producto${cantidad !== 1 ? 's' : ''} seleccionado${cantidad !== 1 ? 's' : ''}`;
    
    if (cantidad === 0) {
        contador.style.color = '#999';
    } else {
        contador.style.color = '#28a745';
    }
}

function imprimirCodigos() {
    if (productosSeleccionadosParaImprimir.size === 0) {
        mostrarToast('Selecciona al menos un producto para imprimir', 'warning');
        return;
    }

    const codigosContent = document.getElementById('codigos-content');
    
    codigosContent.querySelectorAll('.codigo-barras-item').forEach(item => {
        const id = parseInt(item.getAttribute('data-producto-id'));
        if (!productosSeleccionadosParaImprimir.has(id)) {
            item.style.display = 'none';
        }
    });

    setTimeout(() => {
        window.print();
        
        setTimeout(() => {
            codigosContent.querySelectorAll('.codigo-barras-item').forEach(item => {
                item.style.display = 'block';
            });
        }, 500);
    }, 100);
}

function cerrarModalCodigos() {
    document.getElementById('modal-codigos').classList.remove('active');
    productosSeleccionadosParaImprimir.clear();
}

// ==================== VISTA DE INVENTARIO ====================

function renderizarInventario() {
    const container = document.getElementById('tabla-inventario');
    
    if (productos.length === 0) {
        container.innerHTML = '<div class="empty-state"><p>No hay productos registrados</p></div>';
        return;
    }

    const valorTotal = calcularValorInventario(productos);

    container.innerHTML = `
        <div style="background: #f0f4ff; padding: 20px; border-radius: 10px; margin-bottom: 20px;">
            <h3 style="color: #667eea;">&#128176; Valor Total del Inventario: ${formatearMoneda(valorTotal)}</h3>
            <p style="color: #666; margin-top: 10px;">Total de productos: ${productos.length}</p>
        </div>
        <table>
            <thead>
                <tr>
                    <th>C&oacute;digo</th>
                    <th>Nombre</th>
                    <th>Categor&iacute;a</th>
                    <th>Precio</th>
                    <th>Stock</th>
                    <th>Valor</th>
                    <th>Acciones</th>
                </tr>
            </thead>
            <tbody>
                ${productos.map(p => `
                    <tr>
                        <td>${p.codigo}</td>
                        <td><strong>${p.nombre}</strong></td>
                        <td>${p.categoria}</td>
                        <td>${formatearMoneda(p.precio)}</td>
                        <td>
                            <span class="stock ${p.stock < 10 ? 'bajo' : 'normal'}">
                                ${formatearDecimal(p.stock)}
                            </span>
                        </td>
                        <td style="font-weight: bold;">${formatearMoneda(p.precio * p.stock)}</td>
                        <td>
                            <button class="btn btn-info btn-small" data-action="editar" data-id="${p.id}" style="margin-right: 5px;">
                                &#9998;
                            </button>
                            <button class="btn btn-danger btn-small" data-action="eliminar" data-id="${p.id}">
                                &#128465;
                            </button>
                        </td>
                    </tr>
                `).join('')}
            </tbody>
        </table>
    `;

    container.querySelectorAll('[data-action="editar"]').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = parseInt(this.getAttribute('data-id'));
            editarProducto(id);
        });
    });

    container.querySelectorAll('[data-action="eliminar"]').forEach(btn => {
        btn.addEventListener('click', function() {
            const id = parseInt(this.getAttribute('data-id'));
            eliminarProducto(id);
        });
    });
}

// ==================== MODALES - PRODUCTO ====================

function abrirModalProducto(id = null) {
    const modal = document.getElementById('modal-producto');
    const titulo = document.getElementById('modal-producto-titulo');
    
    if (id) {
        const producto = buscarProductoPorId(productos, id);
        titulo.innerHTML = '&#9998; Editar Producto';
        document.getElementById('producto-id').value = producto.id;
        document.getElementById('producto-codigo').value = producto.codigo;
        document.getElementById('producto-nombre').value = producto.nombre;
        document.getElementById('producto-categoria').value = producto.categoria;
        document.getElementById('producto-precio').value = producto.precio;
        document.getElementById('producto-stock').value = producto.stock;
    } else {
        titulo.innerHTML = '&#10133; Agregar Producto';
        document.getElementById('producto-id').value = '';
        document.getElementById('producto-codigo').value = '';
        document.getElementById('producto-nombre').value = '';
        document.getElementById('producto-categoria').value = '';
        document.getElementById('producto-precio').value = '';
        document.getElementById('producto-stock').value = '';
    }
    
    modal.classList.add('active');
}

function cerrarModal() {
    document.getElementById('modal-producto').classList.remove('active');
}

function guardarProducto() {
    const id = document.getElementById('producto-id').value;
    const codigo = sanitizarTexto(document.getElementById('producto-codigo').value);
    const nombre = sanitizarTexto(document.getElementById('producto-nombre').value);
    const categoria = document.getElementById('producto-categoria').value;
    const precio = aDecimal(document.getElementById('producto-precio').value);
    const stock = aDecimal(document.getElementById('producto-stock').value); // Ahora acepta decimales

    const validacion = validarProducto({ codigo, nombre, categoria, precio, stock });
    if (!validacion.valido) {
        mostrarErroresValidacion(validacion.errores);
        return;
    }

    if (codigoYaExiste(productos, codigo, id)) {
        mostrarToast('El código ya existe en otro producto', 'error');
        return;
    }

    if (id) {
        const producto = buscarProductoPorId(productos, parseInt(id));
        producto.codigo = codigo;
        producto.nombre = nombre;
        producto.categoria = categoria;
        producto.precio = precio;
        producto.stock = stock;
        mostrarToast('Producto actualizado correctamente', 'success');
    } else {
        productos.push({
            id: generarId(),
            codigo,
            nombre,
            categoria,
            precio,
            stock
        });
        mostrarToast('Producto agregado correctamente', 'success');
    }

    guardarDatosLocalStorage();
    
    if (estaConectadoDrive()) {
        sincronizacionAutomatica(productos);
    }
    
    renderizar();
    cerrarModal();
}

function editarProducto(id) {
    abrirModalProducto(id);
}

function eliminarProducto(id) {
    const producto = buscarProductoPorId(productos, id);
    if (confirm(`¿Eliminar producto "${producto.nombre}"?`)) {
        productos = productos.filter(p => p.id !== id);
        guardarDatosLocalStorage();
        
        if (estaConectadoDrive()) {
            sincronizacionAutomatica(productos);
        }
        
        renderizar();
        mostrarToast(`Producto eliminado: ${producto.nombre}`, 'info');
    }
}

// ==================== MODALES - CATEGORÍA ====================

function abrirModalCategoria() {
    document.getElementById('categoria-nombre').value = '';
    document.getElementById('modal-categoria').classList.add('active');
}

function cerrarModalCategoria() {
    document.getElementById('modal-categoria').classList.remove('active');
}

function guardarCategoria() {
    const nombre = sanitizarTexto(document.getElementById('categoria-nombre').value);
    
    if (!validarNombre(nombre)) {
        mostrarToast('El nombre debe tener al menos 2 caracteres', 'error');
        return;
    }
    
    if (categorias.find(c => c.nombre === nombre)) {
        mostrarToast('Esta categoría ya existe', 'warning');
        return;
    }

    categorias.push({
        id: generarId(),
        nombre
    });

    guardarDatosLocalStorage();
    renderizar();
    cerrarModalCategoria();
    mostrarToast('Categoría agregada correctamente', 'success');
}

// ==================== VISTA DE REPORTES ====================

function aplicarFiltros() {
    const inicio = document.getElementById('fecha-inicio').value;
    const fin = document.getElementById('fecha-fin').value;
    categoriaFiltro = document.getElementById('filtro-categoria-reportes').value;
    metodoPagoFiltro = document.getElementById('filtro-metodo-pago').value;
    
    if (inicio) fechaInicio = new Date(inicio);
    if (fin) fechaFin = new Date(fin + 'T23:59:59');
    
    renderizarReportes();
    mostrarToast('Filtros aplicados', 'info');
}

function obtenerVentasFiltradas() {
    let ventasFiltradas = filtrarVentasPorFecha(ventas, fechaInicio, fechaFin);
    
    if (categoriaFiltro) {
        ventasFiltradas = filtrarVentasPorCategoria(ventasFiltradas, categoriaFiltro);
    }
    
    if (metodoPagoFiltro) {
        ventasFiltradas = ventasFiltradas.filter(venta => {
            const metodo = venta.metodoPago || 'efectivo';
            return metodo === metodoPagoFiltro;
        });
    }
    
    return ventasFiltradas;
}

function renderizarReportes() {
    renderizarEstadisticas();
    renderizarVentasPorDia();
    renderizarVentasPorCategoria();
    renderizarVentasPorMetodoPago();
    renderizarHistorialVentas();
}

function renderizarEstadisticas() {
    const container = document.getElementById('estadisticas');
    const ventasFiltradas = obtenerVentasFiltradas();
    const stats = calcularEstadisticasVentas(ventasFiltradas);

    container.innerHTML = `
        <div class="stat-card blue">
            <h3>Total Ventas</h3>
            <div class="stat-value">${stats.totalVentas}</div>
        </div>
        <div class="stat-card green">
            <h3>Ingresos Totales</h3>
            <div class="stat-value">${formatearMoneda(stats.ingresosTotales)}</div>
        </div>
        <div class="stat-card purple">
            <h3>Promedio por Venta</h3>
            <div class="stat-value">${formatearMoneda(stats.promedio)}</div>
        </div>
        <div class="stat-card orange">
            <h3>Productos Vendidos</h3>
            <div class="stat-value">${formatearDecimal(stats.totalProductos)}</div>
        </div>
    `;
}

function renderizarVentasPorDia() {
    const container = document.getElementById('tabla-ventas-dia');
    const ventasFiltradas = obtenerVentasFiltradas();
    const ventasPorDia = agruparVentasPorFecha(ventasFiltradas);

    const filas = Object.entries(ventasPorDia)
        .sort(([a], [b]) => new Date(b) - new Date(a))
        .map(([fecha, datos]) => `
        <tr>
            <td>${fecha}</td>
            <td>${datos.cantidad}</td>
            <td style="color: #28a745; font-weight: bold;">${formatearMoneda(datos.total)}</td>
        </tr>
    `).join('');

    container.innerHTML = `
        <table>
            <thead>
                <tr>
                    <th>Fecha</th>
                    <th>Cantidad Ventas</th>
                    <th>Total</th>
                </tr>
            </thead>
            <tbody>
                ${filas || '<tr><td colspan="3" style="text-align: center;">No hay ventas</td></tr>'}
            </tbody>
        </table>
    `;
}

function renderizarVentasPorCategoria() {
    const container = document.getElementById('tabla-ventas-categoria');
    const ventasFiltradas = obtenerVentasFiltradas();
    const ventasPorCategoria = agruparVentasPorCategoria(ventasFiltradas);

    const filas = Object.entries(ventasPorCategoria)
        .sort(([, a], [, b]) => b.total - a.total)
        .map(([categoria, datos]) => `
        <tr>
            <td><strong>${categoria}</strong></td>
            <td>${formatearDecimal(datos.cantidad)}</td>
            <td style="color: #28a745; font-weight: bold;">${formatearMoneda(datos.total)}</td>
        </tr>
    `).join('');

    container.innerHTML = `
        <table>
            <thead>
                <tr>
                    <th>Categor&iacute;a</th>
                    <th>Unidades Vendidas</th>
                    <th>Total</th>
                </tr>
            </thead>
            <tbody>
                ${filas || '<tr><td colspan="3" style="text-align: center;">No hay ventas</td></tr>'}
            </tbody>
        </table>
    `;
}

function renderizarVentasPorMetodoPago() {
    const container = document.getElementById('tabla-ventas-metodo');
    const ventasFiltradas = obtenerVentasFiltradas();
    
    // Agrupar ventas por método de pago
    const ventasPorMetodo = ventasFiltradas.reduce((acc, venta) => {
        const metodo = venta.metodoPago || 'efectivo'; // Por defecto efectivo para ventas antiguas
        if (!acc[metodo]) {
            acc[metodo] = { cantidad: 0, total: 0 };
        }
        acc[metodo].cantidad++;
        acc[metodo].total += venta.total;
        return acc;
    }, {});

    const filas = Object.entries(ventasPorMetodo)
        .sort(([, a], [, b]) => b.total - a.total)
        .map(([metodo, datos]) => {
            const icono = metodo === 'efectivo' ? '💵' : '🏦';
            const nombreMetodo = metodo === 'efectivo' ? 'Efectivo' : 'Transferencia';
            return `
            <tr>
                <td><strong>${icono} ${nombreMetodo}</strong></td>
                <td>${datos.cantidad}</td>
                <td style="color: #28a745; font-weight: bold;">${formatearMoneda(datos.total)}</td>
            </tr>
        `;
        }).join('');

    container.innerHTML = `
        <table>
            <thead>
                <tr>
                    <th>Método de Pago</th>
                    <th>Cantidad Ventas</th>
                    <th>Total</th>
                </tr>
            </thead>
            <tbody>
                ${filas || '<tr><td colspan="3" style="text-align: center;">No hay ventas</td></tr>'}
            </tbody>
        </table>
    `;
}

function renderizarHistorialVentas() {
    const container = document.getElementById('historial-ventas');
    const ventasFiltradas = obtenerVentasFiltradas();

    if (ventasFiltradas.length === 0) {
        container.innerHTML = '<div class="empty-state"><p>No hay ventas</p></div>';
        return;
    }

    const ventasOrdenadas = [...ventasFiltradas].sort((a, b) => new Date(b.fecha) - new Date(a.fecha));

    container.innerHTML = ventasOrdenadas.map(venta => {
        const metodoPago = venta.metodoPago || 'efectivo';
        const iconoMetodo = metodoPago === 'efectivo' ? '💵' : '🏦';
        const nombreMetodo = metodoPago === 'efectivo' ? 'Efectivo' : 'Transferencia';
        
        return `
        <div class="venta-historia">
            <div class="venta-historia-header">
                <div>
                    <p style="color: #666; font-size: 14px;">
                        &#128197; ${formatearFechaHora(venta.fecha)}
                    </p>
                    <p style="color: #667eea; font-size: 13px; margin-top: 3px;">
                        ${iconoMetodo} ${nombreMetodo}
                    </p>
                </div>
                <div class="venta-historia-total">${formatearMoneda(venta.total)}</div>
            </div>
            ${venta.items.map(item => `
                <div class="venta-item">
                    <span>${item.nombre} (${item.categoria}) x${formatearDecimal(item.cantidad)}</span>
                    <span style="font-weight: 600;">${formatearMoneda(item.precio * item.cantidad)}</span>
                </div>
            `).join('')}
        </div>
    `;
    }).join('');
}

function exportarReportesExcel() {
    const wb = XLSX.utils.book_new();
    const ventasFiltradas = obtenerVentasFiltradas();

    const ventasPorDia = agruparVentasPorFecha(ventasFiltradas);
    const datosVentasDia = [['Fecha', 'Cantidad Ventas', 'Total']];
    Object.entries(ventasPorDia).forEach(([fecha, datos]) => {
        datosVentasDia.push([fecha, datos.cantidad, datos.total]);
    });
    const wsVentasDia = XLSX.utils.aoa_to_sheet(datosVentasDia);
    XLSX.utils.book_append_sheet(wb, wsVentasDia, 'Ventas por Día');

    const ventasPorCategoria = agruparVentasPorCategoria(ventasFiltradas);
    const datosVentasCategoria = [['Categoría', 'Unidades Vendidas', 'Total']];
    Object.entries(ventasPorCategoria).forEach(([categoria, datos]) => {
        datosVentasCategoria.push([categoria, datos.cantidad, datos.total]);
    });
    const wsVentasCategoria = XLSX.utils.aoa_to_sheet(datosVentasCategoria);
    XLSX.utils.book_append_sheet(wb, wsVentasCategoria, 'Ventas por Categoría');

    // Ventas por Método de Pago
    const ventasPorMetodo = ventasFiltradas.reduce((acc, venta) => {
        const metodo = venta.metodoPago || 'efectivo';
        if (!acc[metodo]) {
            acc[metodo] = { cantidad: 0, total: 0 };
        }
        acc[metodo].cantidad++;
        acc[metodo].total += venta.total;
        return acc;
    }, {});
    const datosVentasMetodo = [['Método de Pago', 'Cantidad Ventas', 'Total']];
    Object.entries(ventasPorMetodo).forEach(([metodo, datos]) => {
        const nombreMetodo = metodo === 'efectivo' ? 'Efectivo' : 'Transferencia';
        datosVentasMetodo.push([nombreMetodo, datos.cantidad, datos.total]);
    });
    const wsVentasMetodo = XLSX.utils.aoa_to_sheet(datosVentasMetodo);
    XLSX.utils.book_append_sheet(wb, wsVentasMetodo, 'Ventas por Método Pago');

    const datosDetalleVentas = [['Fecha', 'Producto', 'Categoría', 'Cantidad', 'Precio Unitario', 'Subtotal', 'Total Venta', 'Método Pago']];
    ventasFiltradas.forEach(v => {
        const fecha = formatearFechaHora(v.fecha);
        const metodoPago = v.metodoPago || 'efectivo';
        const nombreMetodo = metodoPago === 'efectivo' ? 'Efectivo' : 'Transferencia';
        v.items.forEach(item => {
            datosDetalleVentas.push([
                fecha,
                item.nombre,
                item.categoria,
                item.cantidad,
                item.precio,
                item.precio * item.cantidad,
                v.total,
                nombreMetodo
            ]);
        });
    });
    const wsDetalle = XLSX.utils.aoa_to_sheet(datosDetalleVentas);
    XLSX.utils.book_append_sheet(wb, wsDetalle, 'Detalle Ventas');

    const datosInventario = [['Categoría', 'Código', 'Nombre', 'Precio', 'Stock', 'Valor Inventario']];
    productos.forEach(p => {
        datosInventario.push([
            p.categoria,
            p.codigo,
            p.nombre,
            p.precio,
            p.stock,
            p.precio * p.stock
        ]);
    });
    const wsInventario = XLSX.utils.aoa_to_sheet(datosInventario);
    XLSX.utils.book_append_sheet(wb, wsInventario, 'Inventario Actual');

    const fecha = new Date().toISOString().split('T')[0];
    XLSX.writeFile(wb, `reporte_ventas_${fecha}.xlsx`);
    
    mostrarToast('Reporte completo exportado a Excel', 'success');
}

// ==================== VISTA DE CATEGORÍAS ====================

function renderizarCategorias() {
    renderizarStatsCategorias();
    renderizarTablaCategorias();
}

function renderizarStatsCategorias() {
    const container = document.getElementById('stats-categorias');
    
    const statsCategorias = categorias.map(cat => {
        const productosCategoria = productos.filter(p => p.categoria === cat.nombre);
        const totalProductos = productosCategoria.length;
        const valorInventario = productosCategoria.reduce((sum, p) => sum + (p.precio * p.stock), 0);
        
        return { categoria: cat.nombre, totalProductos, valorInventario };
    });

    container.innerHTML = statsCategorias.map(stat => `
        <div class="stat-card blue">
            <h3>${stat.categoria}</h3>
            <div class="stat-value">${stat.totalProductos}</div>
            <p style="margin-top: 10px; font-size: 16px;">Productos</p>
            <p style="margin-top: 5px; font-size: 18px; font-weight: bold;">${formatearMoneda(stat.valorInventario)}</p>
        </div>
    `).join('');
}

function renderizarTablaCategorias() {
    const container = document.getElementById('tabla-categorias');
    
    const datosCategorias = categorias.map(cat => {
        const productosCategoria = productos.filter(p => p.categoria === cat.nombre);
        return {
            categoria: cat.nombre,
            productos: productosCategoria
        };
    });

    container.innerHTML = datosCategorias.map(cat => `
        <div style="margin-bottom: 30px;">
            <h3 style="margin-bottom: 15px; color: #667eea;">&#128230; ${cat.categoria} (${cat.productos.length} productos)</h3>
            <table>
                <thead>
                    <tr>
                        <th>C&oacute;digo</th>
                        <th>Nombre</th>
                        <th>Precio</th>
                        <th>Stock</th>
                        <th>Valor</th>
                    </tr>
                </thead>
                <tbody>
                    ${cat.productos.map(p => `
                        <tr>
                            <td>${p.codigo}</td>
                            <td><strong>${p.nombre}</strong></td>
                            <td>${formatearMoneda(p.precio)}</td>
                            <td>
                                <span class="stock ${p.stock < 10 ? 'bajo' : 'normal'}">
                                    ${formatearDecimal(p.stock)}
                                </span>
                            </td>
                            <td style="font-weight: bold;">${formatearMoneda(p.precio * p.stock)}</td>
                        </tr>
                    `).join('')}
                </tbody>
            </table>
        </div>
    `).join('');
}

window.addEventListener('load', init);

console.log('✅ app.js cargado correctamente con soporte para cantidades decimales');