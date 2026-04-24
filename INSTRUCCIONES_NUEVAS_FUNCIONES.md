# 📋 Instrucciones - Nuevas Funcionalidades

## 🎯 Resumen de Mejoras Implementadas

Se han agregado dos funcionalidades importantes al sistema de ventas:

---

## 1️⃣ Filtro de Ventas por Método de Pago

### ¿Dónde está?
- **Ubicación:** Pestaña "Reportes" → Sección de Filtros

### ¿Cómo usarlo?
1. Ve a la pestaña **📊 Reportes**
2. En la sección de **Filtros de Búsqueda** verás un nuevo campo:
   - **Método de Pago:** con opciones:
     - 💵 Efectivo
     - 🏦 Transferencia
     - Todos (para ver ambos)

3. Selecciona el método de pago que deseas filtrar
4. Haz clic en **"Aplicar Filtros"**

### ¿Qué muestra?
- Las estadísticas se actualizarán mostrando solo las ventas del método seleccionado
- Las tablas de ventas por día y categoría reflejarán solo ese método
- El historial mostrará únicamente las ventas filtradas

### Combinación de Filtros
Puedes combinar este filtro con:
- ✅ Fecha de inicio y fin
- ✅ Categoría de productos
- ✅ Método de pago

---

## 2️⃣ Modificar Precio en la Venta (con Clave de Seguridad)

### ¿Para qué sirve?
Esta función permite cambiar el precio de un producto **SOLO en la venta actual**, sin modificar el precio original del producto en el inventario.

### 🔐 Clave de Administrador
- **Clave por defecto:** `1234`
- **Ubicación de la clave:** Archivo `app.js`, función `editarPrecioCarrito()`
- **Para cambiar la clave:** Busca en `app.js` la línea:
  ```javascript
  const CLAVE_ADMINISTRADOR = '1234';
  ```
  Y cámbiala por tu clave preferida.

### ¿Cómo usar esta función?

#### Paso 1: Agregar producto al carrito
- Agrega el producto que deseas vender al carrito normalmente

#### Paso 2: Hacer clic en el precio
- En el carrito, verás el precio del producto con este formato:
  ```
  x $50.00 = $50.00
  ```
- El precio ($50.00) aparecerá **subrayado y en color azul** - esto indica que puedes hacer clic

#### Paso 3: Ingresar la clave
- Haz clic en el precio
- Aparecerá un cuadro de diálogo pidiendo: **"Ingrese la clave de administrador"**
- Ingresa la clave (por defecto: `1234`)
- Si la clave es incorrecta, se mostrará un mensaje de error

#### Paso 4: Ingresar nuevo precio
- Si la clave es correcta, aparecerá otro cuadro mostrando el precio actual
- Ingresa el nuevo precio que deseas aplicar
- El precio se actualizará **solo en el carrito**

### ⚠️ Importante
- ✅ El precio modificado **SOLO afecta la venta actual**
- ✅ El producto en el inventario **mantiene su precio original**
- ✅ La siguiente vez que agregues el producto, tendrá su precio normal
- ✅ El ticket de venta mostrará el precio modificado
- ✅ Los reportes registrarán la venta con el precio modificado

### Ejemplo de Uso
```
Producto: Laptop HP
Precio original: $800.00
Stock disponible: 5

1. Agregas la laptop al carrito
2. Click en el precio $800.00
3. Ingresas clave: 1234
4. Ingresas nuevo precio: 750.00
5. El carrito muestra: x $750.00 = $750.00
6. Al finalizar la venta, el cliente paga $750.00
7. La laptop en inventario sigue costando $800.00
```

---

## 📊 Tabla de Ventas por Método de Pago

### ¿Dónde verla?
- **Ubicación:** Pestaña "Reportes" → Sección "💰 Ventas por Método de Pago"

### ¿Qué muestra?
Una tabla con:
- 💵 **Efectivo:** Cantidad de ventas y total recaudado
- 🏦 **Transferencia:** Cantidad de ventas y total recaudado

### Exportar a Excel
Cuando exportes los reportes a Excel, se incluirá una nueva hoja llamada **"Ventas por Método Pago"** con esta información.

---

## 🎫 Ticket de Venta Actualizado

Los tickets ahora incluyen:
- **Método de Pago:** Efectivo o Transferencia
- Si modificaste el precio de algún producto, el ticket mostrará el precio modificado

---

## 📈 Historial de Ventas

Cada venta en el historial ahora muestra:
- 📅 Fecha y hora
- 💵/🏦 Método de pago usado (con icono)
- 💰 Total de la venta
- 📦 Productos vendidos

---

## 🔒 Seguridad

### Cambiar la Clave de Administrador

1. Abre el archivo **`app.js`**
2. Busca la función `editarPrecioCarrito`
3. Localiza la línea:
   ```javascript
   const CLAVE_ADMINISTRADOR = '1234';
   ```
4. Cambia `'1234'` por tu clave deseada, por ejemplo:
   ```javascript
   const CLAVE_ADMINISTRADOR = 'MiClave2024';
   ```
5. Guarda el archivo

### Recomendaciones de Seguridad
- ✅ Usa una clave alfanumérica compleja
- ✅ No compartas la clave con personal no autorizado
- ✅ Cambia la clave periódicamente
- ✅ Guarda una copia de la clave en un lugar seguro

---

## 🚀 Flujo Completo de Uso

### Ejemplo: Venta con descuento por transferencia

```
1. Cliente desea comprar:
   - Laptop HP: $800.00
   - Mouse Logitech: $25.00

2. Agregas ambos productos al carrito

3. Cliente pagará por transferencia y negoció un descuento en la laptop

4. Haces clic en el precio de la laptop ($800.00)
   → Ingresas clave: 1234
   → Ingresas nuevo precio: 750.00

5. En "Método de Pago" seleccionas: 🏦 Transferencia

6. Click en "Finalizar Venta"

7. Se genera el ticket mostrando:
   - Laptop HP: $750.00
   - Mouse Logitech: $25.00
   - Método de Pago: 🏦 Transferencia
   - Total: $775.00

8. En reportes, esta venta aparecerá:
   - En "Ventas por Método de Pago" → Transferencia
   - Puedes filtrar solo transferencias para ver todas estas ventas
```

---

## ❓ Preguntas Frecuentes

### ¿Puedo modificar múltiples precios en la misma venta?
Sí, puedes hacer clic en cada precio individualmente y modificarlos uno por uno.

### ¿La clave se pide cada vez?
Sí, por seguridad se solicita la clave cada vez que quieras modificar un precio.

### ¿Qué pasa si olvido la clave?
Deberás editar el archivo `app.js` y cambiar la clave en el código.

### ¿Los precios modificados afectan el inventario?
No, los precios modificados solo aplican a la venta actual. El inventario mantiene los precios originales.

### ¿Puedo ver el historial de precios modificados?
El sistema guarda la venta con el precio final. Si necesitas auditoría de cambios de precios, deberás implementar un registro adicional.

---

## 📞 Soporte

Si tienes dudas o necesitas ayuda adicional, contacta al administrador del sistema.

---

**Versión del Sistema:** 2.0
**Fecha de actualización:** Febrero 2026
