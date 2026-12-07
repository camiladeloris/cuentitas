# Cuentitas ✿ — Fase 1

```
apps-script/Code.gs   → el "servidor": se pega dentro de tu Google Sheet
index.html y demás    → la app web que instalas en tu iPhone
```

## 1. Crear tu Google Sheet (5 min)

1. Entra a [sheets.new](https://sheets.new) y ponle nombre, ej. **Cuentitas**.
2. Menú **Extensiones → Apps Script**.
3. Borra lo que haya en `Código.gs`, pega todo `apps-script/Code.gs` y guarda (⌘S).
4. Arriba, elige la función **`setup`** y dale **Ejecutar**.
   - Google te pedirá permisos: *Revisar permisos → tu cuenta → Configuración avanzada → Ir a Cuentitas (no seguro) → Permitir*. Sale "no seguro" porque el script es tuyo y no está verificado por Google, es normal.
5. Regresa a la hoja: verás un aviso con **tu clave**. Guárdala.
   (Después la puedes ver en el menú **🌸 Cuentitas → Ver mi clave**.)

Se crean 4 pestañas:

| Pestaña | Qué tiene |
|---|---|
| **Movimientos** | Un renglón por gasto/ingreso. Puedes editar aquí también. |
| **Categorías** | Tus categorías con emoji y color. Puedes agregar o cambiar. |
| **Resumen mensual** | Ingresos, gastos, balance, método de pago y cada categoría por mes + gráfica. |
| **Resumen quincenal** | Lo mismo pero por quincena (1–15 y 16–fin). La quincena actual se resalta. |

> Si agregas una categoría nueva, usa **🌸 Cuentitas → Actualizar resúmenes** para que aparezca como columna.
> Para ver otro año, cambia el número en la celda **B2** de los resúmenes.

## 2. Publicar el script como app web

1. En Apps Script: **Implementar → Nueva implementación**.
2. Tipo (⚙️): **Aplicación web**.
3. *Ejecutar como:* **Yo** · *Quién tiene acceso:* **Cualquier usuario**.
4. **Implementar** y copia la URL que termina en **`/exec`**.

"Cualquier usuario" solo significa que la app puede llamar al script. Sin tu clave, el script no lee ni escribe nada.

> Si algún día cambias `Code.gs`: **Implementar → Administrar implementaciones → ✏️ → Versión: Nueva versión**. Así la URL se mantiene igual.

## 3. Subir la app a internet (GitHub Pages, gratis)

1. En GitHub crea un repositorio nuevo, ej. `cuentitas`.
2. **Add file → Upload files** y arrastra **todos los archivos de esta carpeta**.
3. **Settings → Pages → Branch: main / root → Save**.
4. En 1–2 minutos queda en `https://TU-USUARIO.github.io/cuentitas/`.

(También puedes arrastrar esta carpeta a [app.netlify.com/drop](https://app.netlify.com/drop).)

## 4. Instalarla en tu iPhone

1. Abre la URL en **Safari** → botón compartir → **Agregar a pantalla de inicio**.
2. Abre Cuentitas → **Ajustes** → pega la URL `/exec` y tu clave → **Guardar y conectar**.

Si no hay señal (súper, estacionamiento) igual puedes registrar: se guarda en el teléfono y se sube solo cuando vuelva la conexión. La pastilla de arriba te dice si tienes algo "sin subir".

## Cómo usarla

- **Registrar:** monto → método → concepto → categoría. La fecha se pone sola en "hoy".
- **¿Sin tiempo?** Pon solo monto + método y dale **Guardar y completar después**. Queda en **Movimientos → Por revisar**.
- **Sugerencias:** cuando repites un concepto (ej. "Oxxo"), la app te sugiere la categoría que usaste la última vez.
- **Editar o borrar:** toca cualquier movimiento en la lista.

---

# Fase 2 — Gastos automáticos desde los correos de Banamex 📧

```
Banamex → tu Outlook → (regla de reenvío) → tu Gmail → (script cada 10 min) → Google Sheet → app
```

## 1. Regla en Outlook para reenviar las alertas a tu Gmail

Desde la computadora, en [outlook.live.com](https://outlook.live.com):

1. ⚙️ **Configuración → Correo → Reglas → + Agregar nueva regla**.
2. Nombre: `Banamex a Gmail`.
3. **Condición:** *De* → elige el remitente de las alertas de Banamex (ábrete una alerta y copia la dirección exacta).
   Como respaldo, agrega *El cuerpo del mensaje incluye* → `siguiente operación`.
4. **Acción:** *Reenviar a* → la cuenta de Gmail donde vive tu Google Sheet.
5. Guarda.

> Si Outlook te pide verificar tu cuenta para reenviar, sigue sus pasos. A veces lo pide la primera vez.

## 2. Actualizar el script

1. En Apps Script, reemplaza todo `Code.gs` con la versión nueva y guarda.
2. Vuelve a ejecutar **`setup`**. No borra nada: solo agrega la columna nueva **Comercio**.
3. Google te pedirá permiso para **leer tu Gmail**. Es necesario para leer las alertas, y el script solo procesa los correos que dicen "Se realizó la siguiente operación".
4. **Implementar → Administrar implementaciones → ✏️ → Versión: Nueva versión → Implementar**. Así la URL de la app no cambia.
5. En la hoja: menú **🌸 Cuentitas → 📧 Activar importación automática**.

## 3. Probarlo

Reenvía a mano a tu Gmail una alerta de Banamex que ya tengas en Outlook. Luego usa **🌸 Cuentitas → 📧 Importar correos de Banamex ahora**. Debe aparecer en **Movimientos** de la hoja y en **Por revisar** en la app, con la etiqueta **📧 Banamex**.

## Cómo funciona

- Cada compra llega como **Gasto · Débito**, con su fecha y su monto. El concepto es el nombre del comercio ("Abts Dq Laguna Tampico"). En las notas quedan la tarjeta, el número de autorización y la hora.
- **Aprende:** la primera vez le pones categoría, y si quieres le cambias el nombre (ej. "Dairy Queen"). La próxima vez que pagues en ese comercio llegará ya con "Dairy Queen · Comida" y no tendrás que revisarlo.
- **No duplica:** cada alerta se registra una sola vez, gracias al número de autorización.
- **Si ya lo habías capturado a mano** (mismo día, mismo monto, débito), el gasto llega marcado como **⚠️ ¿Duplicado?** en Por revisar, para que borres uno de los dos.
- **Retiros en cajero:** Banamex los manda con el mismo formato ("Retiro/Compra"). Si sacas efectivo y luego registras en qué lo gastaste, borra el retiro para no contarlo doble.
