# Caja Feria Sant Boi

App de cobro para el puesto de comida de la Fira de la Puríssima de Sant Boi. Es una web que se instala en el móvil o la tablet como si fuera una app, sin suscripción.

- **Dirección:** https://nathangonzalezcruz-ui.github.io/caja-feria-santboi/ (GitHub Pages, rama `main`, carpeta raíz).
- **Datos:** en Firebase (proyecto `caja-feria-santboi`, plan gratuito), compartidos entre todos los móviles del mismo negocio. Cada móvil guarda primero en local, así que sigue cobrando sin cobertura y sube los datos al recuperarla.

## Cómo funciona

- **Negocios:** al abrir la app se elige el negocio. Cada uno tiene sus propios datos y un código de 6 cifras que se pide una sola vez en cada móvil. Lo usa como contraseña de su cuenta en Firebase (`<negocio>@negocios.caja-feria-santboi.app`).
- **Perfiles (opcional):** *Caja* solo vende, ve las 5 últimas ventas (para anular o reimprimir) y la cocina. *Encargado* lo ve todo, con su contraseña.
- **Cobrar:** pedido con número del día (solo número, sin nombre), efectivo con cálculo del cambio y propina, tarjeta o cuenta dividida. Admite combos con elección, productos personalizados y precios especiales.
- **Jornadas:** al empezar el día se apunta el dinero que hay en caja y al terminar se hace caja para ver si cuadra.
- **Gastos:** cada socio apunta lo que ha pagado desde su móvil. También hay gastos pagados con la caja y gastos pendientes de pago.
- **Reparto:** cada socio recupera lo que pagó de su bolsillo y se lleva su porcentaje del beneficio y de las propinas. Si hay pérdidas, también se reparten por porcentajes. Los gastos de la caja y los pendientes no se devuelven a nadie.
- **Tickets:** impresora térmica (por ejemplo, Citizen CT-S310II) por USB o Bluetooth. Solo funciona en navegadores que lo permiten (Chrome en Android u ordenador; Safari de iPhone/iPad no). Se imprime solo si el pedido lleva comida, y cada negocio decide si usa impresora.
- **Pantalla de cocina (opcional):** una tablet en cocina donde salen las comandas con comida.
- **Factura simplificada (opcional):** con nombre, NIF e IVA del negocio, numeración correlativa por año. Cobrar desde un solo móvil, porque la numeración la calcula cada aparato.
- **Excel y feria:** estadísticas, exportación a Excel y «Finalizar feria», que archiva ventas, gastos, cierres y reparto, y deja la app limpia para la siguiente. La carta, los precios, los costes y los socios se mantienen.

## Archivos

| Archivo | Qué hace |
|---|---|
| `index.html`, `css/app.css` | Página y estilos |
| `js/app.js` | Pantallas y lógica de la app |
| `js/money.js` | Importes en céntimos, precio del pedido, cambio y propinas |
| `js/settle.js` | Reparto final entre socios |
| `js/stats.js` | Estadísticas (por hora, jornada y producto) |
| `js/time.js` | Fechas y horas en hora de España |
| `js/db.js`, `js/cloud.js` | Guardado en el aparato y sincronización con Firebase |
| `js/print.js` | Tickets para la impresora térmica |
| `js/excel.js` | Exportación a Excel |
| `js/firebase-config.js` | Identificador público del proyecto de Firebase (no es secreto) |
| `firestore.rules` | Quién puede leer y escribir cada negocio en Firebase |
| `sw.js`, `manifest.webmanifest`, `icons/` | Funcionamiento sin conexión e instalación |
| `vendor/firebase/` | Librerías de Firebase copiadas (no se descargan de fuera) |
| `tests/` | Pruebas de los cálculos |

## Instalar en un móvil o tablet

1. Abre la dirección con conexión: en Safari si es iPhone o iPad, en Chrome si es Android.
2. iPhone/iPad: **Compartir → Añadir a pantalla de inicio**. Android: menú **⋮ → Instalar app** (o *Añadir a pantalla de inicio*).
3. Ábrela **siempre desde el icono**: los datos del navegador y los del icono van por separado.

## Publicar una versión nueva

1. Sube los cambios a la rama `main`. GitHub Pages publica solo en 1 o 2 minutos.
2. En `sw.js`, cambia `CACHE` (por ejemplo, de `caja-v0.43.0` a `caja-v0.44.0`) para que los móviles descarguen los archivos nuevos.
3. En cada móvil, con conexión, cierra la app y ábrela dos veces desde el icono.

Si cambias `firestore.rules`, hay que publicarlas también en la consola de Firebase (Firestore → Reglas): GitHub no las aplica.

## Pruebas

Con Node.js 22 o posterior:

```sh
node --test tests/*.test.mjs
```

Comprueban los cálculos de dinero (importes, cambio, propinas, descuentos), el reparto (que cuadre al céntimo con beneficio, pérdidas, gastos de caja, pendientes y anulados), las estadísticas y las fechas en hora de España. No prueban las pantallas: después de tocar `js/app.js`, revisa la app a mano antes de una feria.
