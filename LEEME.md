# Caja Feria Sant Boi

Aplicación de cobros (TPV) para el puesto de la feria de Sant Boi.

- Se abre desde el navegador: https://nathangonzalezcruz-ui.github.io/caja-feria-santboi/
- Cada negocio tiene su propio código de 6 cifras. Solo se pide la primera vez en cada aparato.
- Los datos (carta, ventas, gastos, caja diaria, reparto) se guardan en Firebase (proyecto `caja-feria-santboi`)
  y se ven en todos los aparatos con el código. Sin cobertura, se guardan en el aparato y se suben al volver la conexión.
- Impresora de tickets: Chrome en tablet Android con la impresora conectada por USB (Ajustes → Tickets y cocina).

## Archivos

- `index.html`, `css/`, `js/`: la app (sin herramientas de compilación).
- `js/cloud.js`: conexión con Firebase. `js/firebase-config.js`: identificador público del proyecto.
- `vendor/firebase/`: librerías de Firebase (versión 13.4.0) incluidas para que funcione sin depender de otras webs.
- `firestore.rules`: reglas de seguridad publicadas en Firebase (cada negocio solo ve lo suyo).
- `sw.js`: guarda la app en el aparato para que abra sin conexión.
