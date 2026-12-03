# Al Día

Tareas, reuniones y recordatorios de Julián Hincapié y Luis Miguel Cuadros.

La app se abre en https://desarrollo-dirco-pec.github.io/al-dia/ desde el computador o el celular. Cada persona entra con su número de celular y su PIN.

## Cómo está armada

- `index.html` es la página. GitHub Pages la publica sola cada vez que cambia.
- Los datos están en la hoja de Google de Al Día. La página se los pide a Apps Script, que está pegado a esa hoja.
- `apps-script/` guarda una copia de lo que va en Apps Script. `Code.gs` es el servidor (datos, PIN, correos, respaldos y calendarios) y `appsscript.json` su configuración.
- `manifest.webmanifest` e `icons/` permiten agregar Al Día a la pantalla de inicio del celular.

## Cuando cambie Code.gs

1. Abre la hoja Al Día y entra a Extensiones › Apps Script.
2. Pega el `Code.gs` nuevo y guarda.
3. Entra a Implementar › Gestionar implementaciones, toca el lápiz, elige Nueva versión y toca Implementar. La dirección del servidor no cambia.

En Apps Script también debe quedar el archivo `Index.html` con el mismo contenido de `index.html`. Sirve de respaldo para el link viejo de Google.
