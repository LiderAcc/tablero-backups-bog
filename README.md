# Tablero de disponibilidad de backups – Bogotá

Tablero web que muestra qué colaboradores backup están disponibles, asignados o no disponibles por día.

- **Datos:** Google Sheet `PROGRAMACION BACKUPS BOG` (hojas PROGRAMACION y COLABORADORES).
- **Puente:** Apps Script del Sheet (`Codigo.gs`), que entrega los datos en JSON con `?json=1`.
- **Página:** `index.html`, publicada con GitHub Pages. La URL del Apps Script va en `API_URL`.

Para actualizar la programación solo se agregan filas en el Sheet; el tablero se refresca cada 5 minutos.
