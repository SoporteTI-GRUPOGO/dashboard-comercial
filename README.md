# Dashboard comercial GO HOUSE

https://soporteti-grupogo.github.io/dashboard-comercial/

El dashboard se actualiza solo cada 30 minutos (de 7:00 a 21:30, hora de Lima). Un robot en GitHub Actions entra a Sperant, hace los pasos del manual (Leads › Leads, F. Creación, Incluir leads desestimados, Exportar › Excel Estándar) y publica los datos.

## Cómo se protegen los datos

- Se publican **sin nombres ni celulares** de clientes.
- El archivo de datos está **cifrado** (AES-256-GCM). Solo se abre con la clave del equipo, que el dashboard pide una vez y puede recordar en ese equipo.
- Los datos no se guardan en el historial del repositorio: se publican directo en GitHub Pages en cada ejecución.
- El registro de cada ejecución (pestaña Actions) solo muestra totales, nunca datos de clientes.
- El botón **Importar Excel** sigue funcionando igual: el Excel se procesa solo en el navegador.

## Secretos (Settings › Secrets and variables › Actions)

| Secreto | Qué es |
|---|---|
| `SPERANT_USUARIO` | Usuario de Sperant dedicado al reporte |
| `SPERANT_CONTRASENA` | Su contraseña |
| `DASHBOARD_CLAVE` | Clave con la que el equipo abre el dashboard (mínimo 12 caracteres) |

Para cambiar la clave del equipo, se actualiza `DASHBOARD_CLAVE` y se ejecuta el flujo a mano (Actions › Actualizar datos de Sperant › Run workflow). Los navegadores que tenían la clave anterior la vuelven a pedir.

## Si deja de actualizarse

El dashboard muestra **"Sin actualizar hace N h"**. Revisa la pestaña **Actions**:

- **"Sperant rechazó el usuario o la contraseña"**: actualiza los secretos de Sperant.
- **"No se encontró el filtro…"**: Sperant cambió su pantalla y hay que ajustar `sincronizador/sperant_web.py`.
- **Ejecuciones programadas desactivadas**: GitHub las pausa si el repositorio pasa 60 días sin cambios. Se reactivan con **Enable workflow** en Actions.
