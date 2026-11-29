# 🏀 Sistema de Gestión Deportiva – CEB Puerto Montt

Sistema de gestión para un club de básquetbol. Usa **Google Sheets** como base de datos y **Google Apps Script** como servidor.

## Módulos

- **Panel general:** pagos del mes, jugadores activos, próximos partidos, cumpleaños y asistencia
- **Jugadores:** ficha completa con foto redonda y validación de RUT
- **Asistencias:** registro por entrenamiento o partido, con resumen mensual
- **Pagos:** cuadro anual con ✓ pagado, ✗ pendiente y L liberado; se exporta a Excel y PDF
- **Partidos próximos:** calendario y resultados
- **Cumpleaños próximos**
- **Nóminas:** confirmación de jugadores y exportación a PDF en el formato oficial del club
- **Configuración:** nombre del club, logo y categorías

## Archivos

| Archivo | Para qué sirve |
|---|---|
| `Code.gs` | Servidor (Apps Script): crea las hojas, guarda los datos y genera los PDF y Excel |
| `Index.html` | Pantalla del sistema (va en Apps Script con el nombre `Index`) |
| `hostinger/index.html` | Página para tu dominio en Hostinger, que muestra el sistema de Google |

## Instalación rápida

1. Crea una planilla nueva en Google Sheets.
2. Entra a **Extensiones → Apps Script**.
3. Pega `Code.gs` en el archivo `Código.gs`.
4. Crea un archivo **HTML** llamado `Index` y pega ahí `Index.html`.
5. Ejecuta la función `autorizar` y acepta los permisos.
6. Ve a **Implementar → Nueva implementación → Aplicación web**.
7. Copia el enlace que termina en `/exec`.

### Publicar en Hostinger

1. En `hostinger/index.html`, reemplaza `PEGA_AQUI_TU_URL` por tu enlace `/exec`. Aparece en 2 lugares.
2. Sube el archivo a `public_html`.
3. En NIC Chile, apunta los DNS de tu dominio a los de Hostinger.

> 🔒 El sistema guarda datos de menores (RUT, fechas de nacimiento, fotos). Comparte el enlace solo con los entrenadores.
