# Descarga Historica de Series Financieras

Aplicacion web estatica para buscar una empresa o ticker, descargar precios historicos y generar un archivo Excel con:

- `FECHA`
- `PRECIO`
- `YT`, calculado como retorno logaritmico: `LN(PRECIO_t / PRECIO_t-1)`

## Uso

Abre `index.html` en el navegador o publica estos archivos en GitHub Pages. La app usa Stooq CSV desde el navegador, con respaldo CORS mediante AllOrigins cuando el navegador bloquea la descarga directa, y SheetJS desde CDN para crear el archivo `.xlsx`.

Stooq puede pedir una API key para descargar historicos. Para obtenerla:

1. Abre `https://stooq.com/q/d/?s=aapl.us&get_apikey`.
2. Resuelve el captcha.
3. Copia la clave o la URL de descarga que contiene `apikey=...`.
4. Pega la clave en el campo `API key de Stooq` dentro de la app.

Para acciones de EE. UU. usa tickers con sufijo `.US`, por ejemplo `AAPL.US`, `MSFT.US` o `TSLA.US`. Si escribes `AAPL`, la app lo convierte automaticamente a `AAPL.US`.

## Publicar en GitHub Pages

1. Sube `index.html`, `styles.css`, `app.js` y `README.md` a tu repositorio.
2. En GitHub, entra a `Settings` > `Pages`.
3. En `Build and deployment`, selecciona `Deploy from a branch`.
4. Elige la rama principal y la carpeta `/root`.
5. Guarda los cambios y abre la URL que GitHub Pages genere.

## Fuentes

Yahoo Finance y varios sitios financieros bloquean solicitudes directas desde GitHub Pages por CORS. Esta version usa Stooq porque es mas compatible con paginas estaticas.

Los rangos intradia (`8h`, `1h`, `30m`, `15m`) necesitan una API con servidor/proxy. GitHub Pages solo aloja archivos estaticos, por eso esta version descarga datos diarios.
