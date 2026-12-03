# Despliegue (Opción 2): Frontend en Vercel + Backend en la nube

## 1) Preparar el backend (Python)
- Archivos clave en la raíz: `novedades_app.py`, `rol_store.py`, `requirements.txt`, y los `.py` que importa (generadores, etc.), además del archivo Excel `ROL GUARDIAS SLC.xlsx` y las carpetas `DATOS/`, `DOCUMENTOS/` según uses.
- `requirements.txt` ya incluido.
- El servidor ahora lee `HOST` y `PORT` de variables de entorno (por defecto `127.0.0.1:8765`).

### Desplegar en Railway (ejemplo)
1. Crea un proyecto en Railway y conecta este repositorio/carpeta.
2. Configura variables:
   - `HOST=0.0.0.0`
   - `PORT` lo asigna Railway automáticamente (el código usa `os.environ.get("PORT")`).
   - `PARTE_FUERZA_ADMIN_KEY=tu_clave_segura`
3. Comando de inicio (Start Command): `python3 novedades_app.py --no-browser`
4. Asegúrate de que el archivo `ROL GUARDIAS SLC.xlsx` y carpetas necesarias estén en el repo o montados como volumen (Railway tiene almacenamiento efímero; para producción seria mejor usar una DB, pero para empezar puedes subirlos).
5. Obtén la URL pública, ej: `https://tu-app.up.railway.app`

> Nota: guardar el Excel y JSON en disco efímero significa que al redeploy se pierden cambios. Para uso serio conviene migrar a base de datos, pero para pruebas puede servir.

## 2) Desplegar el frontend (Vercel)
1. Entra a `parte-fuerza-web/` y sube esa carpeta a un repo (o usa Vercel CLI).
2. En Vercel, importa el proyecto (framework Vite).
3. Configura variable de entorno:
   - `VITE_API_BASE_URL=https://tu-app.up.railway.app`
4. Build command: `npm run build` (default), Output: `dist` (default Vite).
5. Deploy.

## 3) Probar
- Abre la URL de Vercel en el celular.
- Verifica que cargue `/api/parte-fuerza-mobile` desde tu backend desplegado.
- El botón “Llegó” usará `POST /api/parte-fuerza/llegada` con `X-Admin-Key`.

## 4) CORS
El backend ya envía cabeceras CORS (`Access-Control-Allow-Origin: *`). Si quieres restringir, edita `_cors()` en `novedades_app.py`.
