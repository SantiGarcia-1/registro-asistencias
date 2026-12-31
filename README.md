# Registro de Asistencia · Reuniones 2027

Aplicación web local y desplegable en **Vercel** para registrar asistencia a
reuniones. Los datos viven en **MongoDB Atlas** y el libro Excel `.xlsx` se
genera **en memoria** al pulsar “Descargar Excel”, con el mismo formato de
matriz de la primera versión.

- **Backend:** Python + FastAPI + PyMongo + openpyxl
- **Frontend:** un único `static/index.html` con CSS y JavaScript vanilla
- **Base de datos:** MongoDB Atlas, base `asistencias_2027`
- **Deploy:** Vercel Serverless Functions (`api/index.py` + `vercel.json`)

## Estructura

```
registro-asistencias/
├── main.py                       # API FastAPI y servidor del frontend
├── db.py                         # Conexión y operaciones con MongoDB (PyMongo)
├── excel_service.py              # Matriz Excel en memoria con openpyxl (estilos/fórmulas)
├── migrate_excel_to_mongo.py     # (Opcional) importa un .xlsx histórico a Mongo
├── api/
│   └── index.py                  # Adaptador para la Serverless Function de Vercel
├── static/
│   └── index.html                # Interfaz completa (HTML + CSS + JS)
├── vercel.json                   # Rewrites a /api/index e inclusión de static/
├── requirements.txt
├── .env.example                  # Plantilla de MONGODB_URI
├── .gitignore
└── README.md
```

## 1. Configurar MongoDB Atlas

1. Creá un clúster gratuito en <https://www.mongodb.com/atlas>.
2. En **Database Access**, creá un usuario con contraseña fuerte.
3. En **Network Access**, agregá la IP de tu máquina para desarrollo local.
   Para Vercel (las funciones usan IPs dinámicas) lo más simple es permitir
   `0.0.0.0/0`, siempre con usuario/contraseña seguros; alternativamente usá
   las IPs fijas / Vercel Secure Compute.
4. En **Database → Connect → Drivers**, copiá la cadena:

   ```
   mongodb+srv://<usuario>:<contrasena>@<cluster>.mongodb.net/?retryWrites=true&w=majority
   ```

5. Copiá la plantilla y completala:

   ```bash
   cp .env.example .env
   # editá .env y pegá tu MONGODB_URI
   ```

La base `asistencias_2027` y las colecciones `personas` y `asistencias` se
crean automáticamente, junto con sus índices, al arrancar la app.

## 2. Ejecutar en local

```bash
python3 -m venv venv
source venv/bin/activate          # Windows: venv\Scripts\activate
pip install -r requirements.txt

python main.py                    # o: uvicorn main:app --reload
```

Abrí <http://127.0.0.1:8000>.

> En Debian/Ubuntu, si `python3 -m venv` falla por `ensurepip`, instalá
> `sudo apt install python3.12-venv`.

## Cómo se usa

1. Elegí la fecha de la reunión (por defecto, hoy).
2. En **Agregar persona nueva**, escribí el nombre completo. La casilla
   **“Presente en [fecha]”** viene marcada por defecto.
3. Tocá una fila o su interruptor para marcar / quitar **Presente**; cada
   cambio hace un **upsert inmediato** en Mongo (no hay botón de guardar).
4. Usá el buscador para filtrar por nombre.
5. Con el ícono de papelera (o el botón **Eliminar**) podés borrar a alguien
   por error, con un diálogo de confirmación. También se borran sus
   asistencias.
6. El contador superior muestra presentes / total con una barra de progreso.
7. **Descargar Excel** genera `Registro_Asistencia_2027.xlsx` desde los datos
   de Mongo.

## API

Los endpoints mantienen los mismos paths de la versión original:

| Método   | Ruta                                  | Descripción |
|----------|----------------------------------------|-------------|
| `GET`    | `/`                                    | Frontend (`static/index.html`) |
| `GET`    | `/api/state?date=AAAA-MM-DD`           | Personas, presencia y totales de una fecha |
| `POST`   | `/api/people`                          | Agrega persona (`{name, date, present}`) |
| `POST`   | `/api/attendance`                      | Marca/desmarca (`{persona_id, date, present}`) |
| `DELETE` | `/api/people/{persona_id}?date=...`    | Elimina persona y sus asistencias |
| `GET`    | `/api/download`                        | Descarga el `.xlsx` generado en memoria |

El identificador de persona es el `_id` de Mongo (hex de 24 caracteres), que
el frontend usa como `id`.

### Modelo de datos

```js
// personas
{ _id: ObjectId, nombre: String, creada_en: Date }

// asistencias  (índice único fecha + persona_id)
{ _id: ObjectId, fecha: "AAAA-MM-DD", persona_id: String, presente: Boolean }
```

- Los nombres duplicados se rechazan de forma insensible a mayúsculas
  (índice único + comprobación previa).
- La asistencia se guarda con **upsert** por `(fecha, persona_id)`: marcar y
  desmarcar es inmediato e idempotente.

## Formato del Excel descargado

- Hoja `Asistencia`; `A1 = Nombres`, columnas de fechas `DD-MMM`
  (`05-Ene`, `12-Ene`, …) y última columna `Total`.
- `✔` en verde `#00B050`, centrado; celda vacía si no hubo presencia.
- `Total` con fórmula `=COUNTIF(B{fila}:{última_fecha}{fila},"✔")`.
- Encabezado con fondo `#1F4E78` y letra blanca negrita; primera columna en
  negrita; `freeze_panes = "B2"`; filas intercaladas con gris `#F2F2F2`.
- Las columnas de fecha se generan a partir de las fechas con registros en
  Mongo (orden cronológico).

## Migrar un Excel histórico (opcional)

Si venís de la versión que guardaba en
`data/Registro_Asistencia_2027.xlsx`, podés importarlo a Mongo:

```bash
# con el venv activado y MONGODB_URI en .env
python migrate_excel_to_mongo.py
python migrate_excel_to_mongo.py /ruta/al/Libro.xlsx
MIGRATE_YEAR=2027 python migrate_excel_to_mongo.py
```

El script es **idempotente**: reutiliza personas por nombre y hace upsert de
las marcas. Como los encabezados `DD-MMM` no incluyen año, se asume
`MIGRATE_YEAR` (2027 por defecto).

## Deploy en Vercel

1. Subí el repositorio a GitHub/GitLab y **Importalo** en Vercel.
   Vercel detecta la función Python en `api/index.py` e instala
   `requirements.txt`.
2. En **Vercel → Project → Settings → Environment Variables**, agregá
   `MONGODB_URI` (para los entornos Production y Preview).
3. `vercel.json` ya redirige todo el tráfico a `/api/index` y empaqueta
   `static/` y los módulos Python. No requiere configuración extra.
4. Deploy. La app queda en `https://<tu-proyecto>.vercel.app`.

Con la CLI de Vercel también podés:

```bash
npm i -g vercel
vercel          # preview
vercel --prod   # producción
```

> `.env`, `venv/` y los `.xlsx` locales están excluidos por `.gitignore` y
> `.vercelignore`: la cadena de Mongo nunca se sube en el paquete.

## Solución de problemas

- **En Vercel, `/` devuelve `{"detail":"Not Found"}`:** la app incluye un
  middleware que normaliza el path por si el runtime reenvía la función con
  el prefijo `/api/index`. Verificá que el **Root Directory** del proyecto en
  Vercel sea la raíz del repositorio (donde están `vercel.json`, `api/`,
  `main.py` y `static/`), que `static/index.html` esté incluido
  (`includeFiles` en `vercel.json`) y que el último commit esté desplegado.
  Para diagnosticar en vivo abrí `https://<tu-dominio>/api/debug`: reporta
  la ruta del archivo HTML, si existe, el `cwd`, la ruta vista por FastAPI y
  si `MONGODB_URI` está configurada. Si la función no arranca, la propia
  ruta `/` devuelve un JSON con el traceback del error de importación.
- **“Falta configurar MONGODB_URI” (503):** completá `.env` en local o la
  variable de entorno en Vercel y reiniciá / redesplegá.
- **Error de conexión / timeout a Mongo:** revisá la cadena, que el usuario y
  la contraseña sean correctos, y **Network Access** en Atlas (la IP actual
  o `0.0.0.0/0` para Vercel).
- **Duplicado (409):** ya existe una persona con ese nombre (se comparan
  mayúsculas/minúsculas).
- El Excel **no se escribe en disco**, por lo que no aplica el error de
  “archivo abierto en Excel”: la descarga se genera siempre al momento.
