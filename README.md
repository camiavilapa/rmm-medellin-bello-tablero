# Tablero ENLAZA · Brigadas Integrales de Salud

Tablero de monitoreo en tiempo real del componente de Salud de ENLAZA (MedGlobal – HI – FHC).
Lee los registros del formulario Kobo **«ENLAZA · Brigadas de salud, Servicios e Intervenciones MedGlobal»** y se actualiza solo cada 10 minutos.

## Qué hay en esta carpeta

| Archivo | Para qué sirve |
|---|---|
| `app.py` | El tablero (no hace falta tocarlo) |
| `formulario.xlsx` | El mismo XLSForm cargado en Kobo. Da las etiquetas en español e inglés |
| `enlaza_logos.png` | Logos ENLAZA · HI · MedGlobal · FHC del encabezado |
| `requirements.txt` | Librerías que instala Streamlit |
| `.gitignore` | Evita subir a GitHub el token y archivos de datos |
| `.streamlit/config.toml` | Colores del tablero |
| `.streamlit/secrets.toml.example` | Modelo para guardar el token de Kobo en tu computador |

> Los archivos que empiezan con punto (`.gitignore`, `.streamlit`) pueden estar ocultos. En Windows: Explorador → Vista → Mostrar → Elementos ocultos. En Mac: `Cmd + Shift + .`

---

## Paso 1 · Probarlo en tu computador (modo demo)

1. Descomprime la carpeta, por ejemplo en `Documentos/enlaza_tablero`.
2. Abre una terminal en esa carpeta (Windows: clic derecho dentro de la carpeta → «Abrir en Terminal»).
3. Instala las librerías (una sola vez):
   ```
   pip install -r requirements.txt
   ```
4. Abre el tablero:
   ```
   streamlit run app.py
   ```
5. Se abre el navegador en `http://localhost:8501`. Verás un aviso amarillo **«Modo demo»**: son datos inventados para revisar el diseño. Para cerrar, vuelve a la terminal y pulsa `Ctrl + C`.

## Paso 2 · Conseguir los dos datos de Kobo

1. **Token:** en Kobo, clic en tu usuario (arriba a la derecha) → **Account Settings** → **Security** → **API Key** → Mostrar y copiar.
2. **UID del formulario:** abre el formulario en Kobo. En la dirección del navegador aparece algo como
   `https://kf.kobotoolbox.org/#/forms/aBcD1234EfGh5678/summary` → el UID es `aBcD1234EfGh5678`.
3. Revisa el servidor: si entras por `kf.kobotoolbox.org` no cambies nada; si entras por `eu.kobotoolbox.org`, usa ese.

**Prueba local con datos reales (opcional):** copia `.streamlit/secrets.toml.example`, renómbralo `secrets.toml` (en la misma carpeta `.streamlit`), pega el token y el UID, guarda y vuelve a ejecutar `streamlit run app.py`. El aviso de modo demo desaparece.
⚠️ El archivo `secrets.toml` **nunca** se sube a GitHub (el `.gitignore` ya lo impide).

## Paso 3 · Subir el código a GitHub

1. Entra a GitHub → botón **New** (repositorio nuevo).
2. Nombre: `enlaza-tablero-salud`. Puede ser **Private**. No marques ninguna casilla adicional. **Create repository**.
3. En la página del repositorio vacío: **uploading an existing file**.
4. Arrastra **todo el contenido** de la carpeta (no la carpeta misma): `app.py`, `formulario.xlsx`, `enlaza_logos.png`, `requirements.txt`, `README.md`, `.gitignore` y la carpeta `.streamlit`.
   - Si el navegador no deja arrastrar `.streamlit`, créala a mano: **Add file → Create new file**, escribe `.streamlit/config.toml` como nombre y pega el contenido de ese archivo.
   - Comprueba que **no** subiste `secrets.toml`.
5. **Commit changes**.

## Paso 4 · Publicarlo en Streamlit Community Cloud

1. Entra a [share.streamlit.io](https://share.streamlit.io) con tu cuenta (conectada a GitHub).
2. **Create app** → **Deploy a public app from GitHub**.
3. Repository: `tu-usuario/enlaza-tablero-salud` · Branch: `main` · Main file path: `app.py`.
4. App URL: elige un nombre corto, por ejemplo `enlaza-salud`.
5. Abre **Advanced settings → Secrets** y pega (con tus datos):
   ```
   KOBO_TOKEN = "tu_token"
   KOBO_ASSET_UID = "tu_uid"
   KOBO_SERVER = "https://kf.kobotoolbox.org"
   ```
6. **Deploy**. En 2–3 minutos el tablero queda en línea con datos reales.
   Si ya estaba publicado: App → **⋮ → Settings → Secrets**, pegas y guardas; se reinicia solo.

## Paso 5 · Compartirlo con cuidado

- El tablero **no muestra** nombres, documentos, teléfonos, fechas de nacimiento, observaciones clínicas ni el texto de las PQR: se eliminan apenas llegan los datos. La clave del paciente se convierte en un código cifrado.
- Aun así, para socios externos lo recomendable es dejarlo **privado**: Streamlit → App → **Settings → Sharing → Only specific people can view this app** y agregas los correos (equipo MedGlobal, HI).
- Si algún día necesitas una versión interna con más detalle, en `app.py` cambia `VERSION_PUBLICA = True` por `False` (solo con la app privada).

---

## Uso diario

- **Filtros** (barra lateral): municipio, sede y día de brigada.
- **🔄 Actualizar ahora**: trae los últimos envíos de Kobo sin esperar los 10 minutos.
- **📄 Descargar PDF**: abre la ventana de impresión → destino **Guardar como PDF** (activa «Gráficos de fondo» si los colores no salen).
- **Idioma**: español o inglés.
- **🔎 Control de calidad de datos**: muestra registros clínicos sin registro básico (documento o ficha mal digitados), pacientes registrados sin atención, duplicados y resultados reactivos sin notificar a SIVIGILA. Se corrigen editando el envío en Kobo.

## Cómo cuenta el tablero

- **Pacientes** = registros básicos únicos (por documento o ficha).
- **Atenciones (1.1.7)** = cada servicio prestado cuenta como una: triaje, consulta, cada especialidad, cada prueba de laboratorio, electrocardiograma, entrega de medicamentos, cada servicio de salud sexual y reproductiva, procedimientos de enfermería, POCUS, etc.
- **Remitidos (1.1.2)** = pacientes únicos con al menos una remisión.
- **Personas con discapacidad** = Grupo de Washington en mayores de 18 y pregunta de funcionalidad en menores.
- **Desagregación OneGMS** = mujeres ≥18, niñas <18, hombres ≥18, niños <18, y categoría poblacional principal.
- Las metas (27.458 personas, 50.672 atenciones, 4.377 remitidos, 1.922 PcD, 529 mujeres con SSR) están al inicio de `app.py`, en `METAS`, por si cambian.

## Cambiar el equipo para una nueva brigada

1. Abre `personal.csv` con Excel (o Google Sheets).
2. Agrega las filas de las personas de la nueva brigada. En la columna `municipio` escribe el código del municipio (por ejemplo `uribia`, `puerto_asis`). No borres las 4 filas finales con `todos` (Otro profesional, No se requirió intérprete, Otro intérprete, Otra persona).
3. Guarda como **CSV UTF-8** con el mismo nombre.
4. En Kobo: Formulario → **Configuración → Medios** → borra el `personal.csv` anterior y sube el nuevo → **Redeploy**.

`personal.csv` va **solo en Kobo**, nunca en GitHub: el tablero no muestra nombres del equipo.

## Si cambias el formulario en Kobo

Reemplaza `formulario.xlsx` en GitHub por la nueva versión (Add file → Upload files, mismo nombre). Si solo cambias etiquetas no hace falta: con datos reales el tablero lee las etiquetas directamente de Kobo.

## Problemas frecuentes

| Mensaje | Qué hacer |
|---|---|
| «Kobo respondió con un error (401)» | Token mal copiado. Vuelve a pegarlo en Secrets, sin espacios. |
| «… error (404)» | UID del formulario equivocado o servidor distinto (kf / eu). |
| Sigue en «Modo demo» en la nube | Los Secrets no se guardaron o los nombres no coinciden (`KOBO_TOKEN`, `KOBO_ASSET_UID`). |
| «No hay pacientes registrados» | Revisa los filtros, o aún no hay registros básicos en Kobo. |
| La app «se durmió» | Normal si nadie la abre en días: clic en **Yes, get this app back up**. |
