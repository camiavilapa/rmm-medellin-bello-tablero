# Informe final · Brigadas de Salud Remedios, Bello y Medellín (30 nov – 4 dic 2026)

Esta versión del tablero **ya no lee Kobo**: muestra la base final de la semana, guardada en `datos_finales.csv.gz`.
Une la brigada ENLAZA de Remedios (30 nov, 1 y 2 dic) con la brigada RMM de Bello (3 dic) y Medellín (4 dic).
Mientras ese archivo esté en el repositorio, el tablero funciona en **modo informe final** y no usa los Secrets.

| Archivo nuevo o cambiado | Para qué sirve |
|---|---|
| `app.py` | Tablero con el modo «informe final» |
| `datos_finales.csv.gz` | Base unificada **sin datos personales**: sin nombres, documentos, teléfonos, fechas de nacimiento ni textos libres. La clave del paciente está cifrada y el equipo aparece con códigos (p01, p02…) |
| `formulario.xlsx` | Formulario RMM Medellín y Bello (con Pasaporte de Salud) |
| `formulario_enlaza.xlsx` | Formulario ENLAZA de Remedios |

**Ajuste aplicado a la base:** 9 atenciones de psicología del 3 de diciembre en Bello se habían digitado por error en el formulario de ENLAZA; en el tablero se asignaron a Bello.
**Errores de digitación del documento:** 58 registros clínicos cuyo documento difería en 1 o 2 dígitos de una admisión del mismo municipio se vincularon a esa admisión (lista en `Correcciones_documentos_brigadas_semana.xlsx`, que **no** se sube a GitHub porque tiene documentos).

### Actualizar el tablero en el mismo enlace

1. **Primero deja el repositorio privado** (GitHub → Settings → Danger Zone → Change visibility → Make private). Aunque la base no tiene datos personales, son registros de salud individuales.
2. En el repositorio: **Add file → Upload files** y arrastra `app.py`, `datos_finales.csv.gz`, `formulario.xlsx` y `formulario_enlaza.xlsx`. **Commit changes**.
3. En Streamlit la app se actualiza sola en 1–2 minutos (si no, **⋮ → Reboot app**). No hay que cambiar los Secrets.
4. Para volver al modo en vivo con Kobo, basta con borrar `datos_finales.csv.gz` del repositorio.

---

# Tablero RMM MedGlobal · Brigada de Salud Medellín y Bello 2026

Tablero de monitoreo en tiempo real de la brigada de salud de MedGlobal en **Bello (Nueva Jerusalén, 3 de diciembre)** y **Medellín (Villatina, 4 de diciembre)**.
Lee los registros del formulario Kobo **«RMM MedGlobal · Brigada de Salud Medellín y Bello 2026»** (`rmm_medellin_bello_2026`) y se actualiza solo cada 10 minutos.
Usa el mismo modelo del tablero ENLAZA de Remedios.

## Qué hay en esta carpeta

| Archivo | Para qué sirve |
|---|---|
| `app.py` | El tablero (no hace falta tocarlo) |
| `formulario.xlsx` | El mismo XLSForm cargado en Kobo. Da las etiquetas en español e inglés |
| `medglobal_logo.png` | Logo de MedGlobal del encabezado |
| `requirements.txt` | Librerías que instala Streamlit |
| `.gitignore` | Evita subir a GitHub el token y archivos de datos |
| `.streamlit/config.toml` | Colores del tablero |
| `.streamlit/secrets.toml.example` | Modelo para guardar el token de Kobo en tu computador |

> Los archivos que empiezan con punto (`.gitignore`, `.streamlit`) pueden estar ocultos. En Windows: Explorador → Vista → Mostrar → Elementos ocultos. En Mac: `Cmd + Shift + .`

---

## Paso 1 · Probarlo en tu computador (modo demo)

1. Descomprime la carpeta, por ejemplo en `Documentos/rmm_tablero`.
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

1. **Token:** es el mismo de ENLAZA. En Kobo: clic en tu usuario (arriba a la derecha) → **Account Settings** → **Security** → **API Key** → Mostrar y copiar.
2. **UID del formulario de Medellín:** abre el proyecto **de Medellín y Bello** en Kobo (no el de Remedios ni el de Cúcuta). En la dirección del navegador aparece algo como
   `https://kf.kobotoolbox.org/#/forms/aBcD1234EfGh5678/summary` → el UID es `aBcD1234EfGh5678`.
3. Revisa el servidor: si entras por `kf.kobotoolbox.org` no cambies nada; si entras por `eu.kobotoolbox.org`, usa ese.

**Prueba local con datos reales (opcional):** copia `.streamlit/secrets.toml.example`, renómbralo `secrets.toml` (en la misma carpeta `.streamlit`), pega el token y el UID, guarda y vuelve a ejecutar `streamlit run app.py`. El aviso de modo demo desaparece.
⚠️ El archivo `secrets.toml` **nunca** se sube a GitHub (el `.gitignore` ya lo impide).

## Paso 3 · Subir el código a GitHub

1. Entra a GitHub → botón **New** (repositorio nuevo).
2. Nombre: `rmm-medellin-bello-tablero`. Puede ser **Private**. No marques ninguna casilla adicional. **Create repository**.
3. En la página del repositorio vacío: **uploading an existing file**.
4. Arrastra **todo el contenido** de la carpeta (no la carpeta misma): `app.py`, `formulario.xlsx`, `medglobal_logo.png`, `requirements.txt`, `README.md`, `.gitignore` y la carpeta `.streamlit`.
   - Si el navegador no deja arrastrar `.streamlit`, créala a mano: **Add file → Create new file**, escribe `.streamlit/config.toml` como nombre y pega el contenido de ese archivo.
   - Comprueba que **no** subiste `secrets.toml`.
5. **Commit changes**.

## Paso 4 · Publicarlo en Streamlit Community Cloud

1. Entra a [share.streamlit.io](https://share.streamlit.io) con tu cuenta (conectada a GitHub).
2. **Create app** → **Deploy a public app from GitHub**.
3. Repository: `tu-usuario/rmm-medellin-bello-tablero` · Branch: `main` · Main file path: `app.py`.
4. App URL: elige un nombre corto, por ejemplo `rmm-medellin`.
5. Abre **Advanced settings → Secrets** y pega (con tus datos):
   ```
   KOBO_TOKEN = "tu_token"
   KOBO_ASSET_UID = "uid_del_formulario_de_medellin"
   KOBO_SERVER = "https://kf.kobotoolbox.org"
   ```
6. **Deploy**. En 2–3 minutos el tablero queda en línea con datos reales.

> Es una app **distinta** de la de ENLAZA: no cambies los Secrets de la app de Remedios.

## Paso 5 · Compartirlo con cuidado

- El tablero **no muestra** nombres, documentos, teléfonos, fechas de nacimiento, observaciones clínicas ni el texto de las PQR: se eliminan apenas llegan los datos. La clave del paciente se convierte en un código cifrado. Tampoco muestra nombres del equipo, aunque la lista de personal ahora vaya dentro del formulario.
- Para socios externos lo recomendable es dejarlo **privado**: Streamlit → App → **Settings → Sharing → Only specific people can view this app** y agregas los correos.
- Si algún día necesitas una versión interna con más detalle, en `app.py` cambia `VERSION_PUBLICA = True` por `False` (solo con la app privada).

---

## Uso diario

- **Filtros** (barra lateral): municipio (Bello / Medellín), sede y día de brigada.
- **🔄 Actualizar ahora**: trae los últimos envíos de Kobo sin esperar los 10 minutos.
- **📄 Descargar PDF**: abre la ventana de impresión → destino **Guardar como PDF** (activa «Gráficos de fondo» si los colores no salen).
- **Idioma**: español o inglés.
- **🔎 Control de calidad de datos**: muestra registros clínicos sin registro básico (documento o ficha mal digitados), pacientes registrados sin atención, duplicados y resultados reactivos sin notificar a SIVIGILA. Se corrigen editando el envío en Kobo.

## Cómo cuenta el tablero

- **Pacientes** = registros básicos únicos (por documento o ficha).
- **Atenciones** = cada servicio prestado cuenta como una: triaje, consulta, cada especialidad, cada prueba de laboratorio, electrocardiograma, entrega de medicamentos, cada servicio de salud sexual y reproductiva, procedimientos de enfermería, POCUS, etc.
- **Remitidos** = pacientes únicos con al menos una remisión.
- **Personas con discapacidad** = Grupo de Washington en mayores de 18 y pregunta de funcionalidad en menores.
- **Desagregación por sexo y edad** = mujeres ≥18, niñas <18, hombres ≥18, niños <18, y categoría poblacional principal.

## Metas (opcional)

La brigada no tiene metas cargadas, así que la sección «Avance frente a metas» no aparece. Si quieres mostrarla, al inicio de `app.py` llena `METAS`, por ejemplo:
```
METAS = {"personas": 600, "atenciones": 1500, "remitidos": 60, "pcd": 30, "ssr": 80}
```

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
