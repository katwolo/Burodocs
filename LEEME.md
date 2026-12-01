# Gravadora EAS · Voz → Google Sheets

Graba con el móvil y la IA (Gemini) transcribe el audio y lo ordena en tu Google Sheets:

| Modo | Qué dictas | Dónde acaba |
|---|---|---|
| **Observació** | «Marc, grupo 2, dirige: muy buen liderazgo, pero la explicación demasiado larga» | Pestaña **Observacions**: una fila por alumno y capacidad clave (c2.4, c5.2…), tipo (fortaleza / a mejorar / incidencia), nivel 1-4 si lo dices y acción propuesta |
| **Memòria** | Al acabar la sesión: qué ha funcionado, qué mejorar, incidencias, Pla B | Pestaña **Memòries** (+ observaciones de alumnos si los nombras) |
| **Reunió** | Graba la reunión o tutoría entera, o dicta el resumen | Pestañas **Reunions** y **Acords** (cada acuerdo con responsable, plazo y estado) |

Todas las transcripciones completas quedan también en **Transcripcions**.

**Funciona sin cobertura**: la grabación se guarda en el móvil y se envía sola cuando vuelve la conexión.

---

## Instalación (una sola vez, ~15 min)

### 1. Clave de Gemini (gratuita)
1. Entra en <https://aistudio.google.com/apikey> con tu cuenta de Google.
2. **Create API key** → cópiala.

### 2. Google Sheets + Apps Script
1. Crea un Google Sheets nuevo (p. ej. «Observacions EAS 2026-27»).
2. Menú **Extensiones → Apps Script**.
3. Borra lo que haya y pega todo el contenido de [`Code.gs`](Code.gs). Guarda (💾).
4. ⚙️ **Configuración del proyecto** → abajo, **Propiedades del script** → *Añadir propiedad*:
   - `GEMINI_API_KEY` = tu clave
   - *(opcional)* `GEMINI_MODEL` = otro modelo (por defecto `gemini-3.5-flash`)
   - *(opcional)* `SAVE_AUDIO` = `true` para guardar también los audios en una carpeta de Drive
5. Vuelve al editor, selecciona la función **`setup`** → **Ejecutar**. Acepta los permisos.
   En el registro aparecerá el **TOKEN** → cópialo.
6. Ejecuta **`provaGemini`**: debe responder `OK`. (Si da error de modelo, cambia `GEMINI_MODEL`.)
7. **Implementar → Nueva implementación** → tipo **Aplicación web**:
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier usuario**
   - **Implementar** → copia la **URL** (`https://script.google.com/macros/s/…/exec`).

> «Cualquier usuario» es necesario para que el móvil pueda enviar sin iniciar sesión; lo protege el TOKEN (sin él, el script rechaza la petición).

### 3. Lista de alumnos (muy recomendable)
En la pestaña **Alumnes** pon nombre y apellidos, grupo (p. ej. `EAS1A`) y, si quieres, cómo los llamas («Marc G.»). Así la IA escribe bien los nombres. La pestaña **Capacitats** ya viene con c1.1–c7.3 de tu web; puedes editarla.

### 4. La app en el móvil (Android)
1. Abre en Chrome: `https://katwolo.github.io/Burodocs/` (GitHub Pages).
2. ⚙️ → pega la **URL** y el **TOKEN** → **Prova la connexió** → **Desa**.
3. Menú de Chrome (⋮) → **Añadir a pantalla de inicio**. Ya la tienes como app.

---

## Uso en pista
La primera vez se abre un **tutorial** de 1 minuto (se puede saltar y volver a ver con el botón **?**).

1. Elige modo, escribe la sesión y el grupo (se recuerdan).
2. Abre el **Guió per parlar**: te dice qué decir y en qué orden en cada modo. Toca cada paso cuando lo hayas dicho; en Observació, «Següent alumne» lo reinicia para el siguiente. Incluye la chuleta de capacidades clave (c1.1–c7.3).
   Con **Edita** puedes cambiar los puntos, reordenarlos, marcarlos como opcionales, añadir los tuyos (p. ej. «Seguretat») y restaurar el original. Cada modo tiene su guion y se guarda en el móvil. La IA recibe tu guion: lo que digas de un punto propio va a la columna **Altres punts del guió** (requiere la versión nueva de `Code.gs`).
   Con **Plantilles** guardas el guion actual con un nombre (p. ej. «Esports d'equip», «Lleure») y lo recuperas cuando quieras; también puedes reanombrar, duplicar, borrar y actualizar una plantilla con los cambios. Se sincronizan con la pestaña **Plantilles** del Sheet, así que las tienes en cualquier móvil.
3. Botón rojo → hablas → botón otra vez para parar. La pantalla no se apaga mientras grabas.
4. Si hay conexión, se procesa sola (~10-30 s). Si no, queda **Pendent** y se envía después.

**Consejos para dictar**: di el nombre del alumno al principio de cada comentario; si quieres un nivel, dilo explícitamente («nivel 3»); puedes mezclar catalán y castellano.

## Coste y privacidad
- Gemini tiene un nivel gratuito suficiente para un uso docente normal. Con el nivel gratuito Google puede usar los datos para mejorar sus productos; si te preocupa (datos de alumnos), activa la facturación en AI Studio (pasa al nivel de pago, céntimos al mes) o evita apellidos.
- El audio va del móvil a *tu* Apps Script y de allí a Gemini. Nada pasa por servidores de terceros.

## Actualizar el script
Si cambias `Code.gs`: **Implementar → Gestionar implementaciones → ✏️ → Versión: nueva** (así se mantiene la misma URL).
