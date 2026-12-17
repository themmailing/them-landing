# Landing de Them! (themsocialdata.com.ar)

Sitio estático de Them! Social Data, la consultora de Gissy. Se publica solo en Firebase Hosting
(proyecto `them-landing`) cada vez que se sube un cambio a `main` (GitHub Actions, `.github/workflows/publicar.yml`).
Gissy no programa: hablale en castellano rioplatense, simple, y mostrale capturas antes de publicar.

## Estructura
- `public/index.html` — la landing completa (HTML + CSS + JS en un solo archivo).
- `public/informes/*.html` + `*.pdf.bin` — informes cifrados (AES-GCM + PBKDF2-SHA256, 600.000 iteraciones). Contraseña: **themdata2026**.
- `public/scoring/index.html` — acceso de suscriptores al Scoring mensual con código personal (`THEM-XXXXXX`), validado por el Apps Script.
- `public/gracias*.html` — páginas de agradecimiento (la de suscripción es la página de retorno de Mercado Pago).
- `apps-script/` — copia del Apps Script que vive dentro de la Google Sheet "Them Mailing". **No se publica desde acá**: si lo cambiás, Gissy tiene que pegarlo en Extensiones → Apps Script y crear una nueva versión de la implementación (Implementar → Gestionar implementaciones → editar → Nueva versión).
- `tools/cifrar-informe.js` — cifra un informe nuevo. `tools/recifrar-informes.js` — cambia la contraseña de todos.

## No romper
- `THEM_WEBAPP` (en `public/index.html` y `public/scoring/index.html`) es la URL del Apps Script: encuesta, contacto y acceso al Scoring dependen de ella.
- El botón `#susc-btn` apunta al plan de Mercado Pago `preapproval_plan_id=bbb000195d8444888bb310823fd0d804`.
- No pegar nunca informes sin cifrar en `public/`. No guardar contraseñas, tokens ni datos de suscriptores en el repo.
- Meta Pixel (`fbq`, id 1412774383682129): mantener los eventos existentes.

## Marca
Paleta: azul `#2B4BFF`, violeta `#6A35F0`, magenta `#B321C8`, tinta `#14143A`; degradado `linear-gradient(120deg,#2B4BFF 0%,#6A35F0 55%,#B321C8 100%)`.
Tipografías: Nunito 900 (títulos), Barlow (texto). Claim: "Pulso. Inteligencia. Acción." Tono: claro, profesional, voseo.

## Cómo trabajar un cambio
1. Hacer el cambio en `public/`.
2. Probar localmente: `python3 -m http.server --directory public` + Playwright (captura en compu 1280px y celular 390px; sin errores de consola).
3. Mandarle las capturas a Gissy y esperar su OK.
4. Commit con mensaje en castellano y push a `main`. A los 1–2 minutos está publicado en https://themsocialdata.com.ar (y en https://them-landing.web.app).
5. Si falla la publicación, revisar la pestaña Actions del repo.

## Agregar un informe a "Últimos informes"
```
node tools/cifrar-informe.js --slug apellido-mes-anio --html informe.html --pdf informe.pdf [--pdf-celular informe_cel.pdf] \
  --titulo "Tipo · Figura" --meta "Tipo de informe · País · período"
```
Después agregar la tarjeta en la sección `#informes` de `public/index.html`, copiando el formato de las existentes.

## Scoring mensual para suscriptores
No pasa por este repo: Gissy sube el HTML/PDF a su Drive y lo envía desde la Sheet (menú Them! → Enviar Scoring del mes).
