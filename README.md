# Boletín Diario — Vacantes y Oposiciones de Música Secundaria (590-016)

Automatización **100 % en la nube** (**GitHub Actions + Python + Gmail SMTP/IMAP + Gemini / GitHub Models**) que se ejecuta automáticamente todos los días a las **12:00h (hora de Madrid)** —aunque el ordenador esté apagado— y envía a `angel.avd15@gmail.com` un parte verificado con:

1. **Bandeja de Gmail (IMAP solo lectura)**: detecta avisos personales recientes de SIPRI, PADI o consejerías sin marcar los correos como leídos.
2. **Grupo 1 · Tus bolsas** (comprobación directa en vivo):
   - **Andalucía (SIPRI)**: novedades de portada + consulta directa de plazas de Música `00590016` cuando hay convocatoria abierta.
   - **Madrid (PADI / Interinos 26-27)**: aviso de estado y listas extraordinarias permanentemente abiertas.
   - **Ceuta (Bolsa en tiempo real + Ministerio)**: cuenta automáticamente cuántas personas figuran libres (`L`) por delante de tu puesto 17 (extraordinaria `2605`) sumando lista ordinaria y extraordinaria, y avisa si avanzas puestos.
   - **Castilla y León**: listas extraordinarias dinámicas 26/27 (PES Música).
   - **La Rioja**: ventana de llamamientos (`12:00–13:59`), inspección del PDF de destinos ofertados y estado de la extraordinaria 26/27.
   - **Asturias (Educastur)**: convocatoria semanal, relación de vacantes `0590-MUSICA` y lectura del PDF de oferta.
3. **Grupo 2 · Llamamientos urgentes y listas abiertas para externos**:
   - **Castilla-La Mancha**: oferta pública telemática (Enseñanzas Medias) con enlace al formulario.
   - **Región de Murcia**: procedimiento `141` (listas abiertas) y detección de nuevas resoluciones.
   - **Melilla**: portales de interinos y convocatorias extraordinarias del Ministerio.
   - **Aragón**: lectura automática de los PDF de *oferta extraordinaria* de Secundaria (abiertos a externos en PADDOC).
   - **Extremadura (Profex)**: detección en vivo de llamamientos urgentes con código `590 016`, control exacto del plazo límite y extracción del PDF de plaza.
4. **Nuevas bolsas extraordinarias (toda España)** y **Oposiciones de Música Secundaria 590-016 (toda España)**: seguimiento diario de plazos de inscripción abiertos, próximas convocatorias 2027 y requisitos (como lenguas cooficiales).

---

## Puesta en marcha en GitHub (3 minutos, gratis)

Como ya tienes las claves de `boletin-semana-santa-linares`, puedes reutilizar exactamente las mismas:

### 1. Crea un repositorio privado nuevo en GitHub
1. Entra en [github.com/new](https://github.com/new).
2. Nombre recomendado: `boletin-vacantes-musica`.
3. Visibilidad: **Private** (importante, así tus ajustes y estado de bolsa quedan privados).
4. **No** marques *Add a README* ni *.gitignore* (ya están creados aquí). Pulsa **Create repository**.

### 2. Sube el proyecto desde PowerShell
```powershell
cd "c:\Users\Ángel\OneDrive\Documentos\boletin-vacantes-musica"
git remote add origin https://github.com/AngelRescatero/boletin-vacantes-musica.git
git push -u origin main
```

### 3. Añade los 4 secretos en GitHub
En tu repositorio ve a **Settings → Secrets and variables → Actions → New repository secret** y añade los mismos 4 secretos que ya usas en el boletín cofrade:

| Nombre del secreto | Valor |
| :--- | :--- |
| `GEMINI_API_KEY` | Tu clave de Google AI Studio (opcional si prefieres solo GitHub Models) |
| `GMAIL_USER` | `angel.avd15@gmail.com` |
| `GMAIL_APP_PASSWORD` | Tu contraseña de aplicación de 16 letras de Gmail (sin espacios) |
| `EMAIL_TO` | `angel.avd15@gmail.com` |

> **Nota sobre la revisión del buzón Gmail**: usa la misma `GMAIL_APP_PASSWORD` por IMAP (`imap.gmail.com:993`) en modo **solo lectura** (`readonly=True` y `BODY.PEEK[]`), así que nunca altera ni marca como leídos tus correos. Asegúrate únicamente de tener **IMAP habilitado** en Gmail (*Configuración → Reenvío y correo POP/IMAP*).

### 4. Lanza la primera prueba ahora mismo
Ve a **Actions → Boletín Diario — Vacantes y Oposiciones Música (590-016) → Run workflow** y pulsa **Run workflow**. En menos de 1 minuto recibirás tu primer parte diario en `angel.avd15@gmail.com`.

A partir de entonces, GitHub Actions se encargará de enviártelo **todos los días a las 12:00h de Madrid**, adaptándose automáticamente al cambio de horario de verano/invierno.

## Personalización rápida
- Edita `sources.json` si cambias tu puesto en alguna bolsa (por ejemplo `ceuta_orden_extraordinaria` o `situacion_actual`), o si quieres añadir nuevos feeds RSS de sindicatos o comunidades.
- Para probar localmente sin enviar correo:
  ```powershell
  python boletin_musica.py --dry-run
  ```
  Generará `preview.html` en esta misma carpeta para revisarlo en el navegador.
