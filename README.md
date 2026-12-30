# DocMaster – All-in-One Document Reader

Lector de Word, Excel, PowerPoint, PDF y TXT con modo claro/oscuro, historial de archivos abiertos,
buscador de palabras y pestaña «Acerca de».

Desarrollador y propietario: **RonnDu Corp**

## Cómo compilar el APK sin instalar nada

1. En github.com crea un repositorio nuevo (puede ser privado).
2. Sube TODO el contenido de esta carpeta al repositorio (Add file → Upload files).
   - Debe quedar `.github/workflows/build-apk.yml`. Si tu navegador no sube carpetas ocultas,
     crea el archivo a mano: Add file → Create new file, escribe `.github/workflows/build-apk.yml` como nombre y pega su contenido.
3. Abre la pestaña **Actions**. La compilación arranca con cada cambio, o con **Compilar APK → Run workflow** (5-8 min).
4. Descarga el artefacto **DocMaster-APK** (un .zip con `DocMaster-vX.Y.Z.apk`) e instálalo en el teléfono.

## Lectura (versión 1.3.0)

- Pantalla de lectura sin franjas: una barra fina arriba que se oculta al desplazarse. Toca el centro para ver u ocultar los menús.
- Página actual siempre visible («10 / 150») y barra para saltar a cualquier página.
- Toca el borde derecho/izquierdo para pasar de página (se puede desactivar en «Aa»).
- Modo «Lectura» en PDF: el texto se reacomoda a la pantalla y se puede agrandar. «Original» muestra las páginas tal cual.
- Desliza a la izquierda para avanzar de página y a la derecha para retroceder (se puede desactivar en «Aa»).
- Menú ☰ con el índice: marcadores del PDF, títulos de Word, diapositivas u hojas de Excel, y una cuadrícula de páginas para saltar rápido.
- Memoria: cada archivo recuerda su página/posición, también al cambiar de pestaña o cerrar la app.
- Si cerraste la app mientras leías, al abrirla vuelve al mismo documento y página. Si sales con la flecha ←, vuelve al inicio.

## Abrir desde otras apps

DocMaster aparece en «Abrir con» al tocar un .docx, .xlsx, .xls, .pptx, .pdf, .txt o .csv desde el gestor de archivos,
WhatsApp, Gmail, etc. Para que el teléfono lo use siempre, elige «Siempre» en ese diálogo.

## Cómo comprobar que usas el workflow nuevo

En Actions, el artefacto debe llamarse **DocMaster-APK** y el log debe incluir la línea
`[docmaster] Icono de DocMaster aplicado`. Si el artefacto se llama `Lector-APK`, el repositorio conserva el workflow
antiguo (la carpeta oculta `.github` no se subió). El icono se aplica igualmente gracias a `scripts/apply-android.mjs`,
pero conviene reemplazar `.github/workflows/build-apk.yml` con el del zip.

## Actualizar sin desinstalar

Android solo instala una actualización encima si (1) el APK está firmado con la MISMA clave y (2) su código de versión es mayor.
- La firma sale siempre de `resources/debug.keystore` (no lo borres ni lo cambies). Su huella SHA-256 es:
  `8C:C5:F6:DB:72:C7:D0:BC:47:4D:14:AF:44:AA:FA:F8:48:12:E9:4E:A0:0C:AE:35:38:AB:99:43:FE:71:29:4B`
  En Actions, el paso «Firma del APK» imprime la huella real: debe coincidir con esa en cada compilación.
- El código de versión se calcula con la hora de la compilación, así que siempre sube, aunque cambies de repositorio.
- Los APK instalados con versiones anteriores a la 1.4.0 pudieron firmarse con otra clave: instala la 1.4.0 una sola vez
  desinstalando la anterior; desde entonces todas las actualizaciones se instalan encima.

## Versiones

- La versión visible (Acerca de) sale de `"version"` en `package.json`. En cada actualización súbela
  (1.0.0 → 1.0.1 → 1.1.0…).
- El número de compilación (`versionCode` de Android) sube solo con cada ejecución de GitHub Actions, así que
  Android siempre acepta instalar la nueva compilación encima de la anterior.
- Todas las compilaciones se firman con la misma clave (`resources/debug.keystore`), así que cada APK nuevo
  se instala encima del anterior sin perder datos ni historial.

## Notas

- El APK es de depuración: sirve para instalar y usar, no para publicar en Google Play.
- El logo original está en `resources/logo-original.jpg`; los iconos de Android ya están generados en `resources/android/res`.
