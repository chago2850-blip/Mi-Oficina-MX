# Mi Oficina MX para Android

App de Android (Android 8 o más reciente) con las cuatro aplicaciones de la suite. Es un WebView
(`java/mx/mioficina/app/MainActivity.java`) que muestra las mismas pantallas que la versión de
escritorio desde los assets del APK. `web/shim.js` da el mismo puente `window.oficina` que Electron,
con los diálogos de Android: Abrir y Guardar (selector de documentos del sistema, también Drive),
Imprimir y Guardar como PDF (servicio de impresión de Android) y "Abrir con…" desde otras apps.
El corrector en español (nspell + diccionario es-MX) corre dentro de la página.

Compilar (sin Gradle ni Android Studio):

    export MIOFICINA_KEYSTORE_PASS=...      # contraseña de la llave de firma
    python3 scripts/build-android.py        # → dist/Mi-Oficina-MX-<versión>-Android.apk

Necesita Node (para las pantallas) y el Android SDK (`ANDROID_HOME`, build-tools 34/35, platform 35,
JDK 17+) o Docker, en cuyo caso usa la imagen `cimg/android`.

La llave de firma `android/mioficina-release.jks` (alias `mioficina`) no se guarda en el repositorio.
Las actualizaciones solo se instalan encima de la app ya instalada si se firman con la misma llave.

Lo que no hay en Android: modo de presentador en una segunda pantalla, abrir archivos cifrados con
contraseña, traducción en línea y las funciones de PapelPDF que usan qpdf o LibreOffice.
