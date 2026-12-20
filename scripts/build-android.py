"""Compila el APK de Mi Oficina MX para Android SIN Gradle.

La app es un WebView (android/java/.../MainActivity.java) que sirve las mismas pantallas de escritorio
(apps/) desde los assets del APK; android/web/shim.js da el mismo puente window.oficina que Electron,
con los diálogos de Android para abrir, guardar, imprimir y compartir.

Pasos:
  1. Prepara los assets (necesita Node): node scripts/build-ui.mjs, el corrector (nspell + diccionario
     es-MX) empaquetado con esbuild, pdf.js y pdf-lib.
  2. Empaqueta con las herramientas del Android SDK (aapt2, javac, d8, zipalign, apksigner).
     Si no hay ANDROID_HOME pero sí Docker, este paso corre dentro de la imagen cimg/android.

Firma: android/mioficina-release.jks (alias mioficina). NO se guarda en el repositorio (es público):
guárdala aparte. Contraseña en la variable MIOFICINA_KEYSTORE_PASS. Si el archivo no existe se crea
uno nuevo; las actualizaciones de Android solo se instalan encima si se firman con la MISMA llave.

Uso:   python3 scripts/build-android.py
Salida: dist/Mi-Oficina-MX-<versión>-Android.apk
"""
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile

RAIZ = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
AND = os.path.join(RAIZ, 'android')
TRABAJO = os.path.join(RAIZ, 'dist', 'android-build')
PAQUETE = 'mx.mioficina.app'
MIN_SDK, TARGET_SDK = 26, 35
IMAGEN = 'cimg/android:2024.10.1'
KEYSTORE = os.environ.get('MIOFICINA_KEYSTORE', os.path.join(AND, 'mioficina-release.jks'))
ALIAS = 'mioficina'


def run(*cmd, **kw):
    vis = ['***' if i and str(cmd[i - 1]) in ('-storepass', '-keypass') else str(c) for i, c in enumerate(cmd)]
    print('  $', ' '.join(vis)[:160])
    subprocess.check_call([str(c) for c in cmd], **kw)


def version_app():
    with open(os.path.join(RAIZ, 'package.json'), encoding='utf-8') as fh:
        v = json.load(fh)['version']
    a, b, c = (int(x) for x in v.split('.'))
    return v, a * 10000 + b * 100 + c


def preparar_assets():
    www = os.path.join(TRABAJO, 'assets', 'www')
    shutil.rmtree(os.path.join(TRABAJO, 'assets'), ignore_errors=True)
    print('• Pantallas de la suite')
    run('node', os.path.join(RAIZ, 'scripts', 'build-ui.mjs'), cwd=RAIZ)
    shutil.copytree(os.path.join(RAIZ, 'apps'), os.path.join(www, 'apps'),
                    ignore=shutil.ignore_patterns('src', '*.map', '.DS_Store', 'package.json'))
    nm = os.path.join(www, 'node_modules')
    for rel in ('pdf-lib/dist/pdf-lib.min.js', 'pdfjs-dist/build/pdf.mjs', 'pdfjs-dist/build/pdf.worker.mjs'):
        os.makedirs(os.path.dirname(os.path.join(nm, rel)), exist_ok=True)
        shutil.copy(os.path.join(RAIZ, 'node_modules', rel), os.path.join(nm, rel))
    for rel in ('pdfjs-dist/cmaps', 'pdfjs-dist/standard_fonts'):
        shutil.copytree(os.path.join(RAIZ, 'node_modules', rel), os.path.join(nm, rel))
    # motor de OCR de PapelPDF (Tesseract), sin conexión
    if not os.path.isdir(os.path.join(RAIZ, 'vendor', 'ocr')):
        run('node', os.path.join(RAIZ, 'scripts', 'prepare-ocr.mjs'), cwd=RAIZ)
    shutil.copytree(os.path.join(RAIZ, 'vendor', 'ocr'), os.path.join(www, 'vendor', 'ocr'))

    print('• Puente de Android y corrector ortográfico')
    andw = os.path.join(www, 'android')
    os.makedirs(os.path.join(andw, 'dict'))
    shutil.copy(os.path.join(AND, 'web', 'shim.js'), andw)
    for f in ('index.aff', 'index.dic'):
        shutil.copy(os.path.join(RAIZ, 'node_modules', 'dictionary-es-mx', f), os.path.join(andw, 'dict', f))
    run(os.path.join(RAIZ, 'node_modules', '.bin', 'esbuild'), os.path.join(AND, 'web', 'ortografia-entry.js'),
        '--bundle', '--format=iife', '--platform=browser', '--minify', '--define:__dirname="/"',
        f'--alias:node:fs={os.path.join(AND, "web", "fs.js")}', f'--alias:node:path={os.path.join(AND, "web", "path.js")}',
        f'--outfile={os.path.join(andw, "ortografia.js")}', cwd=RAIZ)

    # cada pantalla carga primero el puente (antes que su bundle)
    for html in glob.glob(os.path.join(www, 'apps', '*', 'index.html')):
        with open(html, encoding='utf-8') as fh:
            txt = fh.read()
        extra = '<script src="/android/shim.js"></script>'
        if '/launcher/' not in html.replace(os.sep, '/'):
            extra += '<script src="/android/ortografia.js"></script>'
        txt = re.sub(r'(<head[^>]*>)', lambda m: m.group(1) + '\n  ' + extra, txt, count=1)
        with open(html, 'w', encoding='utf-8') as fh:
            fh.write(txt)


def empaquetar(version, codigo):
    sdk = os.environ['ANDROID_HOME']
    bt = sorted(glob.glob(os.path.join(sdk, 'build-tools', '35.*')) + glob.glob(os.path.join(sdk, 'build-tools', '34.*')))[-1]
    android_jar = os.path.join(sdk, 'platforms', f'android-{TARGET_SDK}', 'android.jar')
    for d in ('gen', 'classes', 'dex'):
        shutil.rmtree(os.path.join(TRABAJO, d), ignore_errors=True)

    print('• Recursos y manifiesto')
    manifest = os.path.join(TRABAJO, 'AndroidManifest.xml')
    with open(os.path.join(AND, 'AndroidManifest.xml'), encoding='utf-8') as fh:
        txt = fh.read()
    txt = txt.replace('<manifest xmlns:android="http://schemas.android.com/apk/res/android">',
                      f'<manifest xmlns:android="http://schemas.android.com/apk/res/android" package="{PAQUETE}">', 1)
    with open(manifest, 'w', encoding='utf-8') as fh:
        fh.write(txt)
    res_zip = os.path.join(TRABAJO, 'res.zip')
    run(os.path.join(bt, 'aapt2'), 'compile', '--dir', os.path.join(AND, 'res'), '-o', res_zip)
    gen = os.path.join(TRABAJO, 'gen')
    base = os.path.join(TRABAJO, 'base.apk')
    run(os.path.join(bt, 'aapt2'), 'link', '-o', base, '-I', android_jar, '--manifest', manifest,
        '--min-sdk-version', MIN_SDK, '--target-sdk-version', TARGET_SDK,
        '--version-code', codigo, '--version-name', version,
        '-A', os.path.join(TRABAJO, 'assets'), '-0', 'wasm', '-0', 'traineddata', '--java', gen, '--auto-add-overlay', res_zip)

    print('• Código Java')
    clases = os.path.join(TRABAJO, 'classes')
    os.makedirs(clases)
    fuentes = glob.glob(os.path.join(AND, 'java', '**', '*.java'), recursive=True) + \
        glob.glob(os.path.join(gen, '**', '*.java'), recursive=True)
    run('javac', '-nowarn', '-encoding', 'UTF-8', '--release', '17', '-cp', android_jar, '-d', clases, *fuentes)
    dex = os.path.join(TRABAJO, 'dex')
    os.makedirs(dex)
    run(os.path.join(bt, 'd8'), '--release', '--min-api', MIN_SDK, '--lib', android_jar, '--output', dex,
        *glob.glob(os.path.join(clases, '**', '*.class'), recursive=True))

    print('• Empaquetando y firmando')
    sin_firmar = os.path.join(TRABAJO, 'sin-firmar.apk')
    shutil.copy(base, sin_firmar)
    with zipfile.ZipFile(sin_firmar, 'a', zipfile.ZIP_DEFLATED) as z:
        z.write(os.path.join(dex, 'classes.dex'), 'classes.dex')
    alineado = os.path.join(TRABAJO, 'alineado.apk')
    run(os.path.join(bt, 'zipalign'), '-p', '-f', '4', sin_firmar, alineado)
    clave = os.environ.get('MIOFICINA_KEYSTORE_PASS')
    if not clave:
        sys.exit('Falta MIOFICINA_KEYSTORE_PASS (contraseña de la llave de firma).')
    if not os.path.exists(KEYSTORE):
        print('  (no hay llave de firma: se crea una nueva en', KEYSTORE + ')')
        run('keytool', '-genkeypair', '-keystore', KEYSTORE, '-alias', ALIAS, '-keyalg', 'RSA', '-keysize', '4096',
            '-validity', '10950', '-storepass', clave, '-keypass', clave,
            '-dname', 'CN=Mi Oficina MX, O=Mi Oficina MX, C=MX')
    final = os.path.join(RAIZ, 'dist', f'Mi-Oficina-MX-{version}-Android.apk')
    run(os.path.join(bt, 'apksigner'), 'sign', '--ks', KEYSTORE, '--ks-key-alias', ALIAS,
        '--ks-pass', 'env:MIOFICINA_KEYSTORE_PASS', '--key-pass', 'env:MIOFICINA_KEYSTORE_PASS', '--out', final, alineado)
    run(os.path.join(bt, 'apksigner'), 'verify', '--verbose', final)
    print('✓', final, f'({os.path.getsize(final) / 1e6:.1f} MB)')


def main():
    version, codigo = version_app()
    if '--solo-apk' not in sys.argv:
        preparar_assets()
    if os.environ.get('ANDROID_HOME'):
        empaquetar(version, codigo)
    elif shutil.which('docker'):
        print('• Sin ANDROID_HOME: se usa la imagen', IMAGEN)
        ks = os.path.abspath(KEYSTORE)
        run('docker', 'run', '--rm', '--user', 'root', '-v', f'{RAIZ}:/src', '-v', f'{os.path.dirname(ks)}:/ks',
            '-e', 'MIOFICINA_KEYSTORE_PASS', '-e', f'MIOFICINA_KEYSTORE=/ks/{os.path.basename(ks)}',
            '-e', 'ANDROID_HOME=/home/circleci/android-sdk', '-w', '/src', IMAGEN,
            'python3', 'scripts/build-android.py', '--solo-apk')
        run('sudo', 'chown', '-R', f'{os.getuid()}:{os.getgid()}', os.path.join(RAIZ, 'dist'), os.path.dirname(ks))
    else:
        sys.exit('Se necesita el Android SDK (ANDROID_HOME) o Docker.')


if __name__ == '__main__':
    main()
