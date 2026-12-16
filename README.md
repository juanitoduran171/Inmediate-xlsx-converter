# Inmediate XLSX Converter

App de Android ("Convertir a XLSX") que convierte al instante un Excel 97-2003 (`.xls`) a `.xlsx` desde el menú
**Abrir con**.

Se hizo para el reporte de pagos que descarga la banca móvil: llega como `REPORTE….xls.pdf`, aunque en realidad
es un `.xls` con la extensión equivocada, y el sistema de la oficina solo acepta `.xlsx`.

## Uso

1. Descarga el reporte.
2. Tócalo en la notificación o en la app de Archivos y elige **Convertir a XLSX** en "Abrir con".
3. El `.xlsx` queda en la **misma carpeta** con el mismo nombre (`REPORTE (1).xls.pdf` → `REPORTE (1).xlsx`) y se
   **borra el original**.

La primera vez pide el permiso **"Acceso a todos los archivos"**: sin ese permiso no puede guardar el archivo junto
al original ni borrar el original.

- Si el archivo ya era `.xlsx` con la extensión cambiada, solo lo renombra.
- Si es un PDF de verdad, avisa y no hace nada.
- Si ya existe un `.xlsx` con ese nombre en la carpeta, lo reemplaza.

## Cómo convierte

No usa librerías ni una suite de oficina; todo está en unas 1200 líneas de Java y el APK pesa unos 33 KB.

- `Ole2.java` lee el contenedor OLE2 (Compound File) del `.xls`.
- `Xls.java` interpreta el formato BIFF8: textos, números, fórmulas (su último resultado), formatos de número,
  fuentes, colores, rellenos, bordes, alineación, anchos de columna, altos de fila, celdas combinadas y hojas ocultas.
- `Xlsx.java` escribe el `.xlsx` (Office Open XML).
- `Principal.java` es la pantalla: recibe el archivo, busca su ruta real, guarda el resultado y borra el original.

Se comparó con la conversión de LibreOffice: los valores salen idénticos (tildes, Ñ y ceros a la izquierda incluidos)
y el formato se conserva. No se copian la configuración de impresión, los gráficos ni las imágenes.

## Compilar

Requiere JDK 17+ y el Android SDK (build-tools y una plataforma); no usa Gradle.

```bash
KEYSTORE=/ruta/a/tu.keystore KEY_ALIAS=tu_alias ./build.sh
```

`apksigner` pide la contraseña de la llave (o se pasa en la variable `KS_PASS`). Por defecto busca el SDK en
`~/tools/android-sdk` y el JDK en `~/tools/jdk` (`ANDROID_HOME` / `JAVA_HOME` para cambiarlos).

Prueba en la PC sin celular:

```bash
mkdir -p /tmp/cls && javac -d /tmp/cls src/ec/net/blue/convertidor/{Ole2,Xls,Xlsx}.java prueba/Prueba.java
java -cp /tmp/cls ec.net.blue.convertidor.Prueba entrada.xls salida.xlsx
```
