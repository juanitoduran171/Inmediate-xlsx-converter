package ec.net.blue.convertidor;

import android.Manifest;
import android.app.Activity;
import android.content.ContentUris;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.database.Cursor;
import android.graphics.Color;
import android.graphics.Typeface;
import android.media.MediaScannerConnection;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.provider.DocumentsContract;
import android.provider.MediaStore;
import android.provider.OpenableColumns;
import android.provider.Settings;
import android.view.Gravity;
import android.view.View;
import android.widget.Button;
import android.widget.LinearLayout;
import android.widget.ScrollView;
import android.widget.TextView;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.List;

/**
 * Aparece en "Abrir con" para .pdf y .xls: convierte el Excel 97-2003 que descarga el banco (aunque venga con
 * extensión .pdf) a .xlsx, lo deja en la misma carpeta y borra el original.
 */
public class Principal extends Activity {
    private static final int ELEGIR = 1, PERMISO = 2;

    private TextView titulo, mensaje;
    private Button boton1, boton2;
    private Uri pendiente;
    private File resultado;
    private boolean trabajando, enInicio;

    @Override
    protected void onCreate(Bundle b) {
        super.onCreate(b);
        int pad = dp(24);
        LinearLayout l = new LinearLayout(this);
        l.setOrientation(LinearLayout.VERTICAL);
        l.setPadding(pad, pad, pad, pad);
        l.setGravity(Gravity.CENTER_HORIZONTAL);
        titulo = new TextView(this);
        titulo.setTextSize(22);
        titulo.setTypeface(Typeface.DEFAULT_BOLD);
        titulo.setTextColor(Color.rgb(0x20, 0x20, 0x20));
        titulo.setGravity(Gravity.CENTER);
        mensaje = new TextView(this);
        mensaje.setTextSize(16);
        mensaje.setTextColor(Color.rgb(0x40, 0x40, 0x40));
        mensaje.setGravity(Gravity.CENTER);
        mensaje.setPadding(0, dp(16), 0, dp(24));
        mensaje.setTextIsSelectable(true);
        boton1 = new Button(this);
        boton2 = new Button(this);
        l.addView(titulo);
        l.addView(mensaje);
        l.addView(boton1, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        l.addView(boton2, new LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT));
        ScrollView s = new ScrollView(this);
        s.setBackgroundColor(Color.WHITE);
        s.addView(l);
        setContentView(s);
        atender(getIntent());
    }

    @Override
    protected void onNewIntent(Intent i) {
        super.onNewIntent(i);
        setIntent(i);
        atender(i);
    }

    @Override
    protected void onResume() {
        super.onResume();
        if (pendiente != null && !trabajando && tienePermiso()) convertir(pendiente);
        else if (enInicio) inicio();
    }

    private void atender(Intent i) {
        Uri u = null;
        if (i != null && Intent.ACTION_VIEW.equals(i.getAction())) u = i.getData();
        else if (i != null && Intent.ACTION_SEND.equals(i.getAction())) u = i.getParcelableExtra(Intent.EXTRA_STREAM);
        if (u == null) { inicio(); return; }
        resultado = null;
        if (tienePermiso()) convertir(u);
        else pedirPermiso(u);
    }

    // ---------------------------------------------------------------- pantallas

    private void inicio() {
        enInicio = true;
        titulo.setText("Convertir a XLSX");
        mensaje.setText("Abre el reporte del banco (.pdf o .xls) desde Descargas o la notificación y elige "
            + "\"Convertir a XLSX\" en \"Abrir con\".\n\nEl archivo .xlsx queda en la misma carpeta y se borra el original."
            + (tienePermiso() ? "" : "\n\nPrimero permite el acceso a los archivos."));
        if (tienePermiso()) {
            mostrar(boton1, "Elegir archivo", v -> elegir());
            mostrar(boton2, null, null);
        } else {
            mostrar(boton1, "Permitir acceso a archivos", v -> abrirPermiso());
            mostrar(boton2, "Elegir archivo", v -> elegir());
        }
    }

    private void pedirPermiso(Uri u) {
        pendiente = u;
        enInicio = false;
        titulo.setText("Falta un permiso");
        mensaje.setText("Para guardar el .xlsx en la misma carpeta y borrar el original, activa "
            + "\"Permitir acceso para administrar todos los archivos\" para Convertir a XLSX y vuelve atrás.");
        mostrar(boton1, "Abrir ajustes", v -> abrirPermiso());
        mostrar(boton2, "Cancelar", v -> finish());
    }

    private void elegir() {
        Intent i = new Intent(Intent.ACTION_OPEN_DOCUMENT);
        i.addCategory(Intent.CATEGORY_OPENABLE);
        i.setType("*/*");
        i.putExtra(Intent.EXTRA_MIME_TYPES, new String[]{"application/pdf", "application/vnd.ms-excel", "application/octet-stream"});
        try { startActivityForResult(i, ELEGIR); } catch (Exception e) { error("No se pudo abrir el selector de archivos."); }
    }

    @Override
    protected void onActivityResult(int pedido, int res, Intent datos) {
        if (pedido == ELEGIR && res == RESULT_OK && datos != null && datos.getData() != null) {
            resultado = null;
            if (tienePermiso()) convertir(datos.getData());
            else pedirPermiso(datos.getData());
        }
    }

    private void convertir(final Uri u) {
        pendiente = null;
        enInicio = false;
        trabajando = true;
        titulo.setText("Convirtiendo…");
        mensaje.setText("");
        mostrar(boton1, null, null);
        mostrar(boton2, null, null);
        new Thread(() -> {
            String[] r = new String[2];
            File salida = null;
            try {
                salida = trabajar(u, r);
            } catch (Throwable e) {
                r[0] = e instanceof IOException && e.getMessage() != null ? e.getMessage() : "No se pudo convertir: " + e;
            }
            final File fin = salida;
            runOnUiThread(() -> {
                trabajando = false;
                if (fin == null) { error(r[0]); return; }
                resultado = fin;
                titulo.setText("¡Listo!");
                mensaje.setText("Guardado como:\n" + fin.getName() + "\n\nEn: " + carpetaLegible(fin.getParentFile()) + "\n\n" + r[1]);
                mostrar(boton1, "Compartir", v -> compartir(fin));
                mostrar(boton2, "Cerrar", v -> finish());
            });
        }).start();
    }

    private void error(String m) {
        titulo.setText("No se pudo convertir");
        mensaje.setText(m);
        mostrar(boton1, "Elegir otro archivo", v -> elegir());
        mostrar(boton2, "Cerrar", v -> finish());
    }

    // ---------------------------------------------------------------- conversión

    private File trabajar(Uri u, String[] r) throws IOException {
        byte[] datos;
        try (InputStream in = getContentResolver().openInputStream(u)) {
            if (in == null) throw new IOException("No se pudo leer el archivo.");
            ByteArrayOutputStream b = new ByteArrayOutputStream();
            byte[] buf = new byte[65536];
            for (int n; (n = in.read(buf)) > 0; ) b.write(buf, 0, n);
            datos = b.toByteArray();
        } catch (SecurityException e) {
            throw new IOException("No hay permiso para leer el archivo.");
        }
        String nombre = nombre(u);
        File original = ruta(u, nombre, datos.length);
        if (original != null) nombre = original.getName();
        if (nombre == null || nombre.isEmpty()) nombre = "reporte.xls";

        byte[] xlsx;
        if (empieza(datos, 0xD0, 0xCF, 0x11, 0xE0)) {
            ByteArrayOutputStream b = new ByteArrayOutputStream(datos.length);
            Xlsx.escribir(Xls.leer(datos), b);
            xlsx = b.toByteArray();
        } else if (empieza(datos, 'P', 'K', 3, 4)) {
            xlsx = datos;  // ya es .xlsx, solo tenía mal la extensión
        } else if (empieza(datos, '%', 'P', 'D', 'F')) {
            throw new IOException("Este archivo es un PDF de verdad, no una hoja de Excel. Descarga el reporte en formato Excel.");
        } else {
            throw new IOException("El archivo no es una hoja de Excel (.xls) reconocible.");
        }

        File carpeta = original != null ? original.getParentFile()
            : Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS);
        File salida = new File(carpeta, base(nombre) + ".xlsx");
        File tmp = new File(carpeta, "." + salida.getName() + ".tmp");
        try (FileOutputStream o = new FileOutputStream(tmp)) {
            o.write(xlsx);
            o.getFD().sync();
        } catch (IOException e) {
            tmp.delete();
            throw new IOException("No se pudo guardar en " + carpetaLegible(carpeta) + ": " + e.getMessage());
        }
        if (salida.exists() && !salida.equals(original)) salida.delete();
        if (!tmp.renameTo(salida)) {
            tmp.delete();
            throw new IOException("No se pudo guardar " + salida.getName());
        }

        boolean borrado = false;
        if (original != null && !original.equals(salida)) borrado = original.delete() || !original.exists();
        else if (original != null) borrado = true;
        if (!borrado) borrado = borrarPorUri(u);
        r[1] = borrado ? "Se eliminó el archivo original." : "No se pudo eliminar el archivo original; bórralo a mano.";

        String[] rutas = original != null ? new String[]{salida.getPath(), original.getPath()} : new String[]{salida.getPath()};
        MediaScannerConnection.scanFile(this, rutas, null, null);
        return salida;
    }

    private boolean borrarPorUri(Uri u) {
        try {
            if (DocumentsContract.isDocumentUri(this, u) && DocumentsContract.deleteDocument(getContentResolver(), u)) return true;
        } catch (Exception ignored) { }
        try { return getContentResolver().delete(u, null, null) > 0; } catch (Exception ignored) { }
        return false;
    }

    /** Quita las extensiones .pdf/.xls/.xlsx del final: "REPORTE (1).xls.pdf" → "REPORTE (1)". */
    static String base(String n) {
        String b = n;
        while (true) {
            String m = b.toLowerCase(java.util.Locale.ROOT);
            if (m.endsWith(".pdf") || m.endsWith(".xls")) b = b.substring(0, b.length() - 4);
            else if (m.endsWith(".xlsx")) b = b.substring(0, b.length() - 5);
            else break;
        }
        b = b.replaceAll("[\\\\/:*?\"<>|]", "_").trim();
        return b.isEmpty() ? "reporte" : b;
    }

    private static boolean empieza(byte[] d, int... f) {
        if (d.length < f.length) return false;
        for (int i = 0; i < f.length; i++) if ((d[i] & 0xFF) != f[i]) return false;
        return true;
    }

    // ---------------------------------------------------------------- ruta real del archivo

    private String nombre(Uri u) {
        if ("file".equals(u.getScheme())) return new File(u.getPath()).getName();
        try (Cursor c = getContentResolver().query(u, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst() && !c.isNull(0)) return c.getString(0);
        } catch (Exception ignored) { }
        String s = u.getLastPathSegment();
        return s != null ? new File(s).getName() : null;
    }

    /** Busca el archivo real en el almacenamiento para dejar el .xlsx al lado y borrar el original. */
    private File ruta(Uri u, String nombre, long tam) {
        File raiz = Environment.getExternalStorageDirectory();
        if ("file".equals(u.getScheme())) return valido(new File(u.getPath()), tam);
        String auth = u.getAuthority() == null ? "" : u.getAuthority();
        try {
            if (DocumentsContract.isDocumentUri(this, u)) {
                String id = DocumentsContract.getDocumentId(u);
                if (auth.equals("com.android.externalstorage.documents")) {
                    int k = id.indexOf(':');
                    String vol = k < 0 ? id : id.substring(0, k), rel = k < 0 ? "" : id.substring(k + 1);
                    File f = vol.equalsIgnoreCase("primary") ? new File(raiz, rel) : new File("/storage/" + vol, rel);
                    if (valido(f, tam) != null) return f;
                } else if (auth.equals("com.android.providers.downloads.documents")) {
                    if (id.startsWith("raw:")) { File f = valido(new File(id.substring(4)), tam); if (f != null) return f; }
                    if (id.startsWith("msf:")) {
                        File f = dato(ContentUris.withAppendedId(MediaStore.Files.getContentUri("external"), Long.parseLong(id.substring(4))), tam);
                        if (f != null) return f;
                    }
                    if (id.matches("\\d+")) {
                        for (String p : new String[]{"content://downloads/public_downloads", "content://downloads/my_downloads", "content://downloads/all_downloads"}) {
                            File f = dato(ContentUris.withAppendedId(Uri.parse(p), Long.parseLong(id)), tam);
                            if (f != null) return f;
                        }
                    }
                } else if (auth.equals("com.android.providers.media.documents")) {
                    int k = id.indexOf(':');
                    if (k > 0) {
                        File f = dato(ContentUris.withAppendedId(MediaStore.Files.getContentUri("external"), Long.parseLong(id.substring(k + 1))), tam);
                        if (f != null) return f;
                    }
                }
            }
        } catch (Exception ignored) { }
        File f = dato(u, tam);
        if (f != null) return f;
        // Proveedores de exploradores (Xiaomi, Samsung…): ".../external_files/Download/x.pdf" → /storage/emulated/0/Download/x.pdf
        List<String> seg = u.getPathSegments();
        for (int i = 0; i < seg.size(); i++) {
            StringBuilder rel = new StringBuilder();
            for (int j = i; j < seg.size(); j++) rel.append('/').append(seg.get(j));
            String r = rel.toString();
            f = valido(new File(r), tam);
            if (f != null && r.startsWith("/storage/")) return f;
            f = valido(new File(raiz, r), tam);
            if (f != null) return f;
        }
        // Último recurso: buscar por nombre y tamaño en las carpetas de descargas y documentos.
        if (nombre != null) {
            for (String d : new String[]{Environment.DIRECTORY_DOWNLOADS, Environment.DIRECTORY_DOCUMENTS}) {
                f = buscar(new File(raiz, d), nombre, tam, 2);
                if (f != null) return f;
            }
        }
        return null;
    }

    private File dato(Uri u, long tam) {
        try (Cursor c = getContentResolver().query(u, new String[]{"_data"}, null, null, null)) {
            if (c != null && c.moveToFirst() && !c.isNull(0)) return valido(new File(c.getString(0)), tam);
        } catch (Exception ignored) { }
        return null;
    }

    private static File valido(File f, long tam) {
        return f != null && f.isFile() && (tam < 0 || f.length() == tam) ? f : null;
    }

    private static File buscar(File dir, String nombre, long tam, int prof) {
        File f = valido(new File(dir, nombre), tam);
        if (f != null || prof <= 0) return f;
        File[] l = dir.listFiles();
        if (l == null) return null;
        for (File s : l) {
            if (s.isDirectory() && !s.getName().startsWith(".")) {
                f = buscar(s, nombre, tam, prof - 1);
                if (f != null) return f;
            }
        }
        return null;
    }

    private static String carpetaLegible(File d) {
        String p = d == null ? "" : d.getPath();
        String raiz = Environment.getExternalStorageDirectory().getPath();
        if (p.startsWith(raiz)) p = "Almacenamiento interno" + p.substring(raiz.length());
        return p;
    }

    // ---------------------------------------------------------------- permisos y varios

    private boolean tienePermiso() {
        if (Build.VERSION.SDK_INT >= 30) return Environment.isExternalStorageManager();
        return checkSelfPermission(Manifest.permission.WRITE_EXTERNAL_STORAGE) == PackageManager.PERMISSION_GRANTED;
    }

    private void abrirPermiso() {
        if (Build.VERSION.SDK_INT >= 30) {
            try {
                startActivity(new Intent(Settings.ACTION_MANAGE_APP_ALL_FILES_ACCESS_PERMISSION, Uri.parse("package:" + getPackageName())));
            } catch (Exception e) {
                startActivity(new Intent(Settings.ACTION_MANAGE_ALL_FILES_ACCESS_PERMISSION));
            }
        } else {
            requestPermissions(new String[]{Manifest.permission.READ_EXTERNAL_STORAGE, Manifest.permission.WRITE_EXTERNAL_STORAGE}, PERMISO);
        }
    }

    @Override
    public void onRequestPermissionsResult(int pedido, String[] permisos, int[] res) {
        if (pendiente != null && tienePermiso()) convertir(pendiente);
        else if (pendiente == null) inicio();
    }

    private void compartir(File f) {
        MediaScannerConnection.scanFile(this, new String[]{f.getPath()}, null, (ruta, uri) -> runOnUiThread(() -> {
            if (uri == null) { mensaje.append("\n\nNo se pudo compartir."); return; }
            Intent i = new Intent(Intent.ACTION_SEND);
            i.setType("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
            i.putExtra(Intent.EXTRA_STREAM, uri);
            i.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
            startActivity(Intent.createChooser(i, "Compartir " + f.getName()));
        }));
    }

    private void mostrar(Button b, String texto, View.OnClickListener al) {
        b.setVisibility(texto == null ? View.GONE : View.VISIBLE);
        b.setText(texto);
        b.setOnClickListener(al);
    }

    private int dp(int v) { return Math.round(v * getResources().getDisplayMetrics().density); }
}
