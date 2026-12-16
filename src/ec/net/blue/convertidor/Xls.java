package ec.net.blue.convertidor;

import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.TreeMap;

/** Lee un libro de Excel 97-2003 (BIFF8): valores, formatos de número, fuentes, estilos, anchos, altos y celdas combinadas. */
final class Xls {

    static final class Fuente {
        String nombre = "Arial";
        double tam = 10;
        boolean negrita, cursiva, tachada;
        int subrayado, escape, color = 0x7FFF, familia;
    }

    static final class Xf {
        int fuente, formato, proteccion = 1, horizontal, vertical = 2, rotacion, sangria;
        boolean ajustar, reducir;
        int bordeIzq, bordeDer, bordeArr, bordeAba, colorIzq, colorDer, colorArr, colorAba;
        int patron, colorFrente = 64, colorFondo = 65;
    }

    static final class Celda {
        int xf;
        char tipo;      // 'n' número, 's' texto, 'b' lógico, 'e' error, '_' vacía con formato
        double num;
        String txt;
    }

    static final class Fila {
        int alto = -1;  // en twips (1/20 de punto)
        boolean altoFijo, oculta;
        final TreeMap<Integer, Celda> celdas = new TreeMap<>();
    }

    static final class Columna { int desde, hasta, ancho, xf; boolean oculta; }

    static final class Hoja {
        String nombre;
        int visibilidad;   // 0 visible, 1 oculta, 2 muy oculta
        int posicion;
        int altoFila = 255;  // twips
        int anchoDefecto = -1;
        final TreeMap<Integer, Fila> filas = new TreeMap<>();
        final List<Columna> columnas = new ArrayList<>();
        final List<int[]> combinadas = new ArrayList<>();
        Fila fila(int r) { Fila f = filas.get(r); if (f == null) filas.put(r, f = new Fila()); return f; }
    }

    final List<Hoja> hojas = new ArrayList<>();
    final List<Fuente> fuentes = new ArrayList<>();
    final Map<Integer, String> formatos = new LinkedHashMap<>();
    final List<Xf> xfs = new ArrayList<>();
    final int[] paleta = PALETA.clone();
    boolean fecha1904;

    private byte[] d;
    private final List<String> sst = new ArrayList<>();

    static Xls leer(byte[] archivo) throws IOException {
        Xls x = new Xls();
        x.d = Ole2.libro(archivo);
        try {
            x.global();
            for (Hoja h : x.hojas) x.hoja(h);
        } catch (RuntimeException e) {
            throw new IOException("El archivo de Excel está dañado (" + e + ")", e);
        }
        x.d = null;
        return x;
    }

    // ---------------------------------------------------------------- libro

    private void global() throws IOException {
        int p = 0;
        if (p + 4 > d.length || u16(p) != 0x0809) throw new IOException("No es un libro de Excel válido");
        int ver = u16(p + 4);
        if (ver != 0x0600) throw new IOException("Versión de Excel no compatible (solo Excel 97 o posterior)");
        while (p + 4 <= d.length) {
            int id = u16(p), n = u16(p + 2), q = p + 4;
            switch (id) {
                case 0x0022: fecha1904 = u16(q) == 1; break;
                case 0x0031: { // FONT
                    Fuente f = new Fuente();
                    f.tam = u16(q) / 20.0;
                    int g = u16(q + 2);
                    f.cursiva = (g & 2) != 0;
                    f.tachada = (g & 8) != 0;
                    f.color = u16(q + 4);
                    f.negrita = u16(q + 6) >= 700;
                    f.escape = u16(q + 8);
                    f.subrayado = d[q + 10] & 0xFF;
                    f.familia = d[q + 11] & 0xFF;
                    f.nombre = texto8(q + 14, d[q + 14] & 0xFF, q + 15);
                    fuentes.add(f);
                    break;
                }
                case 0x041E: { // FORMAT
                    int idf = u16(q);
                    formatos.put(idf, texto8(q + 2, u16(q + 2), q + 4));
                    break;
                }
                case 0x00E0: { // XF
                    Xf x = new Xf();
                    x.fuente = u16(q);
                    x.formato = u16(q + 2);
                    x.proteccion = u16(q + 4) & 3;
                    int a = d[q + 6] & 0xFF;
                    x.horizontal = a & 7;
                    x.ajustar = (a & 8) != 0;
                    x.vertical = (a >> 4) & 7;
                    x.rotacion = d[q + 7] & 0xFF;
                    int s = d[q + 8] & 0xFF;
                    x.sangria = s & 0xF;
                    x.reducir = (s & 0x10) != 0;
                    int b1 = u32(q + 10), b2 = u32(q + 14), c = u16(q + 18);
                    x.bordeIzq = b1 & 0xF; x.bordeDer = (b1 >> 4) & 0xF;
                    x.bordeArr = (b1 >> 8) & 0xF; x.bordeAba = (b1 >> 12) & 0xF;
                    x.colorIzq = (b1 >> 16) & 0x7F; x.colorDer = (b1 >> 23) & 0x7F;
                    x.colorArr = b2 & 0x7F; x.colorAba = (b2 >> 7) & 0x7F;
                    x.patron = (b2 >>> 26) & 0x3F;
                    x.colorFrente = c & 0x7F; x.colorFondo = (c >> 7) & 0x7F;
                    xfs.add(x);
                    break;
                }
                case 0x0092: { // PALETTE
                    int k = u16(q);
                    for (int i = 0; i < k && i < 56; i++) {
                        int o = q + 2 + i * 4;
                        paleta[8 + i] = (d[o] & 0xFF) << 16 | (d[o + 1] & 0xFF) << 8 | (d[o + 2] & 0xFF);
                    }
                    break;
                }
                case 0x0085: { // BOUNDSHEET
                    Hoja h = new Hoja();
                    h.posicion = u32(q);
                    h.visibilidad = d[q + 4] & 3;
                    int tipo = d[q + 5] & 0xFF;
                    h.nombre = texto8(q + 6, d[q + 6] & 0xFF, q + 7);
                    if (tipo == 0) hojas.add(h);
                    break;
                }
                case 0x00FC: leerSst(p); break;
                case 0x000A: return;
            }
            p = q + n;
        }
    }

    /** Tabla de textos compartidos; los textos pueden partirse entre el registro SST y sus CONTINUE. */
    private void leerSst(int p) {
        List<int[]> partes = new ArrayList<>(); // {inicio, fin}
        int n = u16(p + 2);
        partes.add(new int[]{p + 4, p + 4 + n});
        int s = p + 4 + n;
        while (s + 4 <= d.length && u16(s) == 0x003C) {
            int m = u16(s + 2);
            partes.add(new int[]{s + 4, s + 4 + m});
            s += 4 + m;
        }
        Lector l = new Lector(partes);
        l.pos += 4;
        int unicos = l.u32();
        for (int i = 0; i < unicos && !l.fin(); i++) sst.add(l.textoUnicode());
    }

    /** Recorre datos repartidos en varios registros (SST + CONTINUE). */
    private final class Lector {
        final List<int[]> partes;
        int parte, pos;
        Lector(List<int[]> partes) { this.partes = partes; pos = partes.get(0)[0]; }
        boolean fin() { return parte >= partes.size() || (parte == partes.size() - 1 && pos >= partes.get(parte)[1]); }
        private void asegurar() { while (parte < partes.size() - 1 && pos >= partes.get(parte)[1]) pos = partes.get(++parte)[0]; }
        int u8() { asegurar(); return d[pos++] & 0xFF; }
        int u16() { asegurar(); int v = Xls.this.u16(pos); pos += 2; return v; }
        int u32() { asegurar(); int v = Xls.this.u32(pos); pos += 4; return v; }
        void saltar(int n) {
            while (n > 0) {
                asegurar();
                int k = Math.min(n, partes.get(parte)[1] - pos);
                if (k <= 0) break;
                pos += k; n -= k;
            }
        }
        String textoUnicode() {
            int cch = u16();
            int flags = u8();
            int runs = (flags & 8) != 0 ? u16() : 0;
            int ext = (flags & 4) != 0 ? u32() : 0;
            boolean ancho = (flags & 1) != 0;
            StringBuilder sb = new StringBuilder(cch);
            for (int i = 0; i < cch; i++) {
                if (pos >= partes.get(parte)[1] && parte < partes.size() - 1) {
                    pos = partes.get(++parte)[0];
                    ancho = (d[pos++] & 1) != 0;  // al continuar en otro registro se repite el indicador
                }
                if (ancho) { sb.append((char) Xls.this.u16(pos)); pos += 2; }
                else sb.append((char) (d[pos++] & 0xFF));
            }
            saltar(runs * 4 + ext);
            return sb.toString();
        }
    }

    // ---------------------------------------------------------------- hojas

    private void hoja(Hoja h) {
        int p = h.posicion;
        if (p + 4 > d.length || u16(p) != 0x0809) return;
        p += 4 + u16(p + 2);
        while (p + 4 <= d.length) {
            int id = u16(p), n = u16(p + 2), q = p + 4;
            if (q + n > d.length) break;
            switch (id) {
                case 0x000A: return;
                case 0x0225: h.altoFila = u16(q + 2) & 0x7FFF; break;
                case 0x0055: h.anchoDefecto = u16(q); break;
                case 0x0208: { // ROW
                    Fila f = h.fila(u16(q));
                    f.alto = u16(q + 6) & 0x7FFF;
                    int g = u16(q + 12);
                    f.oculta = (g & 0x20) != 0;
                    f.altoFijo = (g & 0x40) != 0;
                    break;
                }
                case 0x007D: { // COLINFO
                    Columna c = new Columna();
                    c.desde = u16(q); c.hasta = u16(q + 2); c.ancho = u16(q + 4); c.xf = u16(q + 6);
                    c.oculta = (u16(q + 8) & 1) != 0;
                    h.columnas.add(c);
                    break;
                }
                case 0x00E5: { // MERGEDCELLS
                    int k = u16(q);
                    for (int i = 0; i < k && q + 2 + i * 8 + 8 <= q + n; i++) {
                        int o = q + 2 + i * 8;
                        h.combinadas.add(new int[]{u16(o), u16(o + 2), u16(o + 4), u16(o + 6)});
                    }
                    break;
                }
                case 0x00FD: { // LABELSST
                    int i = u32(q + 6);
                    poner(h, q, 's', 0, i >= 0 && i < sst.size() ? sst.get(i) : "");
                    break;
                }
                case 0x0204: poner(h, q, 's', 0, texto8(q + 6, u16(q + 6), q + 8)); break; // LABEL
                case 0x00D6: poner(h, q, 's', 0, texto8(q + 6, u16(q + 6), q + 8)); break; // RSTRING
                case 0x0203: poner(h, q, 'n', Double.longBitsToDouble(u64(q + 6)), null); break; // NUMBER
                case 0x027E: poner(h, q, 'n', rk(u32(q + 6)), null); break; // RK
                case 0x00BD: { // MULRK
                    int r = u16(q), c0 = u16(q + 2), c1 = u16(q + n - 2);
                    for (int c = c0; c <= c1; c++) {
                        int o = q + 4 + (c - c0) * 6;
                        Celda ce = new Celda();
                        ce.xf = u16(o); ce.tipo = 'n'; ce.num = rk(u32(o + 2));
                        h.fila(r).celdas.put(c, ce);
                    }
                    break;
                }
                case 0x0201: poner(h, q, '_', 0, null); break; // BLANK
                case 0x00BE: { // MULBLANK
                    int r = u16(q), c0 = u16(q + 2), c1 = u16(q + n - 2);
                    for (int c = c0; c <= c1; c++) {
                        Celda ce = new Celda();
                        ce.xf = u16(q + 4 + (c - c0) * 2); ce.tipo = '_';
                        h.fila(r).celdas.put(c, ce);
                    }
                    break;
                }
                case 0x0205: { // BOOLERR
                    int v = d[q + 6] & 0xFF;
                    if (d[q + 7] == 0) poner(h, q, 'b', v, null);
                    else poner(h, q, 'e', 0, error(v));
                    break;
                }
                case 0x0006: { // FORMULA: se conserva el último resultado calculado
                    if (u16(q + 12) != 0xFFFF) { poner(h, q, 'n', Double.longBitsToDouble(u64(q + 6)), null); break; }
                    int t = d[q + 6] & 0xFF, v = d[q + 8] & 0xFF;
                    if (t == 1) poner(h, q, 'b', v, null);
                    else if (t == 2) poner(h, q, 'e', 0, error(v));
                    else if (t == 3) poner(h, q, 's', 0, "");
                    else {
                        String s = "";
                        int sig = q + n;
                        while (sig + 4 <= d.length && u16(sig) != 0x0207 && (u16(sig) == 0x04BC || u16(sig) == 0x0221 || u16(sig) == 0x0236))
                            sig += 4 + u16(sig + 2);
                        if (sig + 4 <= d.length && u16(sig) == 0x0207) s = texto8(sig + 4, u16(sig + 4), sig + 6);
                        poner(h, q, 's', 0, s);
                    }
                    break;
                }
            }
            p = q + n;
        }
    }

    private void poner(Hoja h, int q, char tipo, double num, String txt) {
        Celda c = new Celda();
        c.xf = u16(q + 4); c.tipo = tipo; c.num = num; c.txt = txt;
        h.fila(u16(q)).celdas.put(u16(q + 2), c);
    }

    private static double rk(int v) {
        double r = (v & 2) != 0 ? (double) (v >> 2) : Double.longBitsToDouble(((long) (v & 0xFFFFFFFC)) << 32);
        return (v & 1) != 0 ? r / 100 : r;
    }

    private static String error(int v) {
        switch (v) {
            case 0x00: return "#NULL!";
            case 0x07: return "#DIV/0!";
            case 0x0F: return "#VALUE!";
            case 0x17: return "#REF!";
            case 0x1D: return "#NAME?";
            case 0x24: return "#NUM!";
            default: return "#N/A";
        }
    }

    /** Texto de un registro: cch ya leído, flags en {@code p}. */
    private String texto8(int ignorado, int cch, int p) {
        int flags = d[p] & 0xFF;
        p++;
        if ((flags & 8) != 0) p += 2;
        if ((flags & 4) != 0) p += 4;
        if ((flags & 1) != 0) {
            int k = Math.min(cch * 2, d.length - p);
            return new String(d, p, Math.max(k, 0), StandardCharsets.UTF_16LE);
        }
        return new String(d, p, Math.max(Math.min(cch, d.length - p), 0), StandardCharsets.ISO_8859_1);
    }

    private int u16(int p) { return Ole2.le16(d, p); }
    private int u32(int p) { return Ole2.le32(d, p); }
    private long u64(int p) { return (u32(p) & 0xFFFFFFFFL) | ((long) u32(p + 4)) << 32; }

    /** Color RGB de un índice de la paleta de Excel, o -1 si es automático. */
    int color(int icv) {
        if (icv >= 0 && icv < 64) return paleta[icv];
        return -1;
    }

    /** Paleta por defecto de Excel: índices 0-7 fijos y 8-63 modificables con el registro PALETTE. */
    static final int[] PALETA = {
        0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF,
        0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF,
        0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080,
        0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF,
        0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF,
        0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99,
        0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696,
        0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333,
    };
}
