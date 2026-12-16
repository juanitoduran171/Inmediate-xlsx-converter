package ec.net.blue.convertidor;

import java.io.IOException;
import java.nio.charset.StandardCharsets;

/** Lector mínimo de archivos "Compound File" (OLE2), el contenedor de los .xls de Excel 97-2003. */
final class Ole2 {
    private final byte[] f;
    private final int tam;          // tamaño de sector
    private final int[] fat;

    private Ole2(byte[] f) throws IOException {
        this.f = f;
        if (f.length < 512 || u32(0) != 0xE011CFD0 || u32(4) != 0xE11AB1A1)
            throw new IOException("No es un archivo de Excel 97-2003");
        tam = 1 << u16(0x1E);
        int numFat = u32(0x2C);
        int[] sectoresFat = new int[Math.max(numFat, 0)];
        int n = 0;
        for (int i = 0; i < 109 && n < numFat; i++) sectoresFat[n++] = u32(0x4C + i * 4);
        int difat = u32(0x44), vueltas = 0;
        while (n < numFat && difat >= 0 && vueltas++ < 100000) {
            int base = pos(difat), porSector = tam / 4 - 1;
            for (int i = 0; i < porSector && n < numFat; i++) sectoresFat[n++] = u32(base + i * 4);
            difat = u32(base + porSector * 4);
        }
        int porSector = tam / 4;
        fat = new int[numFat * porSector];
        for (int s = 0; s < numFat; s++) {
            int base = pos(sectoresFat[s]);
            for (int i = 0; i < porSector; i++) fat[s * porSector + i] = base + i * 4 + 4 <= f.length ? u32(base + i * 4) : -2;
        }
    }

    /** Devuelve el flujo "Workbook" (o "Book") del archivo. */
    static byte[] libro(byte[] archivo) throws IOException {
        Ole2 o = new Ole2(archivo);
        byte[] dir = o.cadena(o.u32(0x30), -1);
        int corte = o.u32(0x38);
        byte[] miniFlujo = null;
        int[] miniFat = null;
        for (int e = 0; e + 128 <= dir.length; e += 128) {
            int largoNombre = le16(dir, e + 0x40);
            int tipo = dir[e + 0x42] & 0xFF;
            if (largoNombre < 2 || largoNombre > 64) continue;
            String nombre = new String(dir, e, largoNombre - 2, StandardCharsets.UTF_16LE);
            int inicio = le32(dir, e + 0x74);
            int largo = le32(dir, e + 0x78);
            if (tipo == 5) { // raíz: contiene el mini flujo
                miniFlujo = o.cadena(inicio, largo);
                continue;
            }
            if (tipo != 2 || !(nombre.equals("Workbook") || nombre.equals("Book"))) continue;
            if (largo >= corte) return o.cadena(inicio, largo);
            if (miniFlujo == null) { // la raíz siempre es la primera entrada, pero por si acaso
                miniFlujo = o.cadena(le32(dir, 0x74), le32(dir, 0x78));
            }
            if (miniFat == null) {
                byte[] mf = o.cadena(o.u32(0x3C), -1);
                miniFat = new int[mf.length / 4];
                for (int i = 0; i < miniFat.length; i++) miniFat[i] = le32(mf, i * 4);
            }
            int miniTam = 1 << o.u16(0x20);
            byte[] r = new byte[largo];
            int s = inicio, hecho = 0, vueltas = 0;
            while (hecho < largo && s >= 0 && s < miniFat.length && vueltas++ < 1000000) {
                int k = Math.min(miniTam, largo - hecho);
                System.arraycopy(miniFlujo, s * miniTam, r, hecho, k);
                hecho += k;
                s = miniFat[s];
            }
            return r;
        }
        throw new IOException("El archivo no contiene una hoja de cálculo");
    }

    private byte[] cadena(int inicio, int largo) throws IOException {
        java.io.ByteArrayOutputStream b = new java.io.ByteArrayOutputStream();
        int s = inicio, vueltas = 0;
        while (s >= 0 && s < fat.length && vueltas++ < 1000000) {
            int p = pos(s);
            if (p + tam > f.length) { b.write(f, p, Math.max(0, f.length - p)); break; }
            b.write(f, p, tam);
            if (largo >= 0 && b.size() >= largo) break;
            s = fat[s];
        }
        byte[] r = b.toByteArray();
        if (largo >= 0 && r.length > largo) {
            byte[] c = new byte[largo];
            System.arraycopy(r, 0, c, 0, largo);
            return c;
        }
        if (largo >= 0 && r.length < largo) throw new IOException("Archivo incompleto o dañado");
        return r;
    }

    private int pos(int sector) { return (sector + 1) * tam; }
    private int u16(int p) { return le16(f, p); }
    private int u32(int p) { return le32(f, p); }
    static int le16(byte[] b, int p) { return (b[p] & 0xFF) | (b[p + 1] & 0xFF) << 8; }
    static int le32(byte[] b, int p) { return le16(b, p) | le16(b, p + 2) << 16; }
}
