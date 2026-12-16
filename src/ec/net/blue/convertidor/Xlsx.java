package ec.net.blue.convertidor;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/** Escribe un libro leído por {@link Xls} como .xlsx (Office Open XML). */
final class Xlsx {
    private static final String NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static final String NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static final String CABECERA = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

    private final Xls x;
    private final Map<String, Integer> textos = new LinkedHashMap<>();
    private int usosTexto;

    private Xlsx(Xls x) { this.x = x; }

    static void escribir(Xls libro, OutputStream salida) throws IOException {
        new Xlsx(libro).zip(salida);
    }

    private void zip(OutputStream salida) throws IOException {
        List<Xls.Hoja> hojas = new ArrayList<>(x.hojas);
        if (hojas.isEmpty()) {
            Xls.Hoja h = new Xls.Hoja();
            h.nombre = "Hoja1";
            hojas.add(h);
        }
        ZipOutputStream z = new ZipOutputStream(salida);
        StringBuilder tipos = new StringBuilder(CABECERA)
            .append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">")
            .append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>")
            .append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>")
            .append("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>")
            .append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>")
            .append("<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>");
        for (int i = 1; i <= hojas.size(); i++)
            tipos.append("<Override PartName=\"/xl/worksheets/sheet").append(i)
                .append(".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
        tipos.append("</Types>");
        poner(z, "[Content_Types].xml", tipos);

        poner(z, "_rels/.rels", new StringBuilder(CABECERA)
            .append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">")
            .append("<Relationship Id=\"rId1\" Type=\"").append(NS_R)
            .append("/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"));

        StringBuilder libro = new StringBuilder(CABECERA).append("<workbook xmlns=\"").append(NS).append("\" xmlns:r=\"").append(NS_R).append("\">");
        if (x.fecha1904) libro.append("<workbookPr date1904=\"1\"/>");
        int activa = 0;
        for (int i = 0; i < hojas.size(); i++) if (hojas.get(i).visibilidad == 0) { activa = i; break; }
        libro.append("<bookViews><workbookView activeTab=\"").append(activa).append("\"/></bookViews><sheets>");
        List<String> nombres = new ArrayList<>();
        for (int i = 0; i < hojas.size(); i++) {
            Xls.Hoja h = hojas.get(i);
            String nombre = nombreHoja(h.nombre, i, nombres);
            libro.append("<sheet name=\"").append(esc(nombre)).append("\" sheetId=\"").append(i + 1).append("\"");
            if (h.visibilidad == 1) libro.append(" state=\"hidden\"");
            else if (h.visibilidad == 2) libro.append(" state=\"veryHidden\"");
            libro.append(" r:id=\"rId").append(i + 1).append("\"/>");
        }
        libro.append("</sheets></workbook>");
        poner(z, "xl/workbook.xml", libro);

        StringBuilder rel = new StringBuilder(CABECERA).append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
        for (int i = 1; i <= hojas.size(); i++)
            rel.append("<Relationship Id=\"rId").append(i).append("\" Type=\"").append(NS_R)
                .append("/worksheet\" Target=\"worksheets/sheet").append(i).append(".xml\"/>");
        int n = hojas.size();
        rel.append("<Relationship Id=\"rId").append(n + 1).append("\" Type=\"").append(NS_R).append("/styles\" Target=\"styles.xml\"/>");
        rel.append("<Relationship Id=\"rId").append(n + 2).append("\" Type=\"").append(NS_R).append("/sharedStrings\" Target=\"sharedStrings.xml\"/>");
        rel.append("</Relationships>");
        poner(z, "xl/_rels/workbook.xml.rels", rel);

        for (int i = 0; i < hojas.size(); i++) poner(z, "xl/worksheets/sheet" + (i + 1) + ".xml", hoja(hojas.get(i), i == activa));

        StringBuilder sst = new StringBuilder(CABECERA).append("<sst xmlns=\"").append(NS).append("\" count=\"").append(usosTexto)
            .append("\" uniqueCount=\"").append(textos.size()).append("\">");
        for (String t : textos.keySet()) {
            sst.append("<si><t");
            if (!t.isEmpty() && (Character.isWhitespace(t.charAt(0)) || Character.isWhitespace(t.charAt(t.length() - 1)) || t.contains("\n")))
                sst.append(" xml:space=\"preserve\"");
            sst.append('>').append(esc(t)).append("</t></si>");
        }
        sst.append("</sst>");
        poner(z, "xl/sharedStrings.xml", sst);

        poner(z, "xl/styles.xml", estilos());
        z.finish();
        z.flush();
    }

    // ---------------------------------------------------------------- hoja

    private StringBuilder hoja(Xls.Hoja h, boolean activa) {
        StringBuilder s = new StringBuilder(CABECERA).append("<worksheet xmlns=\"").append(NS).append("\" xmlns:r=\"").append(NS_R).append("\">");
        int maxF = -1, maxC = -1;
        for (Map.Entry<Integer, Xls.Fila> e : h.filas.entrySet()) {
            if (!e.getValue().celdas.isEmpty()) {
                maxF = Math.max(maxF, e.getKey());
                maxC = Math.max(maxC, e.getValue().celdas.lastKey());
            }
        }
        s.append("<dimension ref=\"").append(maxF < 0 ? "A1" : "A1:" + ref(maxF, maxC)).append("\"/>");
        s.append("<sheetViews><sheetView workbookViewId=\"0\"").append(activa ? " tabSelected=\"1\"" : "").append("/></sheetViews>");
        s.append("<sheetFormatPr");
        if (h.anchoDefecto >= 0) s.append(" baseColWidth=\"").append(h.anchoDefecto).append('"');
        s.append(" defaultRowHeight=\"").append(num(h.altoFila / 20.0)).append("\"/>");
        if (!h.columnas.isEmpty()) {
            s.append("<cols>");
            for (Xls.Columna c : h.columnas) {
                s.append("<col min=\"").append(c.desde + 1).append("\" max=\"").append(Math.min(c.hasta, 16383) + 1)
                    .append("\" width=\"").append(num(c.ancho / 256.0)).append("\" customWidth=\"1\"");
                if (c.xf > 0 && c.xf < x.xfs.size() && c.xf != 15) s.append(" style=\"").append(c.xf).append('"');
                if (c.oculta) s.append(" hidden=\"1\"");
                s.append("/>");
            }
            s.append("</cols>");
        }
        s.append("<sheetData>");
        for (Map.Entry<Integer, Xls.Fila> e : h.filas.entrySet()) {
            int r = e.getKey();
            Xls.Fila f = e.getValue();
            if (r > 1048575) continue;
            s.append("<row r=\"").append(r + 1).append('"');
            if (f.alto >= 0 && (f.altoFijo || f.alto != h.altoFila)) s.append(" ht=\"").append(num(f.alto / 20.0)).append("\" customHeight=\"1\"");
            if (f.oculta) s.append(" hidden=\"1\"");
            s.append('>');
            for (Map.Entry<Integer, Xls.Celda> ec : f.celdas.entrySet()) {
                int c = ec.getKey();
                if (c > 16383) continue;
                Xls.Celda ce = ec.getValue();
                s.append("<c r=\"").append(ref(r, c)).append('"');
                if (ce.xf > 0 && ce.xf < x.xfs.size()) s.append(" s=\"").append(ce.xf).append('"');
                switch (ce.tipo) {
                    case 'n':
                        if (Double.isNaN(ce.num) || Double.isInfinite(ce.num)) s.append(" t=\"e\"><v>#NUM!</v></c>");
                        else s.append("><v>").append(num(ce.num)).append("</v></c>");
                        break;
                    case 's': s.append(" t=\"s\"><v>").append(texto(ce.txt)).append("</v></c>"); break;
                    case 'b': s.append(" t=\"b\"><v>").append(ce.num != 0 ? 1 : 0).append("</v></c>"); break;
                    case 'e': s.append(" t=\"e\"><v>").append(esc(ce.txt)).append("</v></c>"); break;
                    default: s.append("/>");
                }
            }
            s.append("</row>");
        }
        s.append("</sheetData>");
        List<int[]> comb = new ArrayList<>();
        for (int[] m : h.combinadas) if ((m[0] != m[1] || m[2] != m[3]) && m[1] <= 1048575 && m[3] <= 16383) comb.add(m);
        if (!comb.isEmpty()) {
            s.append("<mergeCells count=\"").append(comb.size()).append("\">");
            for (int[] m : comb) s.append("<mergeCell ref=\"").append(ref(m[0], m[2])).append(':').append(ref(m[1], m[3])).append("\"/>");
            s.append("</mergeCells>");
        }
        s.append("<pageMargins left=\"0.75\" right=\"0.75\" top=\"1\" bottom=\"1\" header=\"0.5\" footer=\"0.5\"/>");
        s.append("</worksheet>");
        return s;
    }

    private int texto(String t) {
        if (t == null) t = "";
        usosTexto++;
        Integer i = textos.get(t);
        if (i == null) textos.put(t, i = textos.size());
        return i;
    }

    // ---------------------------------------------------------------- estilos

    private StringBuilder estilos() {
        // Formatos de número: los que vienen en el archivo se renumeran desde 164 (los primeros son de Excel).
        Map<Integer, Integer> idFormato = new HashMap<>();
        StringBuilder fmts = new StringBuilder();
        int sig = 164, cuenta = 0;
        for (Map.Entry<Integer, String> e : x.formatos.entrySet()) {
            int id = e.getKey() < 164 && e.getValue().equals(INTEGRADOS.get(e.getKey())) ? e.getKey() : sig++;
            idFormato.put(e.getKey(), id);
            if (id >= 164) {
                fmts.append("<numFmt numFmtId=\"").append(id).append("\" formatCode=\"").append(esc(e.getValue())).append("\"/>");
                cuenta++;
            }
        }

        StringBuilder s = new StringBuilder(CABECERA).append("<styleSheet xmlns=\"").append(NS).append("\">");
        if (cuenta > 0) s.append("<numFmts count=\"").append(cuenta).append("\">").append(fmts).append("</numFmts>");

        List<Xls.Fuente> fuentes = x.fuentes.isEmpty() ? java.util.Collections.singletonList(new Xls.Fuente()) : x.fuentes;
        s.append("<fonts count=\"").append(fuentes.size()).append("\">");
        for (Xls.Fuente f : fuentes) {
            s.append("<font>");
            if (f.negrita) s.append("<b/>");
            if (f.cursiva) s.append("<i/>");
            if (f.tachada) s.append("<strike/>");
            if (f.subrayado != 0) {
                String u = f.subrayado == 2 ? "double" : f.subrayado == 0x21 ? "singleAccounting" : f.subrayado == 0x22 ? "doubleAccounting" : "single";
                s.append(u.equals("single") ? "<u/>" : "<u val=\"" + u + "\"/>");
            }
            if (f.escape == 1) s.append("<vertAlign val=\"superscript\"/>");
            else if (f.escape == 2) s.append("<vertAlign val=\"subscript\"/>");
            s.append("<sz val=\"").append(num(f.tam)).append("\"/>");
            int c = x.color(f.color);
            if (c >= 0) s.append("<color rgb=\"").append(argb(c)).append("\"/>");
            s.append("<name val=\"").append(esc(f.nombre)).append("\"/>");
            int fam = f.familia >> 4;
            if (f.familia >= 0 && f.familia <= 5) fam = f.familia;
            if (fam > 0) s.append("<family val=\"").append(fam).append("\"/>");
            s.append("</font>");
        }
        s.append("</fonts>");

        // Rellenos y bordes se deduplican; los dos primeros rellenos son obligatorios.
        Map<String, Integer> rellenos = new LinkedHashMap<>();
        rellenos.put("<fill><patternFill patternType=\"none\"/></fill>", 0);
        rellenos.put("<fill><patternFill patternType=\"gray125\"/></fill>", 1);
        Map<String, Integer> bordes = new LinkedHashMap<>();
        bordes.put("<border><left/><right/><top/><bottom/><diagonal/></border>", 0);

        StringBuilder xfs = new StringBuilder();
        List<Xls.Xf> lista = x.xfs.isEmpty() ? java.util.Collections.singletonList(new Xls.Xf()) : x.xfs;
        for (Xls.Xf f : lista) {
            int fuente = f.fuente >= 4 ? f.fuente - 1 : f.fuente;  // el índice 4 no existe en BIFF
            if (fuente < 0 || fuente >= fuentes.size()) fuente = 0;
            Integer fmt = idFormato.get(f.formato);
            int formato = fmt != null ? fmt : (f.formato < 164 && INTEGRADOS.containsKey(f.formato) ? f.formato : 0);
            int relleno = indice(rellenos, relleno(f));
            int borde = indice(bordes, "<border>" + lado("left", f.bordeIzq, f.colorIzq) + lado("right", f.bordeDer, f.colorDer)
                + lado("top", f.bordeArr, f.colorArr) + lado("bottom", f.bordeAba, f.colorAba) + "<diagonal/></border>");
            xfs.append("<xf numFmtId=\"").append(formato).append("\" fontId=\"").append(fuente).append("\" fillId=\"").append(relleno)
                .append("\" borderId=\"").append(borde).append("\" xfId=\"0\"");
            if (formato != 0) xfs.append(" applyNumberFormat=\"1\"");
            if (fuente != 0) xfs.append(" applyFont=\"1\"");
            if (relleno != 0) xfs.append(" applyFill=\"1\"");
            if (borde != 0) xfs.append(" applyBorder=\"1\"");
            StringBuilder al = new StringBuilder();
            if (f.horizontal > 0 && f.horizontal < HORIZ.length) al.append(" horizontal=\"").append(HORIZ[f.horizontal]).append('"');
            if (f.vertical != 2 && f.vertical < VERT.length) al.append(" vertical=\"").append(VERT[f.vertical]).append('"');
            if (f.rotacion != 0) al.append(" textRotation=\"").append(f.rotacion).append('"');
            if (f.ajustar) al.append(" wrapText=\"1\"");
            if (f.sangria != 0) al.append(" indent=\"").append(f.sangria).append('"');
            if (f.reducir) al.append(" shrinkToFit=\"1\"");
            boolean prot = f.proteccion != 1;
            if (al.length() > 0) xfs.append(" applyAlignment=\"1\"");
            if (prot) xfs.append(" applyProtection=\"1\"");
            if (al.length() == 0 && !prot) { xfs.append("/>"); continue; }
            xfs.append('>');
            if (al.length() > 0) xfs.append("<alignment").append(al).append("/>");
            if (prot) xfs.append("<protection locked=\"").append(f.proteccion & 1).append("\" hidden=\"").append((f.proteccion >> 1) & 1).append("\"/>");
            xfs.append("</xf>");
        }
        s.append("<fills count=\"").append(rellenos.size()).append("\">");
        for (String r : rellenos.keySet()) s.append(r);
        s.append("</fills><borders count=\"").append(bordes.size()).append("\">");
        for (String b : bordes.keySet()) s.append(b);
        s.append("</borders>");
        s.append("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>");
        s.append("<cellXfs count=\"").append(lista.size()).append("\">").append(xfs).append("</cellXfs>");
        s.append("<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>");
        s.append("</styleSheet>");
        return s;
    }

    private String relleno(Xls.Xf f) {
        if (f.patron <= 0 || f.patron >= PATRONES.length) return "<fill><patternFill patternType=\"none\"/></fill>";
        StringBuilder r = new StringBuilder("<fill><patternFill patternType=\"").append(PATRONES[f.patron]).append("\">");
        int fg = x.color(f.colorFrente), bg = x.color(f.colorFondo);
        r.append(fg >= 0 ? "<fgColor rgb=\"" + argb(fg) + "\"/>" : "<fgColor indexed=\"64\"/>");
        r.append(bg >= 0 ? "<bgColor rgb=\"" + argb(bg) + "\"/>" : "<bgColor indexed=\"64\"/>");
        return r.append("</patternFill></fill>").toString();
    }

    private String lado(String nombre, int estilo, int icv) {
        if (estilo <= 0 || estilo >= BORDES.length) return "<" + nombre + "/>";
        int c = x.color(icv);
        return "<" + nombre + " style=\"" + BORDES[estilo] + "\">" + (c >= 0 ? "<color rgb=\"" + argb(c) + "\"/>" : "<color auto=\"1\"/>") + "</" + nombre + ">";
    }

    private static int indice(Map<String, Integer> m, String k) {
        Integer i = m.get(k);
        if (i == null) m.put(k, i = m.size());
        return i;
    }

    // ---------------------------------------------------------------- utilidades

    private static String nombreHoja(String n, int i, List<String> usados) {
        if (n == null) n = "";
        n = n.replaceAll("[\\\\/?*\\[\\]:]", "_").trim();
        if (n.startsWith("'")) n = n.substring(1);
        if (n.endsWith("'")) n = n.substring(0, n.length() - 1);
        if (n.length() > 31) n = n.substring(0, 31);
        if (n.isEmpty()) n = "Hoja" + (i + 1);
        String base = n;
        for (int k = 2; contiene(usados, n); k++) {
            String suf = " (" + k + ")";
            n = (base.length() + suf.length() > 31 ? base.substring(0, 31 - suf.length()) : base) + suf;
        }
        usados.add(n);
        return n;
    }

    private static boolean contiene(List<String> l, String n) {
        for (String s : l) if (s.equalsIgnoreCase(n)) return true;
        return false;
    }

    static String ref(int fila, int col) {
        StringBuilder c = new StringBuilder();
        for (int k = col + 1; k > 0; k = (k - 1) / 26) c.insert(0, (char) ('A' + (k - 1) % 26));
        return c.append(fila + 1).toString();
    }

    private static String num(double v) {
        if (v == Math.rint(v) && Math.abs(v) < 1e15) return Long.toString((long) v);
        String s = Double.toString(v);
        if (s.contains("E")) s = new java.math.BigDecimal(v).round(java.math.MathContext.DECIMAL64).stripTrailingZeros().toPlainString();
        return s;
    }

    private static String argb(int rgb) { return String.format("FF%06X", rgb & 0xFFFFFF); }

    static String esc(String t) {
        StringBuilder b = new StringBuilder(t.length() + 16);
        for (int i = 0; i < t.length(); i++) {
            char c = t.charAt(i);
            switch (c) {
                case '&': b.append("&amp;"); break;
                case '<': b.append("&lt;"); break;
                case '>': b.append("&gt;"); break;
                case '"': b.append("&quot;"); break;
                default:
                    if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') b.append(String.format("_x%04X_", (int) c));
                    else if (c == 0xFFFE || c == 0xFFFF) break;
                    else if (Character.isSurrogate(c) && !(Character.isHighSurrogate(c) && i + 1 < t.length() && Character.isLowSurrogate(t.charAt(i + 1)))
                        && !(Character.isLowSurrogate(c) && i > 0 && Character.isHighSurrogate(t.charAt(i - 1)))) break;
                    else b.append(c);
            }
        }
        return b.toString();
    }

    private static void poner(ZipOutputStream z, String nombre, CharSequence contenido) throws IOException {
        z.putNextEntry(new ZipEntry(nombre));
        z.write(contenido.toString().getBytes(StandardCharsets.UTF_8));
        z.closeEntry();
    }

    private static final String[] HORIZ = {"general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"};
    private static final String[] VERT = {"top", "center", "bottom", "justify", "distributed"};
    private static final String[] BORDES = {"none", "thin", "medium", "dashed", "dotted", "thick", "double", "hair",
        "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"};
    private static final String[] PATRONES = {"none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical",
        "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid",
        "lightTrellis", "gray125", "gray0625"};

    /** Formatos de número que Excel trae incorporados (los demás se escriben en el archivo). */
    private static final Map<Integer, String> INTEGRADOS = new HashMap<>();
    static {
        String[] f = {"General", "0", "0.00", "#,##0", "#,##0.00", null, null, null, null, "0%", "0.00%", "0.00E+00", "# ?/?", "# ??/??",
            "m/d/yy", "d-mmm-yy", "d-mmm", "mmm-yy", "h:mm AM/PM", "h:mm:ss AM/PM", "h:mm", "h:mm:ss", "m/d/yy h:mm"};
        for (int i = 0; i < f.length; i++) INTEGRADOS.put(i, f[i]);
        String[] g = {"#,##0 ;(#,##0)", "#,##0 ;[Red](#,##0)", "#,##0.00;(#,##0.00)", "#,##0.00;[Red](#,##0.00)", null, null, null, null,
            "mm:ss", "[h]:mm:ss", "mmss.0", "##0.0E+0", "@"};
        for (int i = 0; i < g.length; i++) INTEGRADOS.put(37 + i, g[i]);
    }
}
