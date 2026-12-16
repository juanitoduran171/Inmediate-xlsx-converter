package ec.net.blue.convertidor;

import java.io.FileOutputStream;
import java.nio.file.Files;
import java.nio.file.Paths;

/** Prueba en la PC: java ... Prueba entrada.xls salida.xlsx */
public class Prueba {
    public static void main(String[] a) throws Exception {
        Xls x = Xls.leer(Files.readAllBytes(Paths.get(a[0])));
        try (FileOutputStream o = new FileOutputStream(a[1])) { Xlsx.escribir(x, o); }
        System.out.println("hojas=" + x.hojas.size() + " fuentes=" + x.fuentes.size() + " xfs=" + x.xfs.size() + " formatos=" + x.formatos);
    }
}
