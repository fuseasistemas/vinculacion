using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Drawing;
using System.Drawing.Imaging;
using PdfSharp.Pdf;
using PdfSharp.Drawing;

class Program
{
    static int Main(string[] args)
    {
        // Entradas
        string txtPath = @"c:\ORAWIN98\scan_orden\bono.txt";
        string carpetaOrigen = Path.GetDirectoryName(txtPath) ?? @"c:\ORAWIN98\scan_orden";

        // Destinos
        string destinoRaiz = @"c:\Dropbox";                           // raíz clasificada
        string destinoBonosLocal = @"c:\Dropbox\ordenes_medicas";     // plano por sector
        string destinoBonosRedRaiz = @"\\10.0.0.25\ordenes_medicas";  // plano por sector (red)
        string destinoFacturacionRaiz = @"c:\ordenes_facturacion";    // estructura completa local
        string destinoFacturacionRedRaiz = @"\\10.0.0.25\facturacion";// estructura completa red

        // LOGS
        string logDir = Path.Combine(destinoRaiz, "logs");
        string logPath = Path.Combine(logDir, "procesos.txt");

        // Control de temporales
        string tempPdfGenerado = null;

        try
        {
            if (!File.Exists(txtPath))
                throw new FileNotFoundException($"No se encontró el archivo de texto: {txtPath}");

            // ---------- 1) Leer datos del TXT (antes de tocar ticket) ----------
            var datos = LeerClaveValor(txtPath);
            string sector = GetCampoObligatorio(datos, "sector");
            string obraSocial = GetCampoObligatorioMulti(datos, "obra social", "obra_social");
            string plan = GetCampoObligatorioMulti(datos, "plan", "plan_social");
            string fechaStr = GetCampoObligatorio(datos, "fecha"); // dd/MM/yyyy
            string bonoValor = GetCampoObligatorio(datos, "bono");  // base nombre

            var culturaAR = new CultureInfo("es-AR");
            if (!DateTime.TryParseExact(fechaStr.Trim(), "dd/MM/yyyy", culturaAR,
                                        DateTimeStyles.None, out DateTime fecha))
                throw new FormatException($"La fecha '{fechaStr}' no tiene formato dd/MM/yyyy.");

            // ---------- 2) Preparar carpetas destino ----------
            string sectorFolder = SanitizeFolderName(sector);
            string obraSocialFolder = SanitizeFolderName(obraSocial);
            string planFolder = SanitizeFolderName(plan);
            string bonoFolder = SanitizeFolderName(bonoValor);
            string yyyyFolder = fecha.ToString("yyyy");
            string mmFolder = fecha.ToString("MM");

            // Estructura completa con subcarpeta <bono>
            string destinoClasificadoDir = Path.Combine(destinoRaiz, sectorFolder, obraSocialFolder, planFolder, yyyyFolder, mmFolder, bonoFolder);
            string destinoFacturacionDir = Path.Combine(destinoFacturacionRaiz, sectorFolder, obraSocialFolder, planFolder, yyyyFolder, mmFolder, bonoFolder);
            string destinoFacturacionRedDir = Path.Combine(destinoFacturacionRedRaiz, sectorFolder, obraSocialFolder, planFolder, yyyyFolder, mmFolder, bonoFolder);
            string destinoBonosLocalSectorDir = Path.Combine(destinoBonosLocal, sectorFolder); // plano con sector

            // Asegurar locales
            Directory.CreateDirectory(destinoClasificadoDir);
            Directory.CreateDirectory(destinoFacturacionDir);
            Directory.CreateDirectory(destinoBonosLocalSectorDir);
            // Rutas de red se crean on-demand en TryCopyToPath

            // ---------- 3) Copiar ticketprac.pdf a todas las rutas como <bono>_b.pdf y borrar el original ----------
            string ticketSrc = Path.Combine(carpetaOrigen, "ticketprac.pdf");
            int okTicket = 0;
            string tErr1 = null, tErr2 = null, tErr3 = null, tErr4 = null, tErr5 = null;
            bool tr1 = false, tr2 = false, tr3 = false, tr4 = false, tr5 = false;

            if (File.Exists(ticketSrc))
            {
                string nombreArchivoTicket = $"{SanitizeFileName(bonoValor)}_b.pdf";

                string tDest1 = Path.Combine(destinoClasificadoDir, nombreArchivoTicket);                      // Dropbox estructura
                string tDest2 = Path.Combine(destinoFacturacionDir, nombreArchivoTicket);                      // Local facturación estructura
                string tDest3 = Path.Combine(destinoBonosLocalSectorDir, nombreArchivoTicket);                      // Dropbox plano/sector
                string tDest4 = Path.Combine(destinoBonosRedRaiz, sectorFolder, nombreArchivoTicket);               // Red plano/sector
                string tDest5 = Path.Combine(destinoFacturacionRedDir, nombreArchivoTicket);                      // Red estructura

                tr1 = TryCopyToPath(ticketSrc, tDest1, out tErr1);
                tr2 = TryCopyToPath(ticketSrc, tDest2, out tErr2);
                tr3 = TryCopyToPath(ticketSrc, tDest3, out tErr3);
                tr4 = TryCopyToPath(ticketSrc, tDest4, out tErr4);
                tr5 = TryCopyToPath(ticketSrc, tDest5, out tErr5);

                if (tr1) { Console.WriteLine("Ticket OK  -> " + tDest1); okTicket++; } else { Console.Error.WriteLine("Ticket FALLÓ -> " + tDest1 + " | " + tErr1); }
                if (tr2) { Console.WriteLine("Ticket OK  -> " + tDest2); okTicket++; } else { Console.Error.WriteLine("Ticket FALLÓ -> " + tDest2 + " | " + tErr2); }
                if (tr3) { Console.WriteLine("Ticket OK  -> " + tDest3); okTicket++; } else { Console.Error.WriteLine("Ticket FALLÓ -> " + tDest3 + " | " + tErr3); }
                if (tr4) { Console.WriteLine("Ticket OK  -> " + tDest4); okTicket++; } else { Console.Error.WriteLine("Ticket FALLÓ -> " + tDest4 + " | " + tErr4); }
                if (tr5) { Console.WriteLine("Ticket OK  -> " + tDest5); okTicket++; } else { Console.Error.WriteLine("Ticket FALLÓ -> " + tDest5 + " | " + tErr5); }

                try { File.Delete(ticketSrc); Console.WriteLine("Ticket borrado: " + ticketSrc); }
                catch (Exception delEx) { Console.Error.WriteLine("No se pudo borrar ticket: " + delEx.Message); }
            }
            else
            {
                Console.Error.WriteLine("Advertencia: no se encontró ticket: " + ticketSrc);
            }

            // ---------- 4) Detectar archivo de ORDEN principal (excluyendo ticket y TXT) ----------
            string archivoOrigen = FindSourceFile(carpetaOrigen, txtPath, ticketSrc);
            if (archivoOrigen == null)
                throw new FileNotFoundException($"No se encontró archivo de orden en {carpetaOrigen} (se excluyeron bono.txt y ticketprac.pdf).");

            // ---------- 5) Si el origen es imagen -> convertir a PDF; si ya es PDF -> usar tal cual ----------
            string ext = Path.GetExtension(archivoOrigen).ToLowerInvariant();
            string pdfParaCopiar;

            if (ext == ".pdf")
            {
                pdfParaCopiar = archivoOrigen; // usar PDF original
            }
            else if (EsExtensionDeImagen(ext))
            {
                tempPdfGenerado = Path.Combine(Path.GetTempPath(), $"img2pdf_{Guid.NewGuid():N}.pdf");
                ConvertirImagenA_Pdf(archivoOrigen, tempPdfGenerado);
                pdfParaCopiar = tempPdfGenerado;
            }
            else
            {
                throw new NotSupportedException($"Tipo de archivo no soportado para conversión: {ext}. " +
                    "Soportados: PDF, JPG, JPEG, PNG, BMP, GIF, TIF, TIFF.");
            }

            // ---------- 6) Copias del documento principal ----------
            string nombreArchivoPdf = $"{SanitizeFileName(bonoValor)}_o.pdf"; // <bono>_o.pdf

            string destinoClasificado = Path.Combine(destinoClasificadoDir, nombreArchivoPdf);                 // Dropbox estructura
            string destinoFacturacion = Path.Combine(destinoFacturacionDir, nombreArchivoPdf);                 // Local facturación estructura
            string destinoLocalBono = Path.Combine(destinoBonosLocalSectorDir, nombreArchivoPdf);                 // Dropbox plano/sector
            string destinoRedBono = Path.Combine(destinoBonosRedRaiz, sectorFolder, nombreArchivoPdf);         // Red plano/sector
            string destinoFacturacionRed = Path.Combine(destinoFacturacionRedDir, nombreArchivoPdf);                 // Red estructura

            int ok = 0;
            string err1, err2, err3, err4, err5;
            bool r1 = TryCopyToPath(pdfParaCopiar, destinoClasificado, out err1);
            bool r4 = TryCopyToPath(pdfParaCopiar, destinoFacturacion, out err4);
            bool r2 = TryCopyToPath(pdfParaCopiar, destinoLocalBono, out err2);
            bool r3 = TryCopyToPath(pdfParaCopiar, destinoRedBono, out err3);
            bool r5 = TryCopyToPath(pdfParaCopiar, destinoFacturacionRed, out err5);

            if (r1) { Console.WriteLine("OK  -> " + destinoClasificado); ok++; } else { Console.Error.WriteLine("FALLÓ -> " + destinoClasificado + " | " + err1); }
            if (r4) { Console.WriteLine("OK  -> " + destinoFacturacion); ok++; } else { Console.Error.WriteLine("FALLÓ -> " + destinoFacturacion + " | " + err4); }
            if (r2) { Console.WriteLine("OK  -> " + destinoLocalBono); ok++; } else { Console.Error.WriteLine("FALLÓ -> " + destinoLocalBono + " | " + err2); }
            if (r3) { Console.WriteLine("OK  -> " + destinoRedBono); ok++; } else { Console.Error.WriteLine("FALLÓ -> " + destinoRedBono + " | " + err3); }
            if (r5) { Console.WriteLine("OK  -> " + destinoFacturacionRed); ok++; } else { Console.Error.WriteLine("FALLÓ -> " + destinoFacturacionRed + " | " + err5); }

            Console.WriteLine("Archivo de ORDEN: " + archivoOrigen);
            Console.WriteLine($"Copias ticket: {okTicket}/5");
            Console.WriteLine($"Copias exitosas (principal): {ok}/5");

            // ---------- 7) LOG ----------
            var sb = new StringBuilder();
            sb.AppendLine(new string('=', 70));
            sb.AppendLine($"Fecha: {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
            sb.AppendLine($"Bono: {bonoValor}");
            sb.AppendLine($"Sector: {sector}");
            sb.AppendLine($"Fuente (orden): {archivoOrigen}");

            // Ticket
            sb.AppendLine("-- TicketPrac --");
            if (File.Exists(ticketSrc)) // ya fue borrado si existía; dejamos el estado que vimos arriba:
                sb.AppendLine("Ticket: procesado (ver consola).");
            else
            {
                sb.AppendLine($"Ticket 1 (Dropbox):        {(tr1 ? "OK" : "FALLÓ")}{(tr1 ? "" : $" | {tErr1}")}");
                sb.AppendLine($"Ticket 2 (Fact. Local):    {(tr2 ? "OK" : "FALLÓ")}{(tr2 ? "" : $" | {tErr2}")}");
                sb.AppendLine($"Ticket 3 (Ord.Méd Local):  {(tr3 ? "OK" : "FALLÓ")}{(tr3 ? "" : $" | {tErr3}")}");
                sb.AppendLine($"Ticket 4 (Ord.Méd Red):    {(tr4 ? "OK" : "FALLÓ")}{(tr4 ? "" : $" | {tErr4}")}");
                sb.AppendLine($"Ticket 5 (Fact. Red):      {(tr5 ? "OK" : "FALLÓ")}{(tr5 ? "" : $" | {tErr5}")}");
                sb.AppendLine($"Copias ticket: {okTicket}/5");
            }

            // Principal
            sb.AppendLine("-- Documento Principal --");
            sb.AppendLine($"Destino 1 (Dropbox):        {(r1 ? "OK" : "FALLÓ")} | {destinoClasificado}{(r1 ? "" : $" | {err1}")}");
            sb.AppendLine($"Destino 2 (Fact. Local):    {(r4 ? "OK" : "FALLÓ")} | {destinoFacturacion}{(r4 ? "" : $" | {err4}")}");
            sb.AppendLine($"Destino 3 (Ord.Méd Local):  {(r2 ? "OK" : "FALLÓ")} | {destinoLocalBono}{(r2 ? "" : $" | {err2}")}");
            sb.AppendLine($"Destino 4 (Ord.Méd Red):    {(r3 ? "OK" : "FALLÓ")} | {destinoRedBono}{(r3 ? "" : $" | {err3}")}");
            sb.AppendLine($"Destino 5 (Fact. Red):      {(r5 ? "OK" : "FALLÓ")} | {destinoFacturacionRed}{(r5 ? "" : $" | {err5}")}");
            sb.AppendLine($"Exitosas (principal): {ok}/5");
            AppendLogSafe(logPath, sb.ToString());

            return ok > 0 || okTicket > 0 ? 0 : 2;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Error: " + ex.Message);
            AppendLogSafe(logPath, $"[ERROR] {DateTime.Now:yyyy-MM-dd HH:mm:ss} | {ex.Message}");
            return 2;
        }
        finally
        {
            if (!string.IsNullOrEmpty(tempPdfGenerado))
            {
                try { if (File.Exists(tempPdfGenerado)) File.Delete(tempPdfGenerado); } catch { }
            }
            try
            {
                VaciarCarpeta(carpetaOrigen);
                Console.WriteLine($"Carpeta vaciada: {carpetaOrigen}");
                AppendLogSafe(logPath, $"[CLEAN] {DateTime.Now:yyyy-MM-dd HH:mm:ss} | Carpeta vaciada: {carpetaOrigen}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"No se pudo vaciar '{carpetaOrigen}': {ex.Message}");
                AppendLogSafe(logPath, $"[CLEAN-FAIL] {DateTime.Now:yyyy-MM-dd HH:mm:ss} | {carpetaOrigen} | {ex.Message}");
            }
        }
    }

    // ---------- Vaciar carpeta (borra archivos y subcarpetas) ----------
    static void VaciarCarpeta(string folder)
    {
        if (!Directory.Exists(folder)) return;

        foreach (var file in Directory.GetFiles(folder, "*", SearchOption.TopDirectoryOnly))
        {
            try
            {
                var attr = File.GetAttributes(file);
                if ((attr & FileAttributes.ReadOnly) != 0)
                    File.SetAttributes(file, attr & ~FileAttributes.ReadOnly);
                File.Delete(file);
            }
            catch { }
        }
        foreach (var dir in Directory.GetDirectories(folder, "*", SearchOption.TopDirectoryOnly))
        {
            try { Directory.Delete(dir, true); } catch { }
        }
    }

    // ---------- Helpers de copia con tolerancia ----------
    static bool TryCopyToPath(string sourcePath, string destPath, out string error)
    {
        try
        {
            var dir = Path.GetDirectoryName(destPath);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            File.Copy(sourcePath, destPath, overwrite: true);
            error = null;
            return true;
        }
        catch (Exception ex) { error = ex.Message; return false; }
    }

    // ---------- Conversión de imagen a PDF ----------
    static void ConvertirImagenA_Pdf(string imagePath, string pdfPath)
    {
        using (var doc = new PdfDocument())
        using (var img = Image.FromFile(imagePath))
        {
            if (ImageFormat.Tiff.Equals(img.RawFormat))
            {
                var dim = new FrameDimension(img.FrameDimensionsList[0]);
                int frames = img.GetFrameCount(dim);
                for (int i = 0; i < frames; i++)
                {
                    img.SelectActiveFrame(dim, i);
                    using (var ms = new MemoryStream())
                    {
                        img.Save(ms, ImageFormat.Png); ms.Position = 0;
                        using (var ximg = XImage.FromStream(ms))
                            CrearPaginaConImagen(doc, ximg, img.HorizontalResolution, img.VerticalResolution);
                    }
                }
            }
            else
            {
                using (var ms = new MemoryStream())
                {
                    img.Save(ms, ImageFormat.Png); ms.Position = 0;
                    using (var ximg = XImage.FromStream(ms))
                        CrearPaginaConImagen(doc, ximg, img.HorizontalResolution, img.VerticalResolution);
                }
            }
            doc.Save(pdfPath);
        }
    }

    static void CrearPaginaConImagen(PdfDocument doc, XImage ximg, float dpiX, float dpiY)
    {
        double widthInPoints = ximg.PixelWidth / (dpiX > 0 ? dpiX : 96.0) * 72.0;
        double heightInPoints = ximg.PixelHeight / (dpiY > 0 ? dpiY : 96.0) * 72.0;

        var page = doc.AddPage();
        page.Width = widthInPoints;
        page.Height = heightInPoints;

        using (var gfx = XGraphics.FromPdfPage(page))
        {
            gfx.DrawImage(ximg, 0, 0, page.Width, page.Height);
        }
    }

    static bool EsExtensionDeImagen(string ext)
    {
        return ext == ".jpg" || ext == ".jpeg" || ext == ".png" || ext == ".bmp" ||
               ext == ".gif" || ext == ".tif" || ext == ".tiff";
    }

    // ---------- Utilidades varias ----------
    // Nueva versión: permite excluir rutas exactas y siempre ignora ticketprac.pdf y temporales
    static string FindSourceFile(string folder, params string[] excludeExactPaths)
    {
        var excludes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (excludeExactPaths != null)
            foreach (var p in excludeExactPaths.Where(p => !string.IsNullOrEmpty(p)))
                excludes.Add(Path.GetFullPath(p));

        var files = Directory.GetFiles(folder);
        var candidates = files
            .Where(f =>
            {
                string full = Path.GetFullPath(f);
                if (excludes.Contains(full)) return false;

                string fname = Path.GetFileName(f);
                string ext = Path.GetExtension(f).ToLowerInvariant();

                if (fname.Equals("ticketprac.pdf", StringComparison.OrdinalIgnoreCase)) return false; // clave del bug
                if (ext == ".txt" || ext == ".log" || ext == ".tmp") return false;
                if (fname.StartsWith("~$")) return false;

                return true;
            })
            .OrderByDescending(f => File.GetLastWriteTime(f))
            .ToList();

        return candidates.FirstOrDefault();
    }

    static Dictionary<string, string> LeerClaveValor(string path)
    {
        var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var lineas = File.ReadAllLines(path, new UTF8Encoding(true)); // tolera BOM

        foreach (var raw in lineas)
        {
            if (string.IsNullOrWhiteSpace(raw)) continue;

            string linea = raw.Trim();
            int idx = linea.IndexOf(':');
            if (idx <= 0) continue;

            string clave = linea.Substring(0, idx).Trim().Trim('\uFEFF').ToLowerInvariant();
            string valor = linea.Substring(idx + 1).Trim();

            if (!string.IsNullOrEmpty(clave))
                dict[clave] = valor;
        }
        return dict;
    }

    static string GetCampoObligatorio(Dictionary<string, string> datos, string key)
    {
        if (!datos.TryGetValue(key, out var value) || string.IsNullOrWhiteSpace(value))
            throw new InvalidOperationException($"Falta '{key}' en bono.txt");
        return value.Trim();
    }

    static string GetCampoObligatorioMulti(Dictionary<string, string> datos, params string[] keys)
    {
        foreach (var k in keys)
        {
            if (datos.TryGetValue(k, out var v) && !string.IsNullOrWhiteSpace(v))
                return v.Trim();
        }
        throw new InvalidOperationException($"Falta alguno de los campos requeridos: {string.Join(" / ", keys)} en bono.txt");
    }

    static string SanitizeFolderName(string name)
    {
        string invalid = new string(Path.GetInvalidFileNameChars());
        string pattern = $"[{Regex.Escape(invalid)}]";
        string cleaned = Regex.Replace(name ?? "", pattern, "_");

        string[] reserved = {
            "CON","PRN","AUX","NUL","COM1","COM2","COM3","COM4","COM5","COM6","COM7","COM8","COM9",
            "LPT1","LPT2","LPT3","LPT4","LPT5","LPT6","LPT7","LPT8","LPT9"
        };
        foreach (var r in reserved)
            if (string.Equals(cleaned, r, StringComparison.OrdinalIgnoreCase))
                cleaned = "_" + cleaned;

        return string.IsNullOrWhiteSpace(cleaned) ? "_" : cleaned.Trim().TrimEnd('.');
    }

    static string SanitizeFileName(string name)
    {
        string invalid = new string(Path.GetInvalidFileNameChars());
        string cleaned = Regex.Replace(name ?? "", $"[{Regex.Escape(invalid)}]", "_");
        cleaned = Regex.Replace(cleaned, @"\s+", "_");
        return string.IsNullOrWhiteSpace(cleaned) ? "bono" : cleaned.Trim().TrimEnd('.');
    }

    static void AppendLogSafe(string path, string text)
    {
        try
        {
            var dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            File.AppendAllText(path, text + Environment.NewLine, Encoding.UTF8);
        }
        catch { }
    }
}

