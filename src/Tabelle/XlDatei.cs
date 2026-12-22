using System.IO;
using ClosedXML.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace WomOffice.Tabelle;

/// <summary>Schreibt eine Arbeitsmappe sicher auf die Platte (ohne WPF, damit es sich auch auf dem Mac testen lässt).</summary>
public static class XlDatei
{
    /// <summary>
    /// Erst komplett in den Speicher, dann über eine Zwischendatei. Nie wb.SaveAs(Zwischendatei): ClosedXML merkt sich den
    /// Dateinamen als Quelle für das nächste Speichern – die ist nach dem Umbenennen weg, und ab da schlägt jedes Speichern fehl.
    /// </summary>
    public static void Speichern(XLWorkbook wb, string path)
    {
        var ms = new MemoryStream();   // nicht schließen: ClosedXML liest später daraus
        wb.SaveAs(ms);
        var daten = ms.ToArray();
        if (Path.GetExtension(path).Equals(".xlsx", StringComparison.OrdinalIgnoreCase)) daten = OhneMakros(daten);
        var tmp = path + ".wom-tmp";
        File.WriteAllBytes(tmp, daten);
        File.Move(tmp, path, true);
    }

    /// <summary>Aus einer .xlsm geöffnet und als .xlsx gespeichert: Dateityp umstellen, sonst weigert sich Excel, die Datei zu öffnen.</summary>
    static byte[] OhneMakros(byte[] daten)
    {
        using var ms = new MemoryStream();
        ms.Write(daten);
        using (var doc = SpreadsheetDocument.Open(ms, true))
        {
            if (doc.DocumentType == SpreadsheetDocumentType.Workbook) return daten;
            if (doc.WorkbookPart?.VbaProjectPart is { } vba) doc.WorkbookPart.DeletePart(vba);
            doc.ChangeDocumentType(SpreadsheetDocumentType.Workbook);
        }
        return ms.ToArray();
    }
}
