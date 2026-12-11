using PDFiumSharp;
using PDFiumSharp.Enums;
using PDFiumSharp.Types;
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Collections.Generic;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace DHLabel
{

/// <summary>
/// Etikettenformat des PDFs. Der Wert wird als Einstellung "labelType" gespeichert.
/// </summary>
public enum LabelFormat
{
    /// <summary>Format anhand des PDF-Inhalts automatisch erkennen.</summary>
    Auto   = 0,
    /// <summary>DHL (Privat-, Retoure- oder Business-Label).</summary>
    Dhl    = 1,
    /// <summary>Hermes-Paketschein.</summary>
    Hermes = 2,
    /// <summary>Amazon-Rücksendeetikett (Browser-Ausdruck des Rücksendezentrums).</summary>
    Amazon = 3,
    /// <summary>Deutsche-Post-Internetmarke (A4-PDF mit einer oder mehreren Marken).</summary>
    Briefmarke = 4
}

/// <summary>
/// Rendert, beschneidet und skaliert ein PDF-Versandetikett
/// für die Druckausgabe oder Vorschau.
/// </summary>
public class PdfLabelService
{
    // ------------------------------------------------------------------
    // Konfiguration: alle Maßangaben in Millimetern
    // ------------------------------------------------------------------
    private static class CropSettings
    {
        // Ausschnitt aus der Original-PDF-Seite (Privat-/Retourenlabel, ~A4,
        // Inhalt liegt quer auf der Seite)
        public const double CropXStartMm     =   4.0;
        public const double CropYStartMm     =  23.0;
        public const double CropXEndMm       = 208.0;
        public const double CropYEndMm       = 125.0;

        // Vertikale Bereiche, die nach der 90°-Drehung entfernt werden
        public const double CutAStartMm      =  55.0;
        public const double CutAEndMm        =  60.0;
        public const double CutBStartMm      =  90.0;
        public const double CutBEndMm        = 120.0;

        // Zielhöhen je nach Papierformat
        public const double TargetHeightMm   = 148.0;   // A6 / Einzelblatt
        public const double EndlessHeightMm  = 158.0;   // Endlosetiketten
    }

    /// <summary>
    /// Ausschnitt für DHL-Business-Labels (Geschäftskundenportal). Diese PDFs
    /// sind ca. 105x203mm groß, der Inhalt steht bereits aufrecht und füllt
    /// die Seite fast vollständig – anders als bei Privat-/Retourenlabels
    /// ist daher weder eine Drehung noch das Entfernen von Streifen nötig,
    /// nur ein Wegschneiden des schmalen weißen Rands.
    /// </summary>
    private static class BusinessCropSettings
    {
        public const double CropXStartMm =   2.0;
        public const double CropYStartMm =   3.0;
        public const double CropXEndMm   = 103.0;
        public const double CropYEndMm   = 197.0;

        // Seiten, die schmaler als dieser Wert sind, gelten als Business-Format
        // (zur Unterscheidung von den ~210mm breiten Privat-/Retourenlabels).
        public const double MaxPageWidthMm = 150.0;
    }

    /// <summary>
    /// Ausschnitt für Hermes-Paketscheine (A4-PDF). Der eigentliche Paketschein
    /// liegt quer in der oberen Seitenhälfte (Barcode links, Adresse rechts);
    /// darunter folgen Abtrennlinie und Auftragsbestätigung, die nicht gedruckt
    /// werden sollen. Der Ausschnitt wird wie bei Privatlabels gedreht, es
    /// müssen aber keine Streifen entfernt werden.
    /// </summary>
    private static class HermesCropSettings
    {
        public const double CropXStartMm =  18.0;
        public const double CropYStartMm =  10.0;
        public const double CropXEndMm   = 190.0;
        public const double CropYEndMm   = 134.0;

        // Zielbreite nach der Drehung (100x150-mm-Etikett). Der gedrehte
        // Ausschnitt wird auf diese Breite eingepasst (statt wie bei DHL auf
        // die Höhe gestreckt), damit er nicht breiter als das Etikett wird.
        public const double TargetWidthMm = 100.0;

        // Innenrand rundum (mm). Die Kopfzeile liegt nach der Drehung direkt am
        // Bildrand; im Endlos-Modus wird das Bild zusätzlich um 2,5 mm nach rechts
        // und 2 mm nach oben geschoben (Form1) und der Drucker hat einen nicht
        // bedruckbaren Rand. Mit 5,5 mm bleiben rechts mindestens 3 mm Abstand
        // zur Etikettenkante (5,5 - 2,5), oben 3,5 mm (5,5 - 2,0).
        public const double InnerMarginMm = 5.5;

        // Text, an dem ein Hermes-PDF automatisch erkannt wird.
        public const string DetectionText = "Hermes";
    }

    /// <summary>
    /// Amazon-Rücksendeetikett (Chrome-Ausdruck des Rücksendezentrums, A4). Das
    /// Label ist ein Bild, das um 90° gedreht auf der Seite liegt. Der Ausschnitt
    /// wird bevorzugt aus den Bounds des größten Bildobjekts der Seite bestimmt,
    /// sonst gilt der feste Rahmen. Danach wird gedreht (Text steht aufrecht)
    /// und proportional ins 100x150-Ziel eingepasst, ohne Streifen zu entfernen.
    /// </summary>
    private static class AmazonCropSettings
    {
        // Fester Rahmen (Fallback)
        public const double CropXStartMm =  29.0;
        public const double CropYStartMm =  88.0;
        public const double CropXEndMm   = 168.0;
        public const double CropYEndMm   = 178.0;

        // Sicherheitsrand um die ermittelten Bild-Bounds (mm)
        public const double BoundsPaddingMm = 1.0;

        // Mindestgröße eines Bildobjekts (mm), damit es als Label gilt
        public const double MinImageMm = 40.0;

        public const double TargetWidthMm = 100.0;
        public const double InnerMarginMm = 5.5;

        public const string DetectionUrl = "amazon.de/spr/returns";
        public const string DetectionText1 = "Rücksendeetikett";
        public const string DetectionText2 = "Rücksendungsübersicht";
    }


    /// <summary>
    /// Deutsche-Post-Internetmarke (A4-PDF, eine oder mehrere Marken je Seite). Jede
    /// Marke wird über ihren DataMatrix-Code (quadratisches Bildobjekt) gefunden; der
    /// Ausschnitt (Marke samt Schnittmarken-Kreuzen als Schneidehilfe) ist relativ zur
    /// linken oberen Ecke des Codes festgelegt. Die Marke wird in Originalgröße
    /// (1:1, ungedreht, ohne Skalierung) gedruckt, mehrere Marken im Raster auf
    /// dem 100x150-Etikett, bei Bedarf auf weiteren Druckseiten.
    /// Maße am Beispiel einer 40x35-mm-Marke gemessen: Code 11x11 mm bei x 24,5 / y 15,6;
    /// Schnittkreuze (Mitte) bei x 21,65/61,65 und y 6,05/41,15.
    /// </summary>
    private static class StampCropSettings
    {
        // Ausschnitt relativ zur linken oberen Ecke des DataMatrix (mm): Kreuzmitten
        // (-2,85 / +37,15 und -9,55 / +25,55) plus 2 mm Rand, sodass die Kreuze
        // zu gut zwei Dritteln sichtbar bleiben.
        public const double TileLeftMm   =  -4.85;
        public const double TileTopMm    = -11.55;
        public const double TileRightMm  =  39.15;
        public const double TileBottomMm =  27.55;

        // Zulässige Kantenlänge des DataMatrix-Bildobjekts (mm) und Abweichung von quadratisch.
        public const double MinCodeMm        = 8.0;
        public const double MaxCodeMm        = 20.0;
        public const double SquareTolerance  = 0.15;

        // Raster auf dem Etikett
        public const int    Columns       = 2;
        public const double GapMm         = 1.0;
        public const double InnerMarginMm = 5.5;
        public const double TargetWidthMm = 100.0;
        // Nutzbare Etikettenhöhe (Endlos 150 mm, A6 148 mm) abzüglich Innenrand oben/unten.
        public const double EndlessLabelMm = 150.0;
        public const double A6LabelMm      = 148.0;

        // Fallback ohne DataMatrix: Rand um den sichtbaren Seiteninhalt (mm) und
        // Auflösung der Suche nach dem Inhalt
        public const double FallbackPaddingMm = 1.0;
        public const int    FallbackScanDpi   = 100;

        // Schwellwert (0-255) für die harte Umsetzung auf Schwarz/Weiß
        public const int Threshold = 160;

        // Erkennung: PDF-Titel oder Seitentext
        public const string DetectionTitle = "INTERNETMARKE";
        public static readonly Regex DetectionRegex = new Regex(
            @"\bIM\s+\d\d\.\d\d\.\d\d\s+\d+,\d\d", RegexOptions.CultureInvariant);
    }

    // ------------------------------------------------------------------
    // Öffentliche API
    // ------------------------------------------------------------------

    /// <summary>
    /// Rendert Seite 0 des angegebenen PDFs und liefert eine zugeschnittene,
    /// gedrehte und skalierte Bitmap zurück (bei Briefmarken: erste Druckseite).
    /// Der Aufrufer ist für das Dispose der zurückgegebenen Bitmap verantwortlich.
    /// </summary>
    /// <param name="pdfPath">Pfad zur PDF-Datei.</param>
    /// <param name="dpi">Ziel-Auflösung in DPI (z. B. 203 oder 300).</param>
    /// <param name="scale">Optionaler Skalierungsfaktor (Standard 1,0).</param>
    public Bitmap RenderPdf(string pdfPath, int dpi, float scale = 1.0f)
    {
        return RenderPdfInternal(pdfPath, dpi, scale, false)[0];
    }

    /// <summary>
    /// Wie <see cref="RenderPdf"/>, liefert aber alle Druckseiten. Nur bei Briefmarken
    /// können es mehrere sein (mehr Marken, als auf ein Etikett passen); alle anderen
    /// Formate liefern genau eine Bitmap. Der Aufrufer muss alle Bitmaps disposen.
    /// </summary>
    public List<Bitmap> RenderPdfPages(string pdfPath, int dpi, float scale = 1.0f)
    {
        return new List<Bitmap>(RenderPdfInternal(pdfPath, dpi, scale, true));
    }

    private Bitmap[] RenderPdfInternal(string pdfPath, int dpi, float scale, bool allPages)
    {
        bool endless = DHLabel.Properties.Settings.Default.endless;

        // PDF aus dem Speicher laden statt per Pfad: PDFium bekommt Pfade je nach
        // Plattform in einer ungeeigneten Kodierung (Umlaute) und meldet dann
        // "File not found". Das Byte-Array wird für die Lebensdauer des Dokuments
        // fixiert, da PDFium den Puffer nicht kopiert.
        byte[] pdfData;
        try
        {
            pdfData = File.ReadAllBytes(pdfPath);
        }
        catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
        {
            throw new IOException(string.Format(
                DHLabel.Properties.Resources.PdfFileNotReadable, pdfPath, ex.Message), ex);
        }
        if (pdfData.Length == 0)
            throw new IOException(string.Format(
                DHLabel.Properties.Resources.PdfFileNotReadable, pdfPath, "0 Bytes"));

        GCHandle pin = GCHandle.Alloc(pdfData, GCHandleType.Pinned);
        try
        {
        using (var document = new PdfDocument(pdfData))
        {
            var page = document.Pages[0];

            double pageWidthMm  = page.Size.Width  / 72.0 * 25.4;
            double pageHeightMm = page.Size.Height / 72.0 * 25.4;

            int fullWidthPx  = MmToPx(pageWidthMm,  dpi);
            int fullHeightPx = MmToPx(pageHeightMm, dpi);

            LabelFormat format = (LabelFormat)DHLabel.Properties.Settings.Default.labelType;

            // Briefmarke: eigene Pipeline (mehrere Marken je Seite/PDF, mehrere Druckseiten).
            // Die Autoerkennung ist eng gefasst und greift vor den anderen Formaten.
            if (format == LabelFormat.Briefmarke
                || (format == LabelFormat.Auto && IsStampPdf(document, page)))
            {
                return RenderStampPages(document, dpi, scale, endless, allPages);
            }

            bool isAmazon = format == LabelFormat.Amazon
                || (format == LabelFormat.Auto && IsAmazonPdf(page));
            bool isHermes = !isAmazon && (format == LabelFormat.Hermes
                || (format == LabelFormat.Auto && IsHermesPdf(page)));

            // Bei Hermes ist das Seitenformat A4 - die Business-Erkennung darf nie greifen.
            bool isBusinessFormat = !isHermes && !isAmazon
                && pageWidthMm < BusinessCropSettings.MaxPageWidthMm;

            // hasAlpha: false, da sonst AsBmpStream() einen BITMAPV4HEADER mit
            // Alpha-Maske schreibt, den System.Drawing.Bitmap(Stream)/GDI+ nicht
            // zuverlässig decodieren kann (führt zu "Nicht genügend Arbeitsspeicher").
            // Transparenz wird hier ohnehin nicht benötigt – der Hintergrund wird
            // direkt im Anschluss deckend weiß gefüllt.
            using (var pdfBitmap = new PDFiumBitmap(fullWidthPx, fullHeightPx, hasAlpha: false))
            {
                pdfBitmap.FillRectangle(0, 0, fullWidthPx, fullHeightPx, 0xFFFFFFFF);
                page.Render(pdfBitmap, PageOrientations.Normal, RenderingFlags.Annotations);

                using (var stream    = pdfBitmap.AsBmpStream())
                using (var fullImage = new Bitmap(stream))
                {
                    fullImage.SetResolution(dpi, dpi);

                    if (isAmazon)
                    {
                        // Amazon-Rücksendeetikett: Ausschnitt → im Uhrzeigersinn drehen → einpassen.
                        double x0, y0, x1, y1;
                        GetAmazonCropMm(page, pageHeightMm, out x0, out y0, out x1, out y1);
                        using (var cropped = CropImage(fullImage, dpi, x0, y0, x1, y1))
                        {
                            cropped.RotateFlip(RotateFlipType.Rotate90FlipNone);
                            return new[] { ScaleToFit(cropped, dpi, scale, endless,
                                AmazonCropSettings.TargetWidthMm,
                                AmazonCropSettings.InnerMarginMm) };
                        }
                    }

                    if (isHermes)
                    {
                        // Hermes-Paketschein: Ausschnitt → drehen → auf 100 mm Breite einpassen.
                        using (var cropped = CropImage(fullImage, dpi,
                            HermesCropSettings.CropXStartMm, HermesCropSettings.CropYStartMm,
                            HermesCropSettings.CropXEndMm,   HermesCropSettings.CropYEndMm))
                        {
                            cropped.RotateFlip(RotateFlipType.Rotate90FlipNone);
                            return new[] { ScaleToFit(cropped, dpi, scale, endless,
                                HermesCropSettings.TargetWidthMm,
                                HermesCropSettings.InnerMarginMm) };
                        }
                    }

                    if (isBusinessFormat)
                    {
                        // Business-Label: Seite steht bereits aufrecht, nur Rand wegschneiden.
                        using (var cropped = CropImage(fullImage, dpi,
                            BusinessCropSettings.CropXStartMm, BusinessCropSettings.CropYStartMm,
                            BusinessCropSettings.CropXEndMm,   BusinessCropSettings.CropYEndMm))
                        {
                            return new[] { ScaleToTargetHeight(cropped, dpi, scale, endless) };
                        }
                    }

                    // Privat-/Retourenlabel: Ausschnitt → drehen → Streifen entfernen → skalieren.
                    using (var cropped = CropImage(fullImage, dpi,
                        CropSettings.CropXStartMm, CropSettings.CropYStartMm,
                        CropSettings.CropXEndMm,   CropSettings.CropYEndMm))
                    {
                        cropped.RotateFlip(RotateFlipType.Rotate90FlipNone);

                        using (var assembled = RemoveStrips(cropped, dpi))
                        {
                            return new[] { ScaleToTargetHeight(assembled, dpi, scale, endless) };
                        }
                    }
                }
            }
        }
        }
        finally
        {
            pin.Free();
        }
    }

    // ------------------------------------------------------------------
    // Private Hilfsmethoden
    // ------------------------------------------------------------------

    /// <summary>
    /// Prüft per PDFium-Textextraktion, ob die Seite ein Hermes-Paketschein ist
    /// (Text "Hermes" kommt auf der Seite vor). Bei jedem Fehler gilt: kein Hermes,
    /// damit das DHL-Verhalten unverändert bleibt.
    /// </summary>
    private static bool IsHermesPdf(PdfPage page)
    {
        try
        {
            FPDF_TEXTPAGE textPage = PDFium.FPDFText_LoadPage(page.Handle);
            if (textPage.IsNull)
                return false;

            try
            {
                int count = PDFium.FPDFText_CountChars(textPage);
                if (count <= 0)
                    return false;

                string text = PDFium.FPDFText_GetText(textPage, 0, count);
                return text != null && text.IndexOf(
                    HermesCropSettings.DetectionText,
                    StringComparison.OrdinalIgnoreCase) >= 0;
            }
            finally
            {
                PDFium.FPDFText_ClosePage(textPage);
            }
        }
        catch
        {
            return false;
        }
    }

    /// <summary>Liest den Text der Seite (leer bei Fehler).</summary>
    private static string GetPageText(PdfPage page)
    {
        try
        {
            FPDF_TEXTPAGE textPage = PDFium.FPDFText_LoadPage(page.Handle);
            if (textPage.IsNull)
                return "";
            try
            {
                int count = PDFium.FPDFText_CountChars(textPage);
                if (count <= 0)
                    return "";
                return PDFium.FPDFText_GetText(textPage, 0, count) ?? "";
            }
            finally
            {
                PDFium.FPDFText_ClosePage(textPage);
            }
        }
        catch
        {
            return "";
        }
    }

    /// <summary>
    /// Erkennt das Amazon-Rücksendeetikett: URL "amazon.de/spr/returns" oder
    /// die Überschriften "Rücksendeetikett" und "Rücksendungsübersicht".
    /// </summary>
    private static bool IsAmazonPdf(PdfPage page)
    {
        string text = GetPageText(page);
        if (text.Length == 0)
            return false;
        var cmp = StringComparison.OrdinalIgnoreCase;
        return text.IndexOf(AmazonCropSettings.DetectionUrl, cmp) >= 0
            || (text.IndexOf(AmazonCropSettings.DetectionText1, cmp) >= 0
                && text.IndexOf(AmazonCropSettings.DetectionText2, cmp) >= 0);
    }

    /// <summary>
    /// Ermittelt den Ausschnitt (mm, von oben links) des Amazon-Labels: Bounds des
    /// größten Bildobjekts der Seite plus Sicherheitsrand; bei Fehlern oder
    /// unplausibler Größe der feste Rahmen.
    /// </summary>
    private static void GetAmazonCropMm(PdfPage page, double pageHeightMm,
        out double x0, out double y0, out double x1, out double y1)
    {
        x0 = AmazonCropSettings.CropXStartMm; y0 = AmazonCropSettings.CropYStartMm;
        x1 = AmazonCropSettings.CropXEndMm;   y1 = AmazonCropSettings.CropYEndMm;
        try
        {
            int count = PDFium.FPDFPage_CountObjects(page.Handle);
            double bestArea = 0;
            for (int i = 0; i < count; i++)
            {
                var obj = PDFium.FPDFPage_GetObject(page.Handle, i);
                if (PDFium.FPDFPageObj_GetType(obj) != PageObjTypes.Image)
                    continue;
                float l, b, r, t;
                if (!PDFium.FPDFPageObj_GetBounds(obj, out l, out b, out r, out t))
                    continue;
                double w = (r - l) / 72.0 * 25.4;
                double h = (t - b) / 72.0 * 25.4;
                if (w < AmazonCropSettings.MinImageMm || h < AmazonCropSettings.MinImageMm)
                    continue;
                if (w * h <= bestArea)
                    continue;
                bestArea = w * h;
                double pad = AmazonCropSettings.BoundsPaddingMm;
                x0 = l / 72.0 * 25.4 - pad;
                x1 = r / 72.0 * 25.4 + pad;
                y0 = pageHeightMm - t / 72.0 * 25.4 - pad;
                y1 = pageHeightMm - b / 72.0 * 25.4 + pad;
            }
            if (x0 < 0) x0 = 0;
            if (y0 < 0) y0 = 0;
        }
        catch
        {
            // Fallback: fester Rahmen
            x0 = AmazonCropSettings.CropXStartMm; y0 = AmazonCropSettings.CropYStartMm;
            x1 = AmazonCropSettings.CropXEndMm;   y1 = AmazonCropSettings.CropYEndMm;
        }
    }

    // ------------------------------------------------------------------
    // Briefmarke (Deutsche-Post-Internetmarke)
    // ------------------------------------------------------------------

    /// <summary>Eine Marke auf einer PDF-Seite: Ausschnitt (mm, Seite oben links) und Sollrahmen.</summary>
    private sealed class StampTile
    {
        public int    PageIndex;
        // Sollrahmen (ungekürzt) und tatsächlicher Ausschnitt in mm
        public double NomX0, NomY0, NomX1, NomY1;
        public double X0, Y0, X1, Y1;
    }

    /// <summary>
    /// Erkennt Internetmarken eng: PDF-Titel beginnt mit "INTERNETMARKE" oder der
    /// Seitentext enthält die Zeile "IM TT.MM.JJ Betrag". Bei Fehlern gilt: keine
    /// Briefmarke, damit DHL/Hermes/Amazon unverändert bleiben.
    /// </summary>
    private static bool IsStampPdf(PdfDocument document, PdfPage page)
    {
        try
        {
            string title = document.GetMetaText(MetadataTags.Title);
            if (title != null && title.TrimStart().StartsWith(
                StampCropSettings.DetectionTitle, StringComparison.OrdinalIgnoreCase))
                return true;
        }
        catch
        {
            // Titel nicht lesbar: weiter mit dem Seitentext
        }
        string text = GetPageText(page);
        return text.Length > 0 && StampCropSettings.DetectionRegex.IsMatch(text);
    }

    /// <summary>
    /// Findet die Marken einer Seite über die DataMatrix-Bildobjekte (quadratisch,
    /// 8-20 mm) und liefert für jede den Ausschnitt in Lesereihenfolge. Nachbarmarken
    /// werden am Mittelpunkt zwischen beiden Sollrahmen getrennt, damit sie nicht
    /// ineinander ragen. Ohne Treffer: Begrenzungsrechteck des sichtbaren Seiteninhalts.
    /// </summary>
    private static List<StampTile> FindStamps(PdfPage page, int pageIndex,
        double pageWidthMm, double pageHeightMm)
    {
        var tiles = new List<StampTile>();
        try
        {
            int count = PDFium.FPDFPage_CountObjects(page.Handle);
            for (int i = 0; i < count; i++)
            {
                var obj = PDFium.FPDFPage_GetObject(page.Handle, i);
                if (PDFium.FPDFPageObj_GetType(obj) != PageObjTypes.Image)
                    continue;
                float l, b, r, t;
                if (!PDFium.FPDFPageObj_GetBounds(obj, out l, out b, out r, out t))
                    continue;
                double w = (r - l) / 72.0 * 25.4;
                double h = (t - b) / 72.0 * 25.4;
                double big = Math.Max(w, h);
                if (w < StampCropSettings.MinCodeMm || h < StampCropSettings.MinCodeMm
                    || w > StampCropSettings.MaxCodeMm || h > StampCropSettings.MaxCodeMm
                    || Math.Abs(w - h) > StampCropSettings.SquareTolerance * big)
                    continue;

                double codeX = l / 72.0 * 25.4;
                double codeY = pageHeightMm - t / 72.0 * 25.4;
                var tile = new StampTile { PageIndex = pageIndex };
                tile.NomX0 = codeX + StampCropSettings.TileLeftMm;
                tile.NomY0 = codeY + StampCropSettings.TileTopMm;
                tile.NomX1 = codeX + StampCropSettings.TileRightMm;
                tile.NomY1 = codeY + StampCropSettings.TileBottomMm;
                tiles.Add(tile);
            }
        }
        catch
        {
            tiles.Clear();
        }

        if (tiles.Count == 0)
        {
            var fb = FindContentBox(page, pageIndex, pageWidthMm, pageHeightMm);
            if (fb != null)
                tiles.Add(fb);
            return tiles;
        }

        // Lesereihenfolge: Zeilen (Toleranz 5 mm), dann von links nach rechts
        tiles.Sort((a, b) =>
        {
            int ra = (int)Math.Round(a.NomY0 / 5.0), rb = (int)Math.Round(b.NomY0 / 5.0);
            return ra != rb ? ra.CompareTo(rb) : a.NomX0.CompareTo(b.NomX0);
        });

        foreach (var a in tiles)
        {
            a.X0 = a.NomX0; a.Y0 = a.NomY0; a.X1 = a.NomX1; a.Y1 = a.NomY1;
            foreach (var b in tiles)
            {
                if (ReferenceEquals(a, b)) continue;
                bool overlapX = Math.Min(a.NomX1, b.NomX1) - Math.Max(a.NomX0, b.NomX0) > 0;
                bool overlapY = Math.Min(a.NomY1, b.NomY1) - Math.Max(a.NomY0, b.NomY0) > 0;
                if (!overlapX || !overlapY) continue;
                double dx = (b.NomX0 + b.NomX1) / 2 - (a.NomX0 + a.NomX1) / 2;
                double dy = (b.NomY0 + b.NomY1) / 2 - (a.NomY0 + a.NomY1) / 2;
                if (Math.Abs(dx) >= Math.Abs(dy))
                {
                    if (dx > 0) a.X1 = Math.Min(a.X1, (b.NomX0 + a.NomX1) / 2);
                    else        a.X0 = Math.Max(a.X0, (b.NomX1 + a.NomX0) / 2);
                }
                else
                {
                    if (dy > 0) a.Y1 = Math.Min(a.Y1, (b.NomY0 + a.NomY1) / 2);
                    else        a.Y0 = Math.Max(a.Y0, (b.NomY1 + a.NomY0) / 2);
                }
            }
            // Auf die Seite begrenzen
            a.X0 = Math.Max(0, a.X0); a.Y0 = Math.Max(0, a.Y0);
            a.X1 = Math.Min(pageWidthMm, a.X1); a.Y1 = Math.Min(pageHeightMm, a.Y1);
        }
        return tiles;
    }

    /// <summary>
    /// Fallback ohne DataMatrix: Begrenzungsrechteck aller nicht weißen Pixel der Seite
    /// (grob gerendert) plus kleinem Rand. Null bei leerer Seite.
    /// </summary>
    private static StampTile FindContentBox(PdfPage page, int pageIndex,
        double pageWidthMm, double pageHeightMm)
    {
        int dpi = StampCropSettings.FallbackScanDpi;
        int w = MmToPx(pageWidthMm, dpi), h = MmToPx(pageHeightMm, dpi);
        using (var bmp = new PDFiumBitmap(w, h, hasAlpha: false))
        {
            bmp.FillRectangle(0, 0, w, h, 0xFFFFFFFF);
            page.Render(bmp, PageOrientations.Normal, RenderingFlags.Annotations);
            using (var stream = bmp.AsBmpStream())
            using (var img = new Bitmap(stream))
            {
                int minX = int.MaxValue, minY = int.MaxValue, maxX = -1, maxY = -1;
                var rect = new Rectangle(0, 0, img.Width, img.Height);
                var data = img.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
                try
                {
                    byte[] row = new byte[Math.Abs(data.Stride)];
                    for (int y = 0; y < img.Height; y++)
                    {
                        Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), row, 0, img.Width * 3);
                        for (int x = 0; x < img.Width; x++)
                        {
                            if (row[x * 3] < 240 || row[x * 3 + 1] < 240 || row[x * 3 + 2] < 240)
                            {
                                if (x < minX) minX = x;
                                if (x > maxX) maxX = x;
                                if (y < minY) minY = y;
                                if (y > maxY) maxY = y;
                            }
                        }
                    }
                }
                finally
                {
                    img.UnlockBits(data);
                }
                if (maxX < 0)
                    return null;
                double pad = StampCropSettings.FallbackPaddingMm;
                double pxMm = 25.4 / dpi;
                var tile = new StampTile { PageIndex = pageIndex };
                tile.X0 = Math.Max(0, minX * pxMm - pad);
                tile.Y0 = Math.Max(0, minY * pxMm - pad);
                tile.X1 = Math.Min(pageWidthMm,  (maxX + 1) * pxMm + pad);
                tile.Y1 = Math.Min(pageHeightMm, (maxY + 1) * pxMm + pad);
                tile.NomX0 = tile.X0; tile.NomY0 = tile.Y0; tile.NomX1 = tile.X1; tile.NomY1 = tile.Y1;
                return tile;
            }
        }
    }

    /// <summary>
    /// Rendert den Ausschnitt einer Marke direkt in Zielauflösung (1:1) in eine
    /// 24-Bit-Bitmap. Bildobjekte (DataMatrix) werden ohne Glättung ausgegeben.
    /// <paramref name="pxPerMm"/> ist Pixel je mm (bei Normalgröße dpi / 25,4).
    /// </summary>
    private static Bitmap RenderStampTile(PdfPage page, double pageWidthMm, double pageHeightMm,
        StampTile tile, double pxPerMm, int dpi)
    {
        int fullW = Math.Max(1, (int)Math.Round(pageWidthMm  * pxPerMm));
        int fullH = Math.Max(1, (int)Math.Round(pageHeightMm * pxPerMm));
        int x0 = (int)Math.Round(tile.X0 * pxPerMm);
        int y0 = (int)Math.Round(tile.Y0 * pxPerMm);
        int w  = Math.Max(1, (int)Math.Round((tile.X1 - tile.X0) * pxPerMm));
        int h  = Math.Max(1, (int)Math.Round((tile.Y1 - tile.Y0) * pxPerMm));

        using (var bmp = new PDFiumBitmap(w, h, hasAlpha: false))
        {
            bmp.FillRectangle(0, 0, w, h, 0xFFFFFFFF);
            // Nur den Ausschnitt rendern: Seite wird um (-x0, -y0) verschoben in
            // voller Zielgröße gezeichnet, PDFium schneidet an der Bitmap ab.
            PDFium.FPDF_RenderPageBitmap(bmp.Handle, page.Handle, -x0, -y0, fullW, fullH,
                PageOrientations.Normal, RenderingFlags.Annotations | RenderingFlags.NoSmoothImage);
            using (var stream = bmp.AsBmpStream())
            using (var raw = new Bitmap(stream))
            {
                var tileBmp = raw.Clone(new Rectangle(0, 0, raw.Width, raw.Height),
                    PixelFormat.Format24bppRgb);
                tileBmp.SetResolution(dpi, dpi);
                return tileBmp;
            }
        }
    }

    /// <summary>
    /// Baut aus allen Marken des PDFs die Druckseiten (100 mm breite Leinwand, Marken in
    /// Originalgröße oben im Raster, 2 Spalten). Mit <paramref name="allPages"/> = false
    /// wird nur die erste Druckseite erzeugt (Vorschau).
    /// </summary>
    private static Bitmap[] RenderStampPages(PdfDocument document, int dpi, float scale,
        bool endless, bool allPages)
    {
        double effDpi  = dpi * (double)scale;
        double pxPerMm = effDpi / 25.4;

        double labelMm   = endless ? StampCropSettings.EndlessLabelMm : StampCropSettings.A6LabelMm;
        double canvasHMm = endless ? CropSettings.EndlessHeightMm : CropSettings.TargetHeightMm;
        int canvasW  = (int)Math.Round(StampCropSettings.TargetWidthMm * pxPerMm);
        int canvasH  = (int)Math.Round(canvasHMm * pxPerMm);
        int marginPx = (int)Math.Round(StampCropSettings.InnerMarginMm * pxPerMm);
        int availW   = canvasW - 2 * marginPx;
        int availH   = (int)Math.Round(labelMm * pxPerMm) - 2 * marginPx;

        // 1. Marken aller Seiten sammeln (Lesereihenfolge)
        int pageCount = document.Pages.Count;
        var tiles = new List<StampTile>();
        var pageSizes = new List<double[]>();
        for (int p = 0; p < pageCount; p++)
        {
            var pg = document.Pages[p];
            double wMm = pg.Size.Width  / 72.0 * 25.4;
            double hMm = pg.Size.Height / 72.0 * 25.4;
            pageSizes.Add(new[] { wMm, hMm });
            tiles.AddRange(FindStamps(pg, p, wMm, hMm));
        }
        if (tiles.Count == 0)
            throw new InvalidOperationException(DHLabel.Properties.Resources.NoPrintableLabelFound);

        // 2. Zellgröße = größter Sollrahmen; ist eine Marke größer als das Etikett
        //    (nur beim Fallback möglich), wird sie verkleinert statt abgeschnitten.
        double cellWMm = 0, cellHMm = 0;
        foreach (var t in tiles)
        {
            cellWMm = Math.Max(cellWMm, t.NomX1 - t.NomX0);
            cellHMm = Math.Max(cellHMm, t.NomY1 - t.NomY0);
        }
        double fit = Math.Min(1.0, Math.Min(availW / (cellWMm * pxPerMm), availH / (cellHMm * pxPerMm)));
        double tilePxPerMm = pxPerMm * fit;
        int cellW = (int)Math.Round(cellWMm * tilePxPerMm);
        int cellH = (int)Math.Round(cellHMm * tilePxPerMm);

        int gap  = (int)Math.Round(StampCropSettings.GapMm * pxPerMm);
        int cols = (StampCropSettings.Columns >= 2 && 2 * cellW <= availW) ? 2 : 1;
        if (cols == 2)
            gap = Math.Max(0, Math.Min(gap, availW - 2 * cellW));
        int rows = Math.Max(1, (availH + gap) / (cellH + gap));
        int capacity = cols * rows;

        // 3. Druckseiten füllen
        int pagesNeeded = allPages ? (tiles.Count + capacity - 1) / capacity : 1;
        var result = new List<Bitmap>();
        try
        {
            for (int pi = 0; pi < pagesNeeded; pi++)
            {
                int first = pi * capacity;
                int n = Math.Min(capacity, tiles.Count - first);

                var canvas = new Bitmap(canvasW, canvasH, PixelFormat.Format24bppRgb);
                result.Add(canvas);
                canvas.SetResolution(dpi, dpi);

                using (Graphics g = Graphics.FromImage(canvas))
                {
                    g.Clear(Color.White);
                    g.InterpolationMode = InterpolationMode.NearestNeighbor;
                    g.PixelOffsetMode   = PixelOffsetMode.Half;
                    g.CompositingMode   = CompositingMode.SourceCopy;

                    int gridW  = cols * cellW + (cols - 1) * gap;
                    int gridX0 = (canvasW - gridW) / 2;
                    for (int k = 0; k < n; k++)
                    {
                        var t = tiles[first + k];
                        double[] size = pageSizes[t.PageIndex];
                        int cx, cy = marginPx + (k / cols) * (cellH + gap);
                        if (n == 1)
                            cx = (canvasW - cellW) / 2;          // einzelne Marke mittig
                        else
                            cx = gridX0 + (k % cols) * (cellW + gap);

                        using (var img = RenderStampTile(document.Pages[t.PageIndex],
                            size[0], size[1], t, tilePxPerMm, dpi))
                        {
                            int dx = cx + (int)Math.Round((t.X0 - t.NomX0) * tilePxPerMm);
                            int dy = cy + (int)Math.Round((t.Y0 - t.NomY0) * tilePxPerMm);
                            g.DrawImage(img, new Rectangle(dx, dy, img.Width, img.Height),
                                0, 0, img.Width, img.Height, GraphicsUnit.Pixel);
                        }
                    }
                }

                ThresholdToBlackWhite(canvas, StampCropSettings.Threshold);
            }
            return result.ToArray();
        }
        catch
        {
            foreach (var b in result) b.Dispose();
            throw;
        }
    }

    /// <summary>
    /// Setzt die 24-Bit-Bitmap hart auf Schwarz/Weiß (Helligkeit unter Schwelle =
    /// schwarz), damit der Thermodrucker keine Graustufen rastern muss.
    /// </summary>
    private static void ThresholdToBlackWhite(Bitmap bmp, int threshold)
    {
        var rect = new Rectangle(0, 0, bmp.Width, bmp.Height);
        var data = bmp.LockBits(rect, ImageLockMode.ReadWrite, PixelFormat.Format24bppRgb);
        try
        {
            int stride = data.Stride;
            byte[] row = new byte[bmp.Width * 3];
            for (int y = 0; y < bmp.Height; y++)
            {
                IntPtr line = IntPtr.Add(data.Scan0, y * stride);
                Marshal.Copy(line, row, 0, row.Length);
                for (int x = 0; x < row.Length; x += 3)
                {
                    int lum = (row[x + 2] * 299 + row[x + 1] * 587 + row[x] * 114) / 1000;
                    byte v = (byte)(lum < threshold ? 0 : 255);
                    row[x] = v; row[x + 1] = v; row[x + 2] = v;
                }
                Marshal.Copy(row, 0, line, row.Length);
            }
        }
        finally
        {
            bmp.UnlockBits(data);
        }
    }

    /// <summary>Schneidet den angegebenen Bereich (in mm) aus dem gerenderten Vollbild aus.</summary>
    private static Bitmap CropImage(Bitmap source, int dpi,
        double xStartMm, double yStartMm, double xEndMm, double yEndMm)
    {
        int xStart     = MmToPx(xStartMm, dpi);
        int yStart     = MmToPx(yStartMm, dpi);
        int cropWidth  = MmToPx(xEndMm - xStartMm, dpi);
        int cropHeight = MmToPx(yEndMm - yStartMm, dpi);

        // Auf die tatsächliche Bildgröße begrenzen: Bitmap.Clone() wirft bei
        // einem Rechteck außerhalb der Quellbild-Grenzen GDI+'s generisches
        // "Nicht genügend Arbeitsspeicher", z.B. wenn eine PDF-Seite ein
        // unerwartetes Format hat. Lieber ein unvollständiger Ausschnitt als
        // ein Absturz.
        xStart     = Math.Min(xStart, Math.Max(0, source.Width - 1));
        yStart     = Math.Min(yStart, Math.Max(0, source.Height - 1));
        cropWidth  = Math.Max(1, Math.Min(cropWidth,  source.Width  - xStart));
        cropHeight = Math.Max(1, Math.Min(cropHeight, source.Height - yStart));

        var rect = new Rectangle(xStart, yStart, cropWidth, cropHeight);
        return source.Clone(rect, source.PixelFormat);
    }

    /// <summary>
    /// Entfernt zwei horizontale Streifen aus dem (bereits gedrehten) Bild
    /// und setzt die verbleibenden Blöcke nahtlos zusammen.
    /// </summary>
    private static Bitmap RemoveStrips(Bitmap source, int dpi)
    {
        int cutA_start = MmToPx(CropSettings.CutAStartMm, dpi);
        int cutA_end   = MmToPx(CropSettings.CutAEndMm,   dpi);
        int cutB_start = MmToPx(CropSettings.CutBStartMm, dpi);
        int cutB_end   = MmToPx(CropSettings.CutBEndMm,   dpi);

        int h1 = cutA_start;                    // Block 1: 0 → CutA-Start
        int h2 = cutB_start - cutA_end;         // Block 2: CutA-Ende → CutB-Start
        int h3 = source.Height - cutB_end;      // Block 3: CutB-Ende → Bildende

        int newHeight = h1 + h2 + h3;

        Bitmap result = new Bitmap(source.Width, newHeight);
        result.SetResolution(dpi, dpi);

        using (Graphics g = Graphics.FromImage(result))
        {
            g.Clear(Color.White);
            int destY = 0;

            DrawStrip(g, source, destY, 0,        h1, source.Width); destY += h1;
            DrawStrip(g, source, destY, cutA_end, h2, source.Width); destY += h2;
            DrawStrip(g, source, destY, cutB_end, h3, source.Width);
        }

        return result;
    }

    /// <summary>Kopiert einen horizontalen Streifen von <paramref name="src"/> nach <paramref name="g"/>.</summary>
    private static void DrawStrip(Graphics g, Bitmap src, int destY, int srcY, int height, int width)
    {
        if (height <= 0) return;

        g.DrawImage(
            src,
            new Rectangle(0, destY, width, height),
            new Rectangle(0, srcY,  width, height),
            GraphicsUnit.Pixel);
    }

    /// <summary>
    /// Skaliert die Bitmap proportional auf die konfigurierte Zielhöhe.
    /// Der Aufrufer erhält eine neue Bitmap und ist für deren Dispose verantwortlich.
    /// </summary>
    private static Bitmap ScaleToTargetHeight(Bitmap source, int dpi, float scale, bool endless)
    {
        double targetHeightMm = endless
            ? CropSettings.EndlessHeightMm
            : CropSettings.TargetHeightMm;

        int targetHeightPx  = (int)Math.Round(targetHeightMm / 25.4 * dpi * scale);
        double aspectRatio  = (double)source.Width / source.Height;
        int targetWidthPx   = (int)Math.Round(targetHeightPx * aspectRatio);

        Bitmap final = new Bitmap(targetWidthPx, targetHeightPx);
        try
        {
            final.SetResolution(dpi, dpi);

            using (Graphics g = Graphics.FromImage(final))
            {
                g.Clear(Color.White);
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.DrawImage(source, new Rectangle(0, 0, targetWidthPx, targetHeightPx));
            }

            return final;
        }
        catch
        {
            final.Dispose();
            throw;
        }
    }

    /// <summary>
    /// Passt die Bitmap proportional in ein Feld aus Zielbreite und konfigurierter
    /// Zielhöhe ein (oben ausgerichtet, horizontal zentriert, Rest weiß).
    /// Rundum bleibt der Innenrand <paramref name="marginMm"/> frei, damit nichts
    /// am Etikettenrand abgeschnitten wird.
    /// Der Aufrufer erhält eine neue Bitmap und ist für deren Dispose verantwortlich.
    /// </summary>
    private static Bitmap ScaleToFit(Bitmap source, int dpi, float scale, bool endless, double targetWidthMm, double marginMm)
    {
        double targetHeightMm = endless
            ? CropSettings.EndlessHeightMm
            : CropSettings.TargetHeightMm;

        int canvasWidthPx  = (int)Math.Round(targetWidthMm  / 25.4 * dpi * scale);
        int canvasHeightPx = (int)Math.Round(targetHeightMm / 25.4 * dpi * scale);

        int marginPx = (int)Math.Round(marginMm / 25.4 * dpi * scale);

        double factor = Math.Min(
            (double)(canvasWidthPx  - 2 * marginPx) / source.Width,
            (double)(canvasHeightPx - 2 * marginPx) / source.Height);
        int drawWidthPx  = (int)Math.Round(source.Width  * factor);
        int drawHeightPx = (int)Math.Round(source.Height * factor);

        Bitmap final = new Bitmap(canvasWidthPx, canvasHeightPx);
        try
        {
            final.SetResolution(dpi, dpi);

            using (Graphics g = Graphics.FromImage(final))
            {
                g.Clear(Color.White);
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.DrawImage(source, new Rectangle(
                    (canvasWidthPx - drawWidthPx) / 2, marginPx, drawWidthPx, drawHeightPx));
            }

            return final;
        }
        catch
        {
            final.Dispose();
            throw;
        }
    }

    /// <summary>Rechnet Millimeter in Pixel um (gerundet).</summary>
    private static int MmToPx(double mm, int dpi)
        => (int)Math.Round(mm / 25.4 * dpi);
}

} // namespace DHLabel
