package me.muban.docx;

import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDResources;
import org.apache.pdfbox.pdmodel.graphics.PDXObject;
import org.apache.pdfbox.pdmodel.graphics.image.PDImageXObject;
import org.apache.pdfbox.rendering.PDFRenderer;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

import javax.imageio.ImageIO;
import java.awt.Color;
import java.awt.Graphics2D;
import java.awt.image.BufferedImage;
import java.io.File;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

import static org.assertj.core.api.Assertions.assertThat;

/**
 * Verifies that an SVG picture embedded by Word ({@code mc:AlternateContent} with
 * {@code asvg:svgBlip} + raster fallback) reaches the PDF as vector graphics
 * instead of the fallback bitmap.
 *
 * <p>The two representations have deliberately different colours: the SVG is a
 * red circle, the PNG fallback a blue square. Rendering the page therefore shows
 * which one the pipeline used.
 */
class SvgPdfExportTest {

    private static final String NS =
            "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" "
            + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
            + "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" "
            + "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
            + "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" "
            + "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
            + "xmlns:asvg=\"http://schemas.microsoft.com/office/drawing/2016/SVG/main\"";

    @Test
    void svgPictureIsRenderedAsVectorNotAsFallbackBitmap(@TempDir Path work) throws Exception {
        Path docx = buildDocxWithSvg(work);
        WordprocessingMLPackage pkg = WordprocessingMLPackage.load(docx.toFile());

        int promoted = SvgImageSupport.promoteSvgBlips(pkg);
        assertThat(promoted).as("picture references switched to the SVG representation")
                .isGreaterThanOrEqualTo(1);

        Path outDir = Files.createDirectories(work.resolve("out"));
        String pdfPath = DocxExporter.exportPdf(pkg, outDir.toString());

        try (PDDocument pdf = Loader.loadPDF(new File(pdfPath))) {
            assertThat(pdf.getNumberOfPages()).isEqualTo(1);
            PDPage page = pdf.getPage(0);

            assertThat(rasterImageCount(page))
                    .as("SVG must not be rendered through the PNG fallback")
                    .isZero();

            BufferedImage rendered = new PDFRenderer(pdf).renderImageWithDPI(0, 96);
            long red = countPixels(rendered, c -> c.getRed() > 140 && c.getGreen() < 110 && c.getBlue() < 110);
            long blue = countPixels(rendered, c -> c.getBlue() > 140 && c.getRed() < 110);
            assertThat(red).as("red SVG circle pixels").isGreaterThan(200);
            assertThat(blue).as("blue PNG fallback pixels").isZero();
        }
    }

    private static long rasterImageCount(PDPage page) {
        PDResources resources = page.getResources();
        long images = 0;
        for (var name : resources.getXObjectNames()) {
            try {
                PDXObject xObject = resources.getXObject(name);
                if (xObject instanceof PDImageXObject) {
                    images++;
                }
            } catch (IOException e) {
                throw new IllegalStateException(e);
            }
        }
        return images;
    }

    private static long countPixels(BufferedImage image, java.util.function.Predicate<Color> predicate) {
        long count = 0;
        for (int y = 0; y < image.getHeight(); y++) {
            for (int x = 0; x < image.getWidth(); x++) {
                if (predicate.test(new Color(image.getRGB(x, y)))) {
                    count++;
                }
            }
        }
        return count;
    }

    /**
     * Builds a minimal DOCX containing one picture in the exact structure Word 2016+
     * produces for an inserted SVG: an {@code mc:Choice Requires="asvg"} branch with
     * {@code asvg:svgBlip} and an {@code mc:Fallback} branch with the PNG.
     */
    private static Path buildDocxWithSvg(Path dir) throws IOException {
        Path png = dir.resolve("fallback.png");
        BufferedImage image = new BufferedImage(200, 200, BufferedImage.TYPE_INT_RGB);
        Graphics2D g = image.createGraphics();
        g.setColor(Color.WHITE);
        g.fillRect(0, 0, 200, 200);
        g.setColor(new Color(31, 79, 216));
        g.fillRect(10, 10, 180, 180);
        g.dispose();
        ImageIO.write(image, "png", png.toFile());

        String svg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"200\" height=\"200\" "
                + "viewBox=\"0 0 200 200\"><circle cx=\"100\" cy=\"100\" r=\"90\" fill=\"#d81f1f\"/></svg>";
        Path svgFile = dir.resolve("vector.svg");
        Files.writeString(svgFile, svg, StandardCharsets.UTF_8);

        String drawingWithSvg = drawing(true);
        String drawingFallback = drawing(false);
        String document = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<w:document " + NS + "><w:body>"
                + "<w:p><w:r><w:t>SVG test</w:t></w:r></w:p>"
                + "<w:p><w:r><mc:AlternateContent>"
                + "<mc:Choice Requires=\"asvg\">" + drawingWithSvg + "</mc:Choice>"
                + "<mc:Fallback>" + drawingFallback + "</mc:Fallback>"
                + "</mc:AlternateContent></w:r></w:p>"
                + "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr>"
                + "</w:body></w:document>";

        String contentTypes = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + "<Default Extension=\"png\" ContentType=\"image/png\"/>"
                + "<Default Extension=\"svg\" ContentType=\"image/svg+xml\"/>"
                + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
                + "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>"
                + "</Types>";

        String rels = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>"
                + "</Relationships>";

        String docRels = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
                + "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/fallback.png\"/>"
                + "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/vector.svg\"/>"
                + "</Relationships>";

        String styles = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
                + "<w:docDefaults><w:rPrDefault><w:rPr>"
                + "<w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/>"
                + "<w:sz w:val=\"20\"/></w:rPr></w:rPrDefault></w:docDefaults>"
                + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
                + "</w:styles>";

        Path docx = dir.resolve("svg-picture.docx");
        try (ZipOutputStream zip = new ZipOutputStream(Files.newOutputStream(docx))) {
            write(zip, "[Content_Types].xml", contentTypes);
            write(zip, "_rels/.rels", rels);
            write(zip, "word/document.xml", document);
            write(zip, "word/styles.xml", styles);
            write(zip, "word/_rels/document.xml.rels", docRels);
            put(zip, "word/media/fallback.png", Files.readAllBytes(png));
            put(zip, "word/media/vector.svg", Files.readAllBytes(svgFile));
        }
        return docx;
    }

    private static String drawing(boolean withSvgExtension) {
        String ext = withSvgExtension
                ? "<a:extLst><a:ext uri=\"{96DAC541-7B7A-43D3-8B79-37D633B846F1}\">"
                  + "<asvg:svgBlip r:embed=\"rId3\"/></a:ext></a:extLst>"
                : "";
        return "<w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">"
                + "<wp:extent cx=\"914400\" cy=\"914400\"/><wp:docPr id=\"1\" name=\"logo\"/>"
                + "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">"
                + "<pic:pic><pic:nvPicPr><pic:cNvPr id=\"0\" name=\"logo\"/><pic:cNvPicPr/></pic:nvPicPr>"
                + "<pic:blipFill><a:blip r:embed=\"rId2\">" + ext + "</a:blip>"
                + "<a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
                + "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" cy=\"914400\"/></a:xfrm>"
                + "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr>"
                + "</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>";
    }

    private static void write(ZipOutputStream zip, String name, String content) throws IOException {
        put(zip, name, content.getBytes(StandardCharsets.UTF_8));
    }

    private static void put(ZipOutputStream zip, String name, byte[] content) throws IOException {
        zip.putNextEntry(new ZipEntry(name));
        zip.write(content);
        zip.closeEntry();
    }
}
