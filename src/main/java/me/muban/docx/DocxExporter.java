package me.muban.docx;

import org.docx4j.Docx4J;
import org.docx4j.TextUtils;
import org.docx4j.convert.out.FOSettings;
import org.docx4j.convert.out.HTMLSettings;
import org.docx4j.convert.out.html.HTMLConversionImageHandler;
import org.docx4j.fonts.IdentityPlusMapper;
import org.docx4j.fonts.PhysicalFont;
import org.docx4j.fonts.PhysicalFonts;
import org.docx4j.model.images.AbstractConversionImageHandler;
import org.docx4j.model.images.AbstractWordXmlPicture;
import org.docx4j.model.images.CidConversionImageHandler;
import org.docx4j.model.images.DataUriConversionImageHandler;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.openpackaging.parts.WordprocessingML.BinaryPart;
import org.docx4j.relationships.Relationship;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.io.*;
import java.nio.charset.StandardCharsets;
import java.nio.file.*;
import java.nio.file.attribute.BasicFileAttributes;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.List;
import java.util.UUID;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;

/**
 * Exports a filled DOCX document to the requested output format (DOCX, PDF, HTML, TXT, or PNG).
 *
 * <p>For PDF output, resolves table conditional formatting before export (since the
 * XSL-FO pipeline doesn't handle table style properties), sets up font mapping,
 * and optionally applies PDF security settings via a caller-provided
 * {@link PdfSecurityCallback}.
 *
 * <p>For PNG output, renders the XSL-FO layout directly with Apache FOP — no
 * intermediate PDF is created. Each page is written as {@code page_N.png} and
 * packaged into a ZIP archive. The {@link PngExportOptions#zoomRatio()} controls
 * the output resolution ({@code 1.0} = native page size, ~72 DPI).
 *
 * <p>For HTML output, exports using docx4j's XSLT-based HTML exporter. Image
 * handling is driven by {@link HtmlExportOptions#imageMode()}:
 * {@link HtmlImageMode#FILES} writes images to an {@code index.html_files/}
 * subdirectory (default, matching the JasperReports HTML convention for S2S
 * compatibility), {@link HtmlImageMode#DATA_URI} inlines them as base64,
 * {@link HtmlImageMode#CID} writes the files <i>and</i> an {@code images.json}
 * manifest that maps every {@code cid:} reference to its file, and
 * {@link HtmlImageMode#NONE} writes no image assets at all. The resulting
 * directory is packaged as a ZIP archive containing {@code index.html} and its
 * assets.
 *
 * <p><b>Font mapper ordering:</b> {@code setFontMapper()} must be called before
 * {@code FOSettings.setOpcPackage()}, because {@code setOpcPackage()} uses the mapper
 * to build FOP font config which maps bold/italic variants.
 */
public class DocxExporter {

    private static final Logger log = LoggerFactory.getLogger(DocxExporter.class);

    private DocxExporter() {}

    /**
     * Export the filled document to the requested format.
     *
     * @param wordPackage    the filled DOCX document
     * @param format         output format: {@code "docx"}, {@code "pdf"}, {@code "html"},
     *                       {@code "txt"}, or {@code "png"}
     * @param outputDir      directory to write the output file to (created if needed)
     * @param pdfOptions     optional PDF security options (only used for PDF output); may be null
     * @param securityCallback optional callback to apply PDF encryption; may be null
     * @param txtOptions     optional TXT export options (only used for TXT output); may be null
     * @param pngOptions     optional PNG export options (only used for PNG output); may be null
     * @return absolute path to the generated file (ZIP archive for HTML and PNG formats)
     * @throws MubanDocxException if export fails
     * @throws UnsupportedOutputFormatException if format is not supported
     */
    public static String exportDocument(WordprocessingMLPackage wordPackage,
                                         String format,
                                         String outputDir,
                                         PdfExportOptions pdfOptions,
                                         PdfSecurityCallback securityCallback,
                                         TxtExportOptions txtOptions,
                                         PngExportOptions pngOptions) {
        return exportDocument(wordPackage, format, outputDir, pdfOptions, securityCallback,
                txtOptions, pngOptions, null);
    }

    /**
     * Export the filled document to the requested format, with HTML-specific options.
     *
     * @param wordPackage    the filled DOCX document
     * @param format         output format: {@code "docx"}, {@code "pdf"}, {@code "html"},
     *                       {@code "txt"}, or {@code "png"}
     * @param outputDir      directory to write the output file to (created if needed)
     * @param pdfOptions     optional PDF security options (only used for PDF output); may be null
     * @param securityCallback optional callback to apply PDF encryption; may be null
     * @param txtOptions     optional TXT export options (only used for TXT output); may be null
     * @param pngOptions     optional PNG export options (only used for PNG output); may be null
     * @param htmlOptions    optional HTML export options (only used for HTML output);
     *                       {@code null} resolves to {@link HtmlExportOptions#defaults()}
     * @return absolute path to the generated file (ZIP archive for HTML and PNG formats)
     * @throws MubanDocxException if export fails
     * @throws UnsupportedOutputFormatException if format is not supported
     */
    public static String exportDocument(WordprocessingMLPackage wordPackage,
                                         String format,
                                         String outputDir,
                                         PdfExportOptions pdfOptions,
                                         PdfSecurityCallback securityCallback,
                                         TxtExportOptions txtOptions,
                                         PngExportOptions pngOptions,
                                         HtmlExportOptions htmlOptions) {
        try {
            Files.createDirectories(Paths.get(outputDir));
        } catch (Exception e) {
            throw new MubanDocxException("EXPORT_FAILED",
                    "Cannot create output directory: " + outputDir, e);
        }

        String filename = UUID.randomUUID().toString();
        String outputPath;

        switch (format.toLowerCase()) {
            case "docx" -> {
                outputPath = outputDir + File.separator + filename + ".docx";
                try {
                    wordPackage.save(new File(outputPath));
                } catch (Exception e) {
                    throw new MubanDocxException("EXPORT_FAILED",
                            "DOCX save failed: " + e.getMessage(), e);
                }
            }
            case "pdf" -> {
                outputPath = outputDir + File.separator + filename + ".pdf";
                exportToPdf(wordPackage, outputPath, pdfOptions, securityCallback);
            }
            case "html" -> {
                outputPath = outputDir + File.separator + filename + ".zip";
                exportToHtml(wordPackage, outputDir, filename, outputPath, htmlOptions);
            }
            case "txt" -> {
                outputPath = outputDir + File.separator + filename + ".txt";
                exportToTxt(wordPackage, outputPath, txtOptions);
            }
            case "png" -> {
                outputPath = outputDir + File.separator + filename + ".zip";
                exportToPng(wordPackage, outputDir, filename, outputPath, pngOptions);
            }
            default -> throw new UnsupportedOutputFormatException(format);
        }

        // Verify output file
        File outputFile = new File(outputPath);
        if (!outputFile.exists() || outputFile.length() == 0) {
            throw new MubanDocxException("EXPORT_FAILED",
                    format.toUpperCase() + " export failed — output file is empty or not created", null);
        }

        log.debug("{} export completed. File size: {} bytes", format.toUpperCase(), outputFile.length());
        return outputPath;
    }

    /**
     * Backward-compatible overload without PNG options.
     */
    public static String exportDocument(WordprocessingMLPackage wordPackage,
                                         String format,
                                         String outputDir,
                                         PdfExportOptions pdfOptions,
                                         PdfSecurityCallback securityCallback,
                                         TxtExportOptions txtOptions) {
        return exportDocument(wordPackage, format, outputDir, pdfOptions, securityCallback, txtOptions, null);
    }

    /**
     * Backward-compatible overload without TXT or PNG options.
     */
    public static String exportDocument(WordprocessingMLPackage wordPackage,
                                         String format,
                                         String outputDir,
                                         PdfExportOptions pdfOptions,
                                         PdfSecurityCallback securityCallback) {
        return exportDocument(wordPackage, format, outputDir, pdfOptions, securityCallback, null, null);
    }

    /**
     * Export to DOCX only (convenience overload).
     */
    public static String exportDocx(WordprocessingMLPackage wordPackage, String outputDir) {
        return exportDocument(wordPackage, "docx", outputDir, null, null, null);
    }

    /**
     * Export to PDF (convenience overload without security).
     */
    public static String exportPdf(WordprocessingMLPackage wordPackage, String outputDir) {
        return exportDocument(wordPackage, "pdf", outputDir, null, null, null);
    }

    /**
     * Export to HTML as ZIP archive (convenience overload).
     */
    public static String exportHtml(WordprocessingMLPackage wordPackage, String outputDir) {
        return exportDocument(wordPackage, "html", outputDir, null, null, null);
    }

    /**
     * Export to HTML as ZIP archive with custom image handling.
     *
     * @param wordPackage the filled DOCX document
     * @param outputDir   directory to write the ZIP archive to
     * @param htmlOptions HTML export options; {@code null} resolves to the defaults
     * @return absolute path to the generated ZIP archive
     */
    public static String exportHtml(WordprocessingMLPackage wordPackage, String outputDir,
                                     HtmlExportOptions htmlOptions) {
        return exportDocument(wordPackage, "html", outputDir, null, null, null, null, htmlOptions);
    }

    /**
     * Export to PNG page images packaged as a ZIP archive (convenience overload).
     */
    public static String exportPng(WordprocessingMLPackage wordPackage, String outputDir) {
        return exportDocument(wordPackage, "png", outputDir, null, null, null, null);
    }

    /**
     * Export to PNG page images with custom options (convenience overload).
     */
    public static String exportPng(WordprocessingMLPackage wordPackage, String outputDir,
                                    PngExportOptions pngOptions) {
        return exportDocument(wordPackage, "png", outputDir, null, null, null, pngOptions);
    }

    /**
     * Export to plain text (convenience overload).
     */
    public static String exportTxt(WordprocessingMLPackage wordPackage, String outputDir) {
        return exportDocument(wordPackage, "txt", outputDir, null, null, null);
    }

    /**
     * Export to plain text with custom options (convenience overload).
     */
    public static String exportTxt(WordprocessingMLPackage wordPackage, String outputDir,
                                    TxtExportOptions txtOptions) {
        return exportDocument(wordPackage, "txt", outputDir, null, null, txtOptions);
    }

    /**
     * Internal TXT export — walks all {@code w:p} paragraphs (including those
     * nested inside tables) and writes each paragraph's text separated by the
     * configured line separator (or system default).
     */
    private static void exportToTxt(WordprocessingMLPackage wordPackage, String outputPath,
                                     TxtExportOptions txtOptions) {
        String separator = txtOptions != null
                ? txtOptions.resolvedLineSeparator()
                : System.lineSeparator();
        boolean trim = txtOptions != null && txtOptions.trimLineRight();
        Integer wrapWidth = txtOptions != null ? txtOptions.pageWidthInChars() : null;
        try (Writer writer = new BufferedWriter(
                new OutputStreamWriter(new FileOutputStream(outputPath), StandardCharsets.UTF_8))) {
            List<Object> paragraphs = wordPackage.getMainDocumentPart()
                    .getJAXBNodesViaXPath("//w:p", true);
            for (int i = 0; i < paragraphs.size(); i++) {
                if (i > 0) writer.write(separator);
                String text = TextUtils.getText(paragraphs.get(i));
                if (text == null) text = "";
                if (trim) text = text.stripTrailing();
                if (wrapWidth != null && wrapWidth > 0) {
                    writer.write(softWrap(text, wrapWidth, separator));
                } else {
                    writer.write(text);
                }
            }
        } catch (Exception e) {
            throw new MubanDocxException("EXPORT_FAILED",
                    "TXT export failed: " + e.getMessage(), e);
        }
    }

    /**
     * Soft word-wrap: breaks {@code text} at spaces so no line exceeds
     * {@code width} characters.  Words longer than {@code width} are
     * kept intact on their own line (never broken).
     */
    static String softWrap(String text, int width, String lineSep) {
        if (text.length() <= width) return text;
        StringBuilder sb = new StringBuilder(text.length() + 16);
        int lineLen = 0;
        for (String word : text.split(" ", -1)) {
            if (lineLen == 0) {
                sb.append(word);
                lineLen = word.length();
            } else if (lineLen + 1 + word.length() <= width) {
                sb.append(' ').append(word);
                lineLen += 1 + word.length();
            } else {
                sb.append(lineSep).append(word);
                lineLen = word.length();
            }
        }
        return sb.toString();
    }

    /**
     * Internal PDF export via docx4j's XSL-FO pipeline.
     */
    private static void exportToPdf(WordprocessingMLPackage wordPackage,
                                     String outputPath,
                                     PdfExportOptions pdfOptions,
                                     PdfSecurityCallback securityCallback) {
        // Resolve table conditional formatting (cnfStyle) before FO export
        DocxTableStyleResolver.resolveTableConditionalFormatting(wordPackage);

        prepareFontMapperForFo(wordPackage);

        // Word stores inserted SVG pictures as mc:AlternateContent with a raster
        // fallback that docx4j reads by default; point the blip at the SVG part so
        // FOP/Batik renders it as vector graphics (no-op when there is no SVG).
        SvgImageSupport.promoteSvgBlips(wordPackage);

        FOSettings foSettings = Docx4J.createFOSettings();
        foSettings.setApacheFopMime("application/pdf");
        foSettings.setImageHandler(new SvgImageSupport.SvgImageHandler(foSettings.getImageDirPath()));

        try (OutputStream os = new FileOutputStream(outputPath)) {
            foSettings.setOpcPackage(wordPackage);
            Docx4J.toFO(foSettings, os, Docx4J.FLAG_EXPORT_PREFER_XSL);
        } catch (Exception e) {
            throw new MubanDocxException("EXPORT_FAILED",
                    "PDF export failed: " + e.getMessage(), e);
        }

        // Post-process: invoke callback for PDF post-processing (duplex padding, security, etc.)
        if (securityCallback != null) {
            try {
                log.info("Applying PDF post-processing");
                securityCallback.applySecurity(outputPath, pdfOptions);
                log.info("PDF post-processing applied successfully");
            } catch (Exception e) {
                throw new MubanDocxException("PDF_POST_PROCESSING_FAILED",
                        "Failed to apply PDF post-processing: " + e.getMessage(), e);
            }
        }
    }

    /**
     * Internal PNG export via docx4j's XSL-FO pipeline and Apache FOP's native
     * PNG renderer. No intermediate PDF is created.
     *
     * <p>FOP writes the first page to {@code page_1.png} and subsequent pages to
     * {@code page_2.png}, {@code page_3.png}, etc. The files are then packaged
     * into a ZIP archive and the temporary directory is removed.</p>
     */
    private static void exportToPng(WordprocessingMLPackage wordPackage,
                                     String outputDir,
                                     String dirName,
                                     String zipOutputPath,
                                     PngExportOptions pngOptions) {
        // Resolve table conditional formatting (cnfStyle) before FO export
        DocxTableStyleResolver.resolveTableConditionalFormatting(wordPackage);

        prepareFontMapperForFo(wordPackage);

        float zoomRatio = pngOptions != null
                ? pngOptions.zoomRatio()
                : PngExportOptions.DEFAULT_ZOOM_RATIO;
        Path pngDir = Paths.get(outputDir, dirName);
        boolean zipped = false;

        try {
            Files.createDirectories(pngDir);

            FOSettings foSettings = Docx4J.createFOSettings();
            foSettings.setApacheFopMime("image/png");
            // page_.png makes FOP write page_2.png, page_3.png, ... for pages 2+
            foSettings.setCustomFoRenderer(
                    new PngFoRenderer(pngDir.resolve("page_.png").toFile(), zoomRatio));
            // setOpcPackage() must be called after the font mapper is configured
            foSettings.setOpcPackage(wordPackage);

            Path firstPage = pngDir.resolve("page_1.png");
            try (OutputStream os = Files.newOutputStream(firstPage)) {
                Docx4J.toFO(foSettings, os, Docx4J.FLAG_EXPORT_PREFER_XSL);
            }

            if (!Files.exists(firstPage) || Files.size(firstPage) == 0) {
                throw new MubanDocxException("EXPORT_FAILED",
                        "PNG export failed — no pages were rendered", null);
            }

            zipDirectory(pngDir, zipOutputPath);
            zipped = true;
        } catch (MubanDocxException e) {
            throw e;
        } catch (Exception e) {
            throw new MubanDocxException("EXPORT_FAILED",
                    "PNG export failed: " + e.getMessage(), e);
        } finally {
            deleteDirectoryQuietly(pngDir);
            if (!zipped) {
                try {
                    Files.deleteIfExists(Paths.get(zipOutputPath));
                } catch (IOException ignored) {
                    // best-effort cleanup of a partial ZIP
                }
            }
        }
    }

    /**
     * Configures the docx4j font mapper for the XSL-FO pipelines.
     *
     * <p>Maps fonts that are not available to DejaVu Sans so FOP does not fall
     * back to non-embedded base-14 Type 1 fonts. The mapper must be set before
     * {@code FOSettings.setOpcPackage()}.</p>
     */
    private static void prepareFontMapperForFo(WordprocessingMLPackage wordPackage) {
        try {
            IdentityPlusMapper mapper = new IdentityPlusMapper();
            wordPackage.setFontMapper(mapper);

            PhysicalFont fallback = PhysicalFonts.get("DejaVu Sans");
            if (fallback != null) {
                for (String fontName : wordPackage.getMainDocumentPart().fontsInUse()) {
                    if (mapper.get(fontName) == null) {
                        mapper.put(fontName, fallback);
                        log.debug("Font '{}' not available — mapped to fallback '{}'",
                                fontName, fallback.getName());
                    }
                }
            }
        } catch (Exception e) {
            log.warn("Could not set up font mapper for FO export, " +
                     "bold/italic may not render correctly: {}", e.getMessage());
        }
    }

    /**
     * Internal HTML export via docx4j's XSLT-based HTML exporter.
     *
     * <p>Creates a temporary directory with {@code index.html} (plus
     * {@code index.html_files/} for image modes that need it), then packages
     * everything into a ZIP archive. In {@link HtmlImageMode#CID} mode the
     * images are written to {@code index.html_files/} and an
     * {@link HtmlImageManifest} is added next to {@code index.html}.
     */
    private static void exportToHtml(WordprocessingMLPackage wordPackage,
                                      String outputDir,
                                      String dirName,
                                      String zipOutputPath,
                                      HtmlExportOptions htmlOptions) {
        // Resolve table conditional formatting (borders, shading, text formatting)
        // before HTML export — same as PDF pipeline — because the XSLT exporter
        // doesn't resolve Word's tblStylePr/cnfStyle references.
        DocxTableStyleResolver.resolveTableConditionalFormatting(wordPackage);

        // Set up font mapper so the HTML exporter can resolve font families
        try {
            wordPackage.setFontMapper(new IdentityPlusMapper());
        } catch (Exception e) {
            log.warn("Could not set up font mapper for HTML export: {}", e.getMessage());
        }

        HtmlImageMode imageMode = (htmlOptions != null ? htmlOptions : HtmlExportOptions.defaults())
                .imageMode();

        Path htmlDir = Paths.get(outputDir, dirName);
        Path imageDir = htmlDir.resolve("index.html_files");
        try {
            Files.createDirectories(htmlDir);

            // Export HTML using docx4j
            HTMLSettings htmlSettings = Docx4J.createHTMLSettings();
            htmlSettings.setOpcPackage(wordPackage);
            htmlSettings.setFontMapper(wordPackage.getFontMapper());

            CidConversionImageHandler cidHandler = null;
            switch (imageMode) {
                case FILES -> {
                    Files.createDirectories(imageDir);
                    String imageDirPath = imageDir.toString();
                    htmlSettings.setImageDirPath(imageDirPath);
                    htmlSettings.setImageTargetUri("index.html_files/");
                    htmlSettings.setImageHandler(
                            new HTMLConversionImageHandler(imageDirPath, "index.html_files/", true));
                }
                case DATA_URI -> htmlSettings.setImageHandler(new DataUriConversionImageHandler());
                case CID -> {
                    Files.createDirectories(imageDir);
                    cidHandler = new CidConversionImageHandler("muban");
                    htmlSettings.setImageHandler(cidHandler);
                }
                case NONE -> htmlSettings.setImageHandler(new NoneImageHandler());
            }

            Path indexHtml = htmlDir.resolve("index.html");
            try (OutputStream os = new FileOutputStream(indexHtml.toFile())) {
                Docx4J.toHTML(htmlSettings, os, Docx4J.FLAG_EXPORT_PREFER_XSL);
            }

            if (cidHandler != null) {
                writeCidImages(cidHandler.getImages(), imageDir, htmlDir);
            }

            log.debug("HTML export completed with image mode {}", imageMode);

            // Package into ZIP archive
            zipDirectory(htmlDir, zipOutputPath);
        } catch (Exception e) {
            throw new MubanDocxException("EXPORT_FAILED",
                    "HTML export failed: " + e.getMessage(), e);
        } finally {
            // Clean up temporary HTML directory
            deleteDirectoryQuietly(htmlDir);
        }
    }

    /**
     * Writes the images collected by the {@code cid:} handler next to
     * {@code index.html} and records their Content-IDs in the manifest.
     */
    private static void writeCidImages(List<CidConversionImageHandler.CidImage> images,
                                       Path imageDir, Path htmlDir) throws IOException {
        List<HtmlImageManifest.Entry> entries = new ArrayList<>(images.size());
        for (CidConversionImageHandler.CidImage image : images) {
            String fileName = uniqueImageFileName(imageDir, image.getName());
            byte[] bytes = image.getBytes();
            Files.write(imageDir.resolve(fileName), bytes);
            entries.add(new HtmlImageManifest.Entry(
                    image.getContentId(),
                    "index.html_files/" + fileName,
                    image.getContentType(),
                    bytes.length));
        }
        HtmlImageManifest.write(htmlDir.resolve(HtmlImageManifest.FILE_NAME), entries);
        log.debug("CID image manifest written ({} image(s))", entries.size());
    }

    /**
     * Returns a file name that does not collide with an image already written in
     * this export (docx4j names images after their part, which is unique, but a
     * template may still carry same-named parts in different folders).
     */
    private static String uniqueImageFileName(Path imageDir, String name) {
        String candidate = name;
        int counter = 1;
        while (Files.exists(imageDir.resolve(candidate))) {
            candidate = counter++ + "-" + name;
        }
        return candidate;
    }

    /**
     * Image handler for {@link HtmlImageMode#NONE}: writes nothing and returns an
     * empty URI. The caller is responsible for removing the resulting empty image
     * elements (the Muban service strips them in HTML post-processing).
     */
    private static final class NoneImageHandler extends AbstractConversionImageHandler {

        NoneImageHandler() {
            super("", false);
        }

        @Override
        protected String handleInternalImage(AbstractWordXmlPicture picture,
                                             Relationship relationship,
                                             BinaryPart binaryPart) {
            return "";
        }

        @Override
        protected String createStoredImage(BinaryPart binaryPart, byte[] bytes) {
            return "";
        }

        @Override
        public boolean isInline() {
            return false;
        }
    }

    /**
     * Create a ZIP archive from a directory. Entries are stored with the
     * directory name as the root folder inside the ZIP.
     */
    private static void zipDirectory(Path sourceDir, String zipFilePath) throws IOException {
        try (ZipOutputStream zos = new ZipOutputStream(new FileOutputStream(zipFilePath))) {
            String rootName = sourceDir.getFileName().toString();
            Files.walkFileTree(sourceDir, new SimpleFileVisitor<>() {
                @Override
                public FileVisitResult preVisitDirectory(Path dir, BasicFileAttributes attrs)
                        throws IOException {
                    String relative = sourceDir.relativize(dir).toString().replace('\\', '/');
                    String entryName = rootName + "/" + relative;
                    if (!entryName.endsWith("/")) entryName += "/";
                    zos.putNextEntry(new ZipEntry(entryName));
                    zos.closeEntry();
                    return FileVisitResult.CONTINUE;
                }

                @Override
                public FileVisitResult visitFile(Path file, BasicFileAttributes attrs)
                        throws IOException {
                    String relative = sourceDir.relativize(file).toString().replace('\\', '/');
                    String entryName = rootName + "/" + relative;
                    zos.putNextEntry(new ZipEntry(entryName));
                    Files.copy(file, zos);
                    zos.closeEntry();
                    return FileVisitResult.CONTINUE;
                }
            });
        }
    }

    private static void deleteDirectoryQuietly(Path dir) {
        try {
            if (Files.exists(dir)) {
                Files.walkFileTree(dir, new SimpleFileVisitor<>() {
                    @Override
                    public FileVisitResult visitFile(Path file, BasicFileAttributes attrs)
                            throws IOException {
                        Files.delete(file);
                        return FileVisitResult.CONTINUE;
                    }

                    @Override
                    public FileVisitResult postVisitDirectory(Path d, IOException exc)
                            throws IOException {
                        Files.delete(d);
                        return FileVisitResult.CONTINUE;
                    }
                });
            }
        } catch (IOException e) {
            log.warn("Could not clean up temporary HTML directory {}: {}", dir, e.getMessage());
        }
    }

}
