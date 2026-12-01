package me.muban.docx;

import org.docx4j.TraversalUtil;
import org.docx4j.convert.out.fo.FOConversionImageHandler;
import org.docx4j.dml.CTBlip;
import org.docx4j.dml.CTOfficeArtExtension;
import org.docx4j.dml.CTOfficeArtExtensionList;
import org.docx4j.jaxb.McMode;
import org.docx4j.model.images.AbstractWordXmlPicture;
import org.docx4j.openpackaging.contenttype.ContentType;
import org.docx4j.openpackaging.exceptions.Docx4JException;
import org.docx4j.openpackaging.io3.stores.PartStore;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.openpackaging.parts.JaxbXmlPart;
import org.docx4j.openpackaging.parts.Part;
import org.docx4j.openpackaging.parts.XmlPart;
import org.docx4j.openpackaging.parts.WordprocessingML.BinaryPart;
import org.docx4j.relationships.Relationship;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.w3c.dom.Element;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.ArrayList;
import java.util.List;

import javax.xml.transform.OutputKeys;
import javax.xml.transform.Transformer;
import javax.xml.transform.TransformerException;
import javax.xml.transform.TransformerFactory;
import javax.xml.transform.dom.DOMSource;
import javax.xml.transform.stream.StreamResult;

/**
 * SVG support for the DOCX → PDF pipeline.
 *
 * <p>Word 2016+ stores an inserted SVG picture as {@code mc:AlternateContent}:
 * a {@code mc:Choice Requires="asvg"} branch carrying the vector image
 * ({@code a:blip} pointing at a PNG plus an {@code asvg:svgBlip} extension
 * pointing at the SVG), and an {@code mc:Fallback} branch carrying the plain
 * PNG. docx4j reads the {@code a:blip} reference and ignores the extension, so
 * the PDF used to receive the rasterised fallback.
 *
 * <p>This class closes that gap with two narrowly-scoped steps:
 * <ol>
 *   <li>{@link #promoteSvgBlips(WordprocessingMLPackage)} — rewrites
 *       {@code a:blip/@r:embed} to the SVG relationship wherever the
 *       {@code asvg:svgBlip} extension is present, so docx4j hands the SVG part
 *       to the image handler.</li>
 *   <li>{@link SvgImageHandler} — a {@link FOConversionImageHandler} that stores
 *       SVG parts as {@code .svg} files and returns their URI, which Apache FOP
 *       renders as vector graphics through Batik.</li>
 * </ol>
 *
 * <p>Documents without SVG are unaffected: step 1 changes nothing and step 2
 * delegates straight to the default handler.
 *
 * @since 1.11.0
 */
final class SvgImageSupport {

    private static final Logger log = LoggerFactory.getLogger(SvgImageSupport.class);

    /** Extension URI Office uses for the {@code asvg:svgBlip} element. */
    private static final String SVG_EXTENSION_URI =
            "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";

    private static final String RELATIONSHIPS_NS =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    private SvgImageSupport() {
    }

    /**
     * Rewrites every {@code a:blip} that carries an {@code asvg:svgBlip}
     * extension so that it references the SVG part instead of the raster
     * fallback.
     *
     * @param wordPackage the document to inspect (modified in place)
     * @return number of pictures switched to their SVG representation
     */
    static int promoteSvgBlips(WordprocessingMLPackage wordPackage) {
        // Step 0: docx4j has no part class for image/svg+xml, so it loads the SVG as a
        // plain Part and AbstractWordXmlPicture.handleImageRel() drops the picture with
        // "Invalid part type". Re-expose the same bytes as a BinaryPart first.
        exposeSvgPartsAsBinary(wordPackage);

        // Pass 1: collect fallback-relationship -> SVG-relationship pairs from every
        // picture that carries the asvg:svgBlip extension.
        java.util.Map<String, String> svgByFallbackRel = new java.util.HashMap<>();
        List<CTBlip> allBlips = new ArrayList<>();
        for (Part part : wordPackage.getParts().getParts().values()) {
            if (!(part instanceof JaxbXmlPart<?> jaxbPart)) {
                continue;
            }
            Object root;
            try {
                root = jaxbPart.getJaxbElement();
            } catch (RuntimeException e) {
                continue;
            }
            if (root == null) {
                continue;
            }
            List<CTBlip> blips = collectBlips(root);
            allBlips.addAll(blips);
            for (CTBlip blip : blips) {
                String svgRelId = svgRelId(blip);
                if (svgRelId != null && blip.getEmbed() != null) {
                    svgByFallbackRel.put(blip.getEmbed(), svgRelId);
                }
            }
        }
        if (svgByFallbackRel.isEmpty()) {
            return 0;
        }

        // Pass 2: rewrite every blip that points at a raster fallback - including the
        // mc:Fallback branch, which is the one docx4j actually renders.
        int promoted = 0;
        for (CTBlip blip : allBlips) {
            String svgRelId = svgByFallbackRel.get(blip.getEmbed());
            if (svgRelId != null && !svgRelId.equals(blip.getEmbed())) {
                log.debug("Promoting SVG blip: {} -> {}", blip.getEmbed(), svgRelId);
                blip.setEmbed(svgRelId);
                promoted++;
            }
        }
        if (promoted > 0) {
            log.debug("Promoted {} SVG picture reference(s) to their vector representation", promoted);
        }
        return promoted;
    }

    /**
     * Replaces every non-binary part whose content type is {@code image/svg+xml}
     * with an equivalent {@link BinaryPart} of the same name, so the rest of the
     * conversion treats it like any other picture.
     *
     * <p>The bytes are taken from the package's source part store - the plain
     * {@code Part} docx4j created keeps none. When the store is no longer
     * available the part is left untouched: the document then renders as before
     * (raster fallback), which is worse than vector but never worse than today.</p>
     */
    private static void exposeSvgPartsAsBinary(WordprocessingMLPackage wordPackage) {
        List<Part> svgParts = new ArrayList<>();
        for (Part part : wordPackage.getParts().getParts().values()) {
            if (part instanceof BinaryPart) {
                continue;
            }
            if (looksLikeSvg(part)) {
                svgParts.add(part);
            }
        }
        for (Part part : svgParts) {
            byte[] data = readPartBytes(wordPackage, part);
            if (data == null || data.length == 0) {
                log.warn("SVG part {} (class {}) could not be read back from the package; "
                                + "its raster fallback will be used",
                        part.getPartName(), part.getClass().getName());
                continue;
            }
            try {
                BinaryPart binary = new BinaryPart(part.getPartName());
                String contentType = part.getContentType();
                binary.setContentType(new ContentType(
                        contentType == null || contentType.isBlank() ? "image/svg+xml" : contentType));
                // docx4j's preprocess step queries the relationship type of every part; a
                // programmatically built part starts without one and NPEs there.
                binary.setRelationshipType(part.getRelationshipType());
                binary.setPackage(wordPackage);
                binary.setBinaryData(data);
                wordPackage.getParts().put(binary);
                log.debug("SVG part {} exposed as a binary part ({} bytes)",
                        part.getPartName(), data.length);
            } catch (Exception e) {
                log.warn("Cannot expose SVG part {} as a binary part: {}", part.getPartName(),
                        e.getMessage());
            }
        }
    }

    private static boolean looksLikeSvg(Part part) {
        String contentType = part.getContentType();
        if (contentType != null && contentType.toLowerCase().contains("svg")) {
            return true;
        }
        return part.getPartName() != null
                && part.getPartName().getName().toLowerCase().endsWith(".svg");
    }

    private static byte[] readPartBytes(WordprocessingMLPackage wordPackage, Part part) {
        // docx4j parses an unknown part as XML, so the SVG document is still in memory - 
        // serialise it back rather than re-reading the package.
        if (part instanceof XmlPart xmlPart) {
            try {
                byte[] serialized = serialize(xmlPart.getDocument());
                if (serialized != null && serialized.length > 0) {
                    return serialized;
                }
            } catch (Docx4JException | RuntimeException e) {
                log.debug("Cannot serialise {}: {}", part.getPartName(), e.getMessage());
            }
        }
        try {
            PartStore store = wordPackage.getSourcePartStore();
            if (store == null || part.getPartName() == null) {
                return null;
            }
            try (InputStream in = store.loadPart(part.getPartName().getName())) {
                return in == null ? null : in.readAllBytes();
            }
        } catch (IOException | Docx4JException | RuntimeException e) {
            log.debug("Cannot read {} from the source part store: {}",
                    part.getPartName(), e.getMessage());
            return null;
        }
    }

    private static byte[] serialize(org.w3c.dom.Document document) {
        if (document == null) {
            return null;
        }
        try {
            Transformer transformer = TransformerFactory.newInstance().newTransformer();
            transformer.setOutputProperty(OutputKeys.ENCODING, StandardCharsets.UTF_8.name());
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            transformer.transform(new DOMSource(document), new StreamResult(out));
            return out.toByteArray();
        } catch (TransformerException | RuntimeException e) {
            log.debug("Cannot serialise an SVG document: {}", e.getMessage());
            return null;
        }
    }

    /**
     * Depth-first search for {@link CTBlip} instances in the JAXB object graph.
     * Uses reflection over fields so it reaches pictures nested in
     * {@code mc:AlternateContent}, tables, headers and footers alike.
     */
    private static List<CTBlip> collectBlips(Object root) {
        List<CTBlip> found = new ArrayList<>();
        java.util.IdentityHashMap<Object, Boolean> seen = new java.util.IdentityHashMap<>();
        collectBlips(root, found, seen, 0);
        return found;
    }

    private static void collectBlips(Object node, List<CTBlip> found,
                                     java.util.IdentityHashMap<Object, Boolean> seen, int depth) {
        if (node == null || depth > 40 || seen.put(node, Boolean.TRUE) != null) {
            return;
        }
        if (node instanceof CTBlip blip) {
            found.add(blip);
        }
        List<Object> children;
        try {
            // McMode.ALL: visit both mc:Choice and mc:Fallback — the svgBlip lives in the
            // Choice branch, which docx4j's default (READ) traversal would skip.
            children = TraversalUtil.getChildrenImpl(node, McMode.ALL);
        } catch (RuntimeException e) {
            return;
        }
        if (children == null) {
            return;
        }
        for (Object child : children) {
            collectBlips(child, found, seen, depth + 1);
        }
    }

    /**
     * Extracts the relationship id stored in the {@code asvg:svgBlip}
     * extension of a blip, or {@code null} when the picture has no SVG variant.
     */
    private static String svgRelId(CTBlip blip) {
        CTOfficeArtExtensionList extLst = blip.getExtLst();
        if (extLst == null || extLst.getExt().isEmpty()) {
            return null;
        }
        for (CTOfficeArtExtension ext : extLst.getExt()) {
            if (ext == null || !SVG_EXTENSION_URI.equals(ext.getUri())) {
                continue;
            }
            String relId = readEmbed(ext.getAny());
            if (relId != null) {
                return relId;
            }
        }
        return null;
    }

    /**
     * Reads {@code r:embed} from the extension payload. JAXB may hand the payload
     * over as a {@code CTSVGBlip} wrapped in a {@code JAXBElement} (when the SVG
     * namespace is registered) or as a plain DOM {@link Element} (when it is not).
     * Reflection keeps this independent of the javax/jakarta JAXB flavour in use.
     */
    private static String readEmbed(Object any) {
        if (any == null) {
            return null;
        }
        if (any instanceof Element element) {
            String value = element.getAttributeNS(RELATIONSHIPS_NS, "embed");
            return value == null || value.isBlank() ? null : value;
        }
        try {
            Object value = any.getClass().getMethod("getValue").invoke(any);
            if (value == null) {
                return null;
            }
            Object embed = value.getClass().getMethod("getEmbed").invoke(value);
            return embed instanceof String s && !s.isBlank() ? s : null;
        } catch (ReflectiveOperationException | RuntimeException e) {
            return null;
        }
    }

    /**
     * Image handler for XSL-FO export that keeps SVG images as files (rendered by
     * FOP/Batik as vector graphics) and delegates everything else to docx4j.
     */
    static final class SvgImageHandler extends FOConversionImageHandler {

        private static final Logger svgLog = LoggerFactory.getLogger(SvgImageHandler.class);

        SvgImageHandler(String imageDirPath) {
            // includeUUID=true: the default for docx4j's own handler, and what keeps two
            // concurrent exports sharing an image directory from overwriting each other.
            super(imageDirPath, true);
        }

        @Override
        public String handleImage(AbstractWordXmlPicture picture, Relationship relationship,
                                  BinaryPart part) throws Docx4JException {
            if (isSvg(part)) {
                try {
                    File dir = imageDirPath != null
                            ? new File(imageDirPath)
                            : Files.createTempDirectory("muban-svg").toFile();
                    if (!dir.exists() && !dir.mkdirs()) {
                        throw new IOException("Cannot create image directory: " + dir);
                    }
                    String name = (relationship != null ? relationship.getId() : "svg") + ".svg";
                    if (includeUUID) {
                        name = java.util.UUID.randomUUID() + "-" + name;
                    }
                    File target = new File(dir, name);
                    Files.write(target.toPath(), part.getBytes());
                    svgLog.debug("SVG image stored for FOP: {}", target);
                    return setupImageUri(target);
                } catch (IOException e) {
                    throw new Docx4JException("Cannot store SVG image for PDF export", e);
                }
            }
            return super.handleImage(picture, relationship, part);
        }

        private static boolean isSvg(BinaryPart part) {
            if (part == null) {
                return false;
            }
            String contentType = part.getContentType();
            if (contentType != null && contentType.toLowerCase().contains("svg")) {
                return true;
            }
            String name = part.getPartName() != null ? part.getPartName().getName() : "";
            return name.toLowerCase().endsWith(".svg");
        }
    }
}
