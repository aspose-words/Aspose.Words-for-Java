package Examples;

//////////////////////////////////////////////////////////////////////////
// Copyright (c) 2001-2025 Aspose Pty Ltd. All Rights Reserved.
//
// This file is part of Aspose.Words. The source code in this file
// is only intended as a supplement to the documentation, and is provided
// "as is", without warranty of any kind, either expressed or implied.
//////////////////////////////////////////////////////////////////////////

import com.aspose.words.*;
import org.testng.Assert;
import org.testng.annotations.Test;
import org.xml.sax.InputSource;

import javax.xml.parsers.DocumentBuilderFactory;
import java.io.File;
import java.io.StringReader;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.text.MessageFormat;
import java.util.Base64;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

@Test
public class ExSvgSaveOptions extends ApiExampleBase {
    @Test
    public void saveLikeImage() throws Exception {
        //ExStart
        //ExFor:SvgSaveOptions.FitToViewPort
        //ExFor:SvgSaveOptions.ShowPageBorder
        //ExFor:SvgSaveOptions.TextOutputMode
        //ExFor:SvgTextOutputMode
        //ExSummary:Shows how to mimic the properties of images when converting a .docx document to .svg.
        Document doc = new Document(getMyDir() + "Document.docx");

        // Configure the SvgSaveOptions object to save with no page borders or selectable text.
        SvgSaveOptions options = new SvgSaveOptions();
        {
            options.setFitToViewPort(true);
            options.setShowPageBorder(false);
            options.setTextOutputMode(SvgTextOutputMode.USE_PLACED_GLYPHS);
        }

        doc.save(getArtifactsDir() + "SvgSaveOptions.SaveLikeImage.svg", options);
        //ExEnd
    }

    //ExStart
    //ExFor:SvgSaveOptions
    //ExFor:SvgSaveOptions.ExportEmbeddedImages
    //ExFor:SvgSaveOptions.ResourceSavingCallback
    //ExFor:SvgSaveOptions.ResourcesFolder
    //ExFor:SvgSaveOptions.ResourcesFolderAlias
    //ExFor:SvgSaveOptions.SaveFormat
    //ExSummary:Shows how to manipulate and print the URIs of linked resources created while converting a document to .svg.
    @Test //ExSkip
    public void svgResourceFolder() throws Exception {
        Document doc = new Document(getMyDir() + "Rendering.docx");

        SvgSaveOptions options = new SvgSaveOptions();
        {
            options.setSaveFormat(SaveFormat.SVG);
            options.setExportEmbeddedImages(false);
            options.setResourcesFolder(getArtifactsDir() + "SvgResourceFolder");
            options.setResourcesFolderAlias(getArtifactsDir() + "SvgResourceFolderAlias");
            options.setShowPageBorder(false);

            options.setResourceSavingCallback(new ResourceUriPrinter());
        }

        new File(options.getResourcesFolderAlias()).mkdir();

        doc.save(getArtifactsDir() + "SvgSaveOptions.SvgResourceFolder.svg", options);
    }

    /// <summary>
    /// Counts and prints URIs of resources contained by as they are converted to .svg.
    /// </summary>
    private static class ResourceUriPrinter implements IResourceSavingCallback {
        public void resourceSaving(ResourceSavingArgs args) {
            System.out.println(MessageFormat.format("Resource #{0} \"{1}\"", ++mSavedResourceCount, args.getResourceFileName()));
            System.out.println("\t" + args.getResourceFileUri());
        }

        private int mSavedResourceCount;
    }
    //ExEnd

    @Test
    public void saveOfficeMath() throws Exception
    {
        //ExStart:SaveOfficeMath
        //GistId:9c17d666c47318436785490829a3984f
        //ExFor:NodeRendererBase.Save(String, SvgSaveOptions)
        //ExFor:NodeRendererBase.Save(Stream, SvgSaveOptions)
        //ExSummary:Shows how to pass save options when rendering office math.
        Document doc = new Document(getMyDir() + "Office math.docx");

        OfficeMath math = (OfficeMath)doc.getChild(NodeType.OFFICE_MATH, 0, true);

        SvgSaveOptions options = new SvgSaveOptions();
        options.setTextOutputMode(SvgTextOutputMode.USE_PLACED_GLYPHS);

        math.getMathRenderer().save(getArtifactsDir() + "SvgSaveOptions.Output.svg", options);
        //ExEnd:SaveOfficeMath
    }

    @Test
    public void maxImageResolution() throws Exception
    {
        //ExStart:MaxImageResolution
        //GistId:f99d87e10ab87a581c52206321d8b617
        //ExFor:ShapeBase.SoftEdge
        //ExFor:SoftEdgeFormat.Radius
        //ExFor:SoftEdgeFormat.Remove
        //ExFor:SvgSaveOptions.MaxImageResolution
        //ExSummary:Shows how to set limit for image resolution.
        Document doc = new Document(getMyDir() + "Rendering.docx");

        SvgSaveOptions saveOptions = new SvgSaveOptions();
        saveOptions.setMaxImageResolution(72);

        doc.save(getArtifactsDir() + "SvgSaveOptions.MaxImageResolution.svg", saveOptions);
        //ExEnd:MaxImageResolution
    }

    @Test
    public void idPrefixSvg() throws Exception
    {
        //ExStart:IdPrefixSvg
        //GistId:f86d49dc0e6781b93e576539a01e6ca2
        //ExFor:SvgSaveOptions.IdPrefix
        //ExSummary:Shows how to add a prefix that is prepended to all generated element IDs (svg).
        Document doc = new Document(getMyDir() + "Id prefix.docx");

        SvgSaveOptions saveOptions = new SvgSaveOptions();
        saveOptions.setIdPrefix("pfx1_");

        doc.save(getArtifactsDir() + "SvgSaveOptions.IdPrefixSvg.html", saveOptions);
        //ExEnd:IdPrefixSvg
    }

    @Test
    public void removeJavaScriptFromLinksSvg() throws Exception
    {
        //ExStart:RemoveJavaScriptFromLinksSvg
        //GistId:f86d49dc0e6781b93e576539a01e6ca2
        //ExFor:SvgSaveOptions.RemoveJavaScriptFromLinks
        //ExSummary:Shows how to remove JavaScript from the links (svg).
        Document doc = new Document(getMyDir() + "JavaScript in HREF.docx");

        SvgSaveOptions saveOptions = new SvgSaveOptions();
        saveOptions.setRemoveJavaScriptFromLinks(true);

        doc.save(getArtifactsDir() + "SvgSaveOptions.RemoveJavaScriptFromLinksSvg.html", saveOptions);
        //ExEnd:RemoveJavaScriptFromLinksSvg
    }

    @Test (enabled = false, description = "Release 26.12 feature")
    public void useWebFonts() throws Exception {
        //ExStart:UseWebFonts
        //GistId:9d5c214992b3d914940d54f07c06d166
        //ExFor:SvgTextOutputMode.UseWebFonts
        //ExFor:SvgSaveOptions.ExportEmbeddedFonts
        //ExFor:SvgSaveOptions.FontFormat
        //ExSummary:Shows how to export SVG text with linked or embedded TrueType web fonts.
        Document doc = new Document();
        doc.setFontSettings(new FontSettings());
        doc.getFontSettings().setFontsSources(new FontSourceBase[] {
                new FileFontSource(getFontsDir() + "Arvo-Regular.ttf")
        });

        String expectedText = "Text with a web font.";
        DocumentBuilder builder = new DocumentBuilder(doc);
        builder.getFont().setName("Arvo");
        builder.write(expectedText);

        SvgSaveOptions options = new SvgSaveOptions();
//        options.setTextOutputMode(SvgTextOutputMode.UseWebFonts);
//        options.setFontFormat(ExportFontFormat.TTF);
//        options.setExportEmbeddedFonts(false);

        // Save the font as a separate file referenced by the SVG.
        String linkedSvgPath = getArtifactsDir() + "SvgSaveOptions.UseWebFonts.Linked.svg";
//        doc.save(linkedSvgPath, options);

        // Embed the font in the SVG as a Base64 data URI.
        String embeddedSvgPath = getArtifactsDir() + "SvgSaveOptions.UseWebFonts.Embedded.svg";
//        options.setExportEmbeddedFonts(true);
        doc.save(embeddedSvgPath, options);
        //ExEnd:UseWebFonts

        Path linkedSvgFile = Paths.get(linkedSvgPath);
        String linkedSvg = new String(Files.readAllBytes(linkedSvgFile), StandardCharsets.UTF_8);
        String embeddedSvg = new String(
                Files.readAllBytes(Paths.get(embeddedSvgPath)), StandardCharsets.UTF_8);

        Assert.assertTrue(linkedSvg.contains("@font-face"));
        Assert.assertTrue(embeddedSvg.contains("@font-face"));
        Assert.assertTrue(containsSvgText(linkedSvg, expectedText));
        Assert.assertTrue(containsSvgText(embeddedSvg, expectedText));

        Pattern linkedFontPattern = Pattern.compile(
                "url\\(\\s*['\"]?([^'\"()]+\\.ttf)['\"]?\\s*\\)");
        Matcher linkedFont = linkedFontPattern.matcher(linkedSvg);
        Assert.assertTrue(linkedFont.find());
        Assert.assertFalse(linkedFontPattern.matcher(embeddedSvg).find());

        Path linkedFontFile = linkedSvgFile.resolveSibling(linkedFont.group(1));
        byte[] linkedFontBytes = Files.readAllBytes(linkedFontFile);

        Pattern embeddedFontPattern = Pattern.compile(
                "url\\(\\s*['\"]?data:[^;,]+;base64,([A-Za-z0-9+/=]+)['\"]?\\s*\\)");
        Matcher embeddedFont = embeddedFontPattern.matcher(embeddedSvg);
        Assert.assertTrue(embeddedFont.find());
        Assert.assertFalse(embeddedFontPattern.matcher(linkedSvg).find());

        byte[] embeddedFontBytes = Base64.getDecoder().decode(embeddedFont.group(1));
        Assert.assertTrue(hasTrueTypeSignature(linkedFontBytes));
        Assert.assertTrue(hasTrueTypeSignature(embeddedFontBytes));
    }

    private static boolean containsSvgText(String svg, String expectedText) throws Exception {
        DocumentBuilderFactory factory = DocumentBuilderFactory.newInstance();
        factory.setNamespaceAware(true);

        org.w3c.dom.NodeList textNodes = factory.newDocumentBuilder()
                .parse(new InputSource(new StringReader(svg)))
                .getElementsByTagNameNS("http://www.w3.org/2000/svg", "text");

        for (int i = 0; i < textNodes.getLength(); i++) {
            if (textNodes.item(i).getTextContent().contains(expectedText)) {
                return true;
            }
        }
        return false;
    }

    private static boolean hasTrueTypeSignature(byte[] fontBytes) {
        return fontBytes.length >= 4
                && fontBytes[0] == 0
                && fontBytes[1] == 1
                && fontBytes[2] == 0
                && fontBytes[3] == 0;
    }
}
