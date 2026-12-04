// Copyright (c) 2001-2025 Aspose Pty Ltd. All Rights Reserved.
//
// This file is part of Aspose.Words. The source code in this file
// is only intended as a supplement to the documentation, and is provided
// "as is", without warranty of any kind, either expressed or implied.
//////////////////////////////////////////////////////////////////////////

package ApiExamples;

// ********* THIS FILE IS AUTO PORTED *********

import org.testng.annotations.Test;
import com.aspose.words.Document;
import com.aspose.words.SvgSaveOptions;
import com.aspose.words.SvgTextOutputMode;
import com.aspose.words.SaveFormat;
import com.aspose.ms.System.IO.Directory;
import com.aspose.words.IResourceSavingCallback;
import com.aspose.words.ResourceSavingArgs;
import com.aspose.ms.System.msConsole;
import com.aspose.words.OfficeMath;
import com.aspose.words.NodeType;
import com.aspose.ms.System.IO.MemoryStream;
import com.aspose.words.FontSettings;
import com.aspose.words.FontSourceBase;
import com.aspose.words.FileFontSource;
import com.aspose.words.DocumentBuilder;
import com.aspose.words.ExportFontFormat;
import com.aspose.ms.System.IO.File;
import org.testng.Assert;
import com.aspose.ms.NUnit.Framework.msAssert;
import com.aspose.ms.System.Text.RegularExpressions.Regex;
import com.aspose.ms.System.Text.RegularExpressions.Match;
import com.aspose.ms.System.IO.Path;
import com.aspose.ms.System.Convert;


@Test
public class ExSvgSaveOptions extends ApiExampleBase
{
    @Test
    public void saveLikeImage() throws Exception
    {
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

    @Test
    public void svgResourceFolder() throws Exception
    {
        //ExStart
        //ExFor:SvgSaveOptions
        //ExFor:SvgSaveOptions.ExportEmbeddedImages
        //ExFor:SvgSaveOptions.ResourceSavingCallback
        //ExFor:SvgSaveOptions.ResourcesFolder
        //ExFor:SvgSaveOptions.ResourcesFolderAlias
        //ExFor:SvgSaveOptions.SaveFormat
        //ExSummary:Shows how to manipulate and print the URIs of linked resources created while converting a document to .svg.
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

        Directory.createDirectory(options.getResourcesFolderAlias());

        doc.save(getArtifactsDir() + "SvgSaveOptions.SvgResourceFolder.svg", options);
        //ExEnd
    }

    //ExStart
    //ExFor:SvgSaveOptions
    //ExFor:SvgSaveOptions.ExportEmbeddedImages
    //ExFor:SvgSaveOptions.ResourceSavingCallback
    //ExFor:SvgSaveOptions.ResourcesFolder
    //ExFor:SvgSaveOptions.ResourcesFolderAlias
    //ExFor:SvgSaveOptions.SaveFormat
    //ExSummary:Shows how to manipulate and print the URIs of linked resources created while converting a document to .svg (ResourceUriPrinter).
    /// <summary>
    /// Counts and prints URIs of resources contained by as they are converted to .svg.
    /// </summary>
    private static class ResourceUriPrinter implements IResourceSavingCallback
    {
        public void /*IResourceSavingCallback.*/resourceSaving(ResourceSavingArgs args)
        {
            System.out.println("Resource #{++mSavedResourceCount} \"{args.ResourceFileName}\"");
            System.out.println("\t" + args.getResourceFileUri());
        }

        private int mSavedResourceCount;
    }
    //ExEnd

    @Test
    public void saveOfficeMath() throws Exception
    {
        //ExStart:SaveOfficeMath
        //GistId:a775441ecb396eea917a2717cb9e8f8f
        //ExFor:NodeRendererBase.Save(String, SvgSaveOptions)
        //ExFor:NodeRendererBase.Save(Stream, SvgSaveOptions)
        //ExSummary:Shows how to pass save options when rendering office math.
        Document doc = new Document(getMyDir() + "Office math.docx");

        OfficeMath math = (OfficeMath)doc.getChild(NodeType.OFFICE_MATH, 0, true);

        SvgSaveOptions options = new SvgSaveOptions();
        options.setTextOutputMode(SvgTextOutputMode.USE_PLACED_GLYPHS);

        math.getMathRenderer().save(getArtifactsDir() + "SvgSaveOptions.Output.svg", options);
        
        MemoryStream stream = new MemoryStream();
        try /*JAVA: was using*/
    	{
            math.getMathRenderer().save(stream, options);
    	}
        finally { if (stream != null) stream.close(); }
        //ExEnd:SaveOfficeMath
    }

    @Test
    public void maxImageResolution() throws Exception
    {
        //ExStart:MaxImageResolution
        //GistId:6e4482e7434754c31c6f2f6e4bf48bb1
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

    @Test
    public void useWebFonts() throws Exception
    {
        //ExStart:UseWebFonts
        //GistId:9d5c214992b3d914940d54f07c06d166
        //ExFor:SvgTextOutputMode.UseWebFonts
        //ExFor:SvgSaveOptions.ExportEmbeddedFonts
        //ExFor:SvgSaveOptions.FontFormat
        //ExSummary:Shows how to export SVG text with linked or embedded TrueType web fonts.
        Document doc = new Document();
        doc.setFontSettings(new FontSettings());
        doc.getFontSettings().setFontsSources(new FontSourceBase[] { new FileFontSource(getFontsDir() + "Arvo-Regular.ttf") });

        DocumentBuilder builder = new DocumentBuilder(doc);
        builder.getFont().setName("Arvo");
        builder.write("Text with a web font.");

        SvgSaveOptions options = new SvgSaveOptions();
        {
            options.setTextOutputMode(SvgTextOutputMode.UseWebFonts);
            options.setFontFormat(ExportFontFormat.TTF);
            options.setExportEmbeddedFonts(false);
        }

        // Save the font as a separate file referenced by the SVG.
        String linkedSvgPath = getArtifactsDir() + "SvgSaveOptions.UseWebFonts.Linked.svg";
        doc.save(linkedSvgPath, options);

        // Embed the font in the SVG as a Base64 data URI.
        String embeddedSvgPath = getArtifactsDir() + "SvgSaveOptions.UseWebFonts.Embedded.svg";
        options.ExportEmbeddedFonts = true;
        doc.save(embeddedSvgPath, options);
        //ExEnd:UseWebFonts

        String linkedSvg = File.readAllText(linkedSvgPath);
        String embeddedSvg = File.readAllText(embeddedSvgPath);
        Assert.areContainsSubstirng("@font-face", linkedSvg);
        Assert.areContainsSubstirng("@font-face", embeddedSvg);
        
        XNamespace svg = "http://www.w3.org/2000/svg";
        Assert.That(XDocument.Parse(linkedSvg, LoadOptions.PreserveWhitespace).Descendants(svg + "text")
            .Select(text => text.Value), areContainsSubstirng("Text with a web font.", );
        Assert.That(XDocument.Parse(embeddedSvg, LoadOptions.PreserveWhitespace).Descendants(svg + "text")
            .Select(text => text.Value), areContainsSubstirng("Text with a web font.", );

        Regex linkedFontPattern = new Regex("url\\(['\"]?([^'\"()]+\\.ttf)['\"]?\\)");
        Match linkedFont = linkedFontPattern.match(linkedSvg);
        Assert.assertTrue(linkedFont.getSuccess());
        Assert.assertFalse(linkedFontPattern.isMatch(embeddedSvg));
        byte[] linkedFontBytes = File.readAllBytes(Path.combine(getArtifactsDir(), linkedFont.getGroups().get(1).getValue()));

        Regex embeddedFontPattern = new Regex("url\\(['\"]?data:[^;,]+;base64,([A-Za-z0-9+/=]+)['\"]?\\)");
        Match embeddedFont = embeddedFontPattern.match(embeddedSvg);
        Assert.assertTrue(embeddedFont.getSuccess());
        Assert.assertFalse(embeddedFontPattern.isMatch(linkedSvg));
        
        byte[] embeddedFontBytes = Convert.fromBase64String(embeddedFont.getGroups().get(1).getValue());
        byte[] trueTypeSignature = { (byte) 0, (byte) 1, (byte) 0, (byte) 0 };
        Assert.assertEquals(trueTypeSignature, linkedFontBytes.Take(4));
        Assert.assertEquals(trueTypeSignature, embeddedFontBytes.Take(4));
    }
}

