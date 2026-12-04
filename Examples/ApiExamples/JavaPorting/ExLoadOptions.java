// Copyright (c) 2001-2025 Aspose Pty Ltd. All Rights Reserved.
//
// This file is part of Aspose.Words. The source code in this file
// is only intended as a supplement to the documentation, and is provided
// "as is", without warranty of any kind, either expressed or implied.
//////////////////////////////////////////////////////////////////////////

package ApiExamples;

// ********* THIS FILE IS AUTO PORTED *********

import org.testng.annotations.Test;
import com.aspose.words.LoadOptions;
import com.aspose.words.Document;
import com.aspose.words.IResourceLoadingCallback;
import com.aspose.words.ResourceLoadingAction;
import com.aspose.words.ResourceLoadingArgs;
import com.aspose.words.ResourceType;
import com.aspose.ms.System.msConsole;
import com.aspose.ms.System.IO.File;
import org.testng.Assert;
import com.aspose.words.NodeType;
import com.aspose.ms.NUnit.Framework.msAssert;
import com.aspose.ms.System.Text.Encoding;
import com.aspose.words.SaveFormat;
import com.aspose.words.FontSettings;
import com.aspose.words.MsWordVersion;
import java.util.ArrayList;
import com.aspose.words.WarningInfo;
import com.aspose.words.IWarningCallback;
import com.aspose.words.WarningType;
import com.aspose.words.WarningSource;
import com.aspose.ms.System.IO.Directory;
import com.aspose.words.EditingLanguage;
import com.aspose.words.Shape;
import com.aspose.words.ShapeType;
import com.aspose.words.ImageType;
import com.aspose.words.FileFormatInfo;
import com.aspose.words.FileFormatUtil;
import com.aspose.words.LoadFormat;
import com.aspose.words.IDocumentLoadingCallback;
import java.util.Date;
import com.aspose.ms.System.DateTime;
import com.aspose.words.DocumentLoadingArgs;
import com.aspose.words.DocumentRecoveryMode;
import org.testng.annotations.DataProvider;


@Test
public class ExLoadOptions extends ApiExampleBase
{
    @Test
    public void loadOptionsCallback() throws Exception
    {
        //ExStart
        //ExFor:LoadOptions.ResourceLoadingCallback
        //ExSummary:Shows how to handle external resources when loading Html documents.
        LoadOptions loadOptions = new LoadOptions();
        loadOptions.setResourceLoadingCallback(new HtmlLinkedResourceLoadingCallback());

        // When we load the document, our callback will handle linked resources such as CSS stylesheets and images.
        Document doc = new Document(getMyDir() + "Images.html", loadOptions);
        doc.save(getArtifactsDir() + "LoadOptions.LoadOptionsCallback.pdf");
        //ExEnd
    }

    //ExStart
    //ExFor:LoadOptions.ResourceLoadingCallback
    //ExSummary:Shows how to handle external resources when loading Html documents (HtmlLinkedResourceLoadingCallback).
    /// <summary>
    /// Prints the filenames of all external stylesheets and substitutes all images of a loaded html document.
    /// </summary>
    private static class HtmlLinkedResourceLoadingCallback implements IResourceLoadingCallback
    {
        public /*ResourceLoadingAction*/int resourceLoading(ResourceLoadingArgs args) throws Exception
        {
            switch (args.getResourceType())
            {
                case ResourceType.CSS_STYLE_SHEET:
                    System.out.println("External CSS Stylesheet found upon loading: {args.OriginalUri}");
                    return ResourceLoadingAction.DEFAULT;
                case ResourceType.IMAGE:
                    System.out.println("External Image found upon loading: {args.OriginalUri}");

                    final String NEW_IMAGE_FILENAME = "Logo.jpg";
                    System.out.println("\tImage will be substituted with: {newImageFilename}");

                    byte[] imageBytes = File.readAllBytes(getImageDir() + NEW_IMAGE_FILENAME);
                    args.setData(imageBytes);

                    return ResourceLoadingAction.USER_PROVIDED;
            }

            return ResourceLoadingAction.DEFAULT;
        }
    }
    //ExEnd

    @Test (dataProvider = "convertShapeToOfficeMathDataProvider")
    public void convertShapeToOfficeMath(boolean isConvertShapeToOfficeMath) throws Exception
    {
        //ExStart
        //ExFor:LoadOptions.ConvertShapeToOfficeMath
        //ExSummary:Shows how to convert EquationXML shapes to Office Math objects.
        LoadOptions loadOptions = new LoadOptions();

        // Use this flag to specify whether to convert the shapes with EquationXML attributes
        // to Office Math objects and then load the document.
        loadOptions.setConvertShapeToOfficeMath(isConvertShapeToOfficeMath);

        Document doc = new Document(getMyDir() + "Math shapes.docx", loadOptions);

        if (isConvertShapeToOfficeMath)
        {
            Assert.assertEquals(16, doc.getChildNodes(NodeType.SHAPE, true).getCount());
            Assert.assertEquals(34, doc.getChildNodes(NodeType.OFFICE_MATH, true).getCount());
        }
        else
        {
            Assert.assertEquals(24, doc.getChildNodes(NodeType.SHAPE, true).getCount());
            Assert.assertEquals(0, doc.getChildNodes(NodeType.OFFICE_MATH, true).getCount());
        }
        //ExEnd
    }

	//JAVA-added data provider for test method
	@DataProvider(name = "convertShapeToOfficeMathDataProvider")
	public static Object[][] convertShapeToOfficeMathDataProvider() throws Exception
	{
		return new Object[][]
		{
			{true},
			{false},
		};
	}

    @Test
    public void setEncoding() throws Exception
    {
        //ExStart
        //ExFor:LoadOptions.Encoding
        //ExSummary:Shows how to set the encoding with which to open a document.
        LoadOptions loadOptions = new LoadOptions();
        {
            loadOptions.setEncoding(Encoding.getASCII());
        }

        // Load the document while passing the LoadOptions object, then verify the document's contents.
        Document doc = new Document(getMyDir() + "English text.txt", loadOptions);

        Assert.assertTrue(doc.toString(SaveFormat.TEXT).contains("This is a sample text in English."));
        //ExEnd
    }

    @Test
    public void fontSettings() throws Exception
    {
        //ExStart
        //ExFor:LoadOptions.FontSettings
        //ExSummary:Shows how to apply font substitution settings while loading a document. 
        // Create a FontSettings object that will substitute the "Times New Roman" font
        // with the font "Arvo" from our "MyFonts" folder.
        FontSettings fontSettings = new FontSettings();
        fontSettings.setFontsFolder(getFontsDir(), false);
        fontSettings.getSubstitutionSettings().getTableSubstitution().addSubstitutes("Times New Roman", "Arvo");

        // Set that FontSettings object as a property of a newly created LoadOptions object.
        LoadOptions loadOptions = new LoadOptions();
        loadOptions.setFontSettings(fontSettings);

        // Load the document, then render it as a PDF with the font substitution.
        Document doc = new Document(getMyDir() + "Document.docx", loadOptions);

        doc.save(getArtifactsDir() + "LoadOptions.FontSettings.pdf");
        //ExEnd
    }

    @Test
    public void loadOptionsMswVersion() throws Exception
    {
        //ExStart
        //ExFor:LoadOptions.MswVersion
        //ExSummary:Shows how to emulate the loading procedure of a specific Microsoft Word version during document loading.
        // By default, Aspose.Words load documents according to Microsoft Word 2019 specification.
        LoadOptions loadOptions = new LoadOptions();

        Assert.assertEquals(MsWordVersion.WORD_2019, loadOptions.getMswVersion());

        // This document is missing the default paragraph formatting style.
        // This default style will be regenerated when we load the document either with Microsoft Word or Aspose.Words.
        loadOptions.setMswVersion(MsWordVersion.WORD_2007);
        Document doc = new Document(getMyDir() + "Document.docx", loadOptions);

        // The style's line spacing will have this value when loaded by Microsoft Word 2007 specification.
        Assert.assertEquals(12.95d, 0.01d, doc.getStyles().getDefaultParagraphFormat().getLineSpacing());
        //ExEnd
    }

    @Test
    public void loadOptionsWarningCallback() throws Exception
    {
        //ExStart
        //ExFor:LoadOptions.WarningCallback
        //ExSummary:Shows how to print and store warnings that occur during document loading.
        // Create a new LoadOptions object and set its WarningCallback attribute
        // as an instance of our IWarningCallback implementation.
        LoadOptions loadOptions = new LoadOptions();
        loadOptions.setWarningCallback(new DocumentLoadingWarningCallback());

        // Our callback will print all warnings that come up during the load operation.
        Document doc = new Document(getMyDir() + "Document.docx", loadOptions);

        ArrayList<WarningInfo> warnings = ((DocumentLoadingWarningCallback)loadOptions.getWarningCallback()).getWarnings();
        Assert.assertEquals(2, warnings.size());
        testLoadOptionsWarningCallback(warnings); //ExSkip
        //ExEnd
    }

    //ExStart
    //ExFor:LoadOptions.WarningCallback
    //ExSummary:Shows how to print and store warnings that occur during document loading (DocumentLoadingWarningCallback).
    /// <summary>
    /// IWarningCallback that prints warnings and their details as they arise during document loading.
    /// </summary>
    private static class DocumentLoadingWarningCallback implements IWarningCallback
    {
        public void warning(WarningInfo info)
        {
            System.out.println("Warning: {info.WarningType}");
            System.out.println("\tSource: {info.Source}");
            System.out.println("\tDescription: {info.Description}");
            mWarnings.add(info);
        }

        public ArrayList<WarningInfo> getWarnings()
        {
            return mWarnings;
        }

        private /*final*/ ArrayList<WarningInfo> mWarnings = new ArrayList<WarningInfo>();
    }
    //ExEnd

    private static void testLoadOptionsWarningCallback(ArrayList<WarningInfo> warnings)
    {
        Assert.assertEquals(WarningType.MINOR_FORMATTING_LOSS, warnings.get(0).getWarningType());
        Assert.assertEquals(WarningSource.DOCX, warnings.get(0).getSource());
        Assert.assertEquals("Import of element 'shapedefaults' is not supported in Docx format by Aspose.Words.", warnings.get(0).getDescription());

        Assert.assertEquals(WarningType.MINOR_FORMATTING_LOSS, warnings.get(1).getWarningType());
        Assert.assertEquals(WarningSource.DOCX, warnings.get(1).getSource());
        Assert.assertEquals("Import of element 'extraClrSchemeLst' is not supported in Docx format by Aspose.Words.", warnings.get(1).getDescription());
    }

    @Test
    public void tempFolder() throws Exception
    {
        //ExStart
        //ExFor:LoadOptions.TempFolder
        //ExSummary:Shows how to use the hard drive instead of memory when loading a document.
        // When we load a document, various elements are temporarily stored in memory as the save operation occurs.
        // We can use this option to use a temporary folder in the local file system instead,
        // which will reduce our application's memory overhead.
        LoadOptions options = new LoadOptions();
        options.setTempFolder(getArtifactsDir() + "TempFiles");

        // The specified temporary folder must exist in the local file system before the load operation.
        Directory.createDirectory(options.getTempFolder());

        Document doc = new Document(getMyDir() + "Document.docx", options);

        // The folder will persist with no residual contents from the load operation.
        Assert.assertEquals(0, Directory.getFiles(options.getTempFolder()).length);
        //ExEnd
    }

    @Test
    public void addEditingLanguage() throws Exception
    {
        //ExStart
        //ExFor:LanguagePreferences
        //ExFor:LanguagePreferences.AddEditingLanguage(EditingLanguage)
        //ExFor:LoadOptions.LanguagePreferences
        //ExFor:EditingLanguage
        //ExSummary:Shows how to apply language preferences when loading a document.
        LoadOptions loadOptions = new LoadOptions();
        loadOptions.getLanguagePreferences().addEditingLanguage(EditingLanguage.JAPANESE);

        Document doc = new Document(getMyDir() + "No default editing language.docx", loadOptions);

        int localeIdFarEast = doc.getStyles().getDefaultFont().getLocaleIdFarEast();
        System.out.println(localeIdFarEast == (int)EditingLanguage.JAPANESE
                ? "The document either has no any FarEast language set in defaults or it was set to Japanese originally."
                : "The document default FarEast language was set to another than Japanese language originally, so it is not overridden.");
        //ExEnd

        Assert.assertEquals((int)EditingLanguage.JAPANESE, doc.getStyles().getDefaultFont().getLocaleIdFarEast());

        doc = new Document(getMyDir() + "No default editing language.docx");

        Assert.assertEquals((int)EditingLanguage.ENGLISH_US, doc.getStyles().getDefaultFont().getLocaleIdFarEast());
    }

    @Test
    public void setEditingLanguageAsDefault() throws Exception
    {
        //ExStart
        //ExFor:LanguagePreferences.DefaultEditingLanguage
        //ExSummary:Shows how set a default language when loading a document.
        LoadOptions loadOptions = new LoadOptions();
        loadOptions.getLanguagePreferences().setDefaultEditingLanguage(EditingLanguage.RUSSIAN);

        Document doc = new Document(getMyDir() + "No default editing language.docx", loadOptions);

        int localeId = doc.getStyles().getDefaultFont().getLocaleId();
        System.out.println(localeId == (int)EditingLanguage.RUSSIAN
                ? "The document either has no any language set in defaults or it was set to Russian originally."
                : "The document default language was set to another than Russian language originally, so it is not overridden.");
        //ExEnd

        Assert.assertEquals((int)EditingLanguage.RUSSIAN, doc.getStyles().getDefaultFont().getLocaleId());

        doc = new Document(getMyDir() + "No default editing language.docx");

        Assert.assertEquals((int)EditingLanguage.ENGLISH_US, doc.getStyles().getDefaultFont().getLocaleId());
    }

    @Test
    public void convertMetafilesToPng() throws Exception
    {
        //ExStart
        //ExFor:LoadOptions.ConvertMetafilesToPng
        //ExSummary:Shows how to convert WMF/EMF to PNG during loading document.
        Document doc = new Document();

        Shape shape = new Shape(doc, ShapeType.IMAGE);
        shape.getImageData().setImage(getImageDir() + "Windows MetaFile.wmf");
        shape.setWidth(100.0);
        shape.setHeight(100.0);

        doc.getFirstSection().getBody().getFirstParagraph().appendChild(shape);

        doc.save(getArtifactsDir() + "Image.CreateImageDirectly.docx");

        shape = (Shape)doc.getChild(NodeType.SHAPE, 0, true);

        TestUtil.verifyImageInShape(1600, 1600, ImageType.WMF, shape);

        LoadOptions loadOptions = new LoadOptions();
        loadOptions.setConvertMetafilesToPng(true);

        doc = new Document(getArtifactsDir() + "Image.CreateImageDirectly.docx", loadOptions);
        shape = (Shape)doc.getChild(NodeType.SHAPE, 0, true);

        TestUtil.verifyImageInShape(1666, 1666, ImageType.PNG, shape);
        //ExEnd
    }

    @Test
    public void openChmFile() throws Exception
    {
        FileFormatInfo info = FileFormatUtil.detectFileFormat(getMyDir() + "HTML help.chm");
        Assert.assertEquals(info.getLoadFormat(), LoadFormat.CHM);

        LoadOptions loadOptions = new LoadOptions(); { loadOptions.setEncoding(Encoding.getEncoding("windows-1251")); }

        Document doc = new Document(getMyDir() + "HTML help.chm", loadOptions);
    }

    @Test
    public void progressCallback() throws Exception
    {
        //ExStart
        //ExFor:LoadOptions.ProgressCallback
        //ExFor:IDocumentLoadingCallback
        //ExFor:IDocumentLoadingCallback.Notify
        //ExFor:DocumentLoadingArgs
        //ExFor:DocumentLoadingArgs.EstimatedProgress
        //ExSummary:Shows how to notify the user if document loading exceeded expected loading time.
        LoadingProgressCallback progressCallback = new LoadingProgressCallback();

        LoadOptions loadOptions = new LoadOptions(); { loadOptions.setProgressCallback(progressCallback); }

        try
        {
            Document doc = new Document(getMyDir() + "Big document.docx", loadOptions);
        }
        catch (IllegalStateException exception)
        {
            System.out.println(exception.getMessage());

            // Handle loading duration issue.
        }
        //ExEnd
    }

    //ExStart
    //ExFor:LoadOptions.ProgressCallback
    //ExFor:IDocumentLoadingCallback
    //ExFor:IDocumentLoadingCallback.Notify
    //ExFor:DocumentLoadingArgs
    //ExFor:DocumentLoadingArgs.EstimatedProgress
    //ExSummary:Shows how to notify the user if document loading exceeded expected loading time (LoadingProgressCallback).
    /// <summary>
    /// Cancel a document loading after the "MaxDuration" seconds.
    /// </summary>
    public static class LoadingProgressCallback implements IDocumentLoadingCallback
    {
        /// <summary>
        /// Ctr.
        /// </summary>
        public LoadingProgressCallback()
        {
            mLoadingStartedAt = new Date;
        }

        /// <summary>
        /// Callback method which called during document loading.
        /// </summary>
        /// <param name="args">Loading arguments.</param>
        public void notify(DocumentLoadingArgs args)
        {
            DateTime canceledAt = new Date;
            double ellapsedSeconds = (DateTime.subtract(canceledAt, mLoadingStartedAt)).getTotalSeconds();

            if (ellapsedSeconds > MAX_DURATION)
                throw new IllegalStateException($"EstimatedProgress = {args.EstimatedProgress}; CanceledAt = {canceledAt}");
        }

        /// <summary>
        /// Date and time when document loading is started.
        /// </summary>
        private /*final*/ DateTime mLoadingStartedAt;

        /// <summary>
        /// Maximum allowed duration in sec.
        /// </summary>
        private static final double MAX_DURATION = 0.5;
    }
    //ExEnd

    @Test
    public void ignoreOleData() throws Exception
    {
        //ExStart
        //ExFor:LoadOptions.IgnoreOleData
        //ExSummary:Shows how to ingore OLE data while loading.
        // Ignoring OLE data may reduce memory consumption and increase performance
        // without data lost in a case when destination format does not support OLE objects.
        LoadOptions loadOptions = new LoadOptions(); { loadOptions.setIgnoreOleData(true); }
        Document doc = new Document(getMyDir() + "OLE objects.docx", loadOptions);

        doc.save(getArtifactsDir() + "LoadOptions.IgnoreOleData.docx");
        //ExEnd
    }

    @Test
    public void recoveryMode() throws Exception
    {
        //ExStart:RecoveryMode
        //GistId:045648ef22da6b384ebcf0344717bfb5
        //ExFor:LoadOptions.RecoveryMode
        //ExFor:DocumentRecoveryMode
        //ExSummary:Shows how to try to recover a document if errors occurred during loading.
        LoadOptions loadOptions = new LoadOptions();
        loadOptions.setRecoveryMode(DocumentRecoveryMode.TRY_RECOVER);

        Document doc = new Document(getMyDir() + "Corrupted footnotes.docx", loadOptions);
        //ExEnd:RecoveryMode
    }

    @Test
    public void loadHwp() throws Exception
    {
        //ExStart:LoadHwp
        //GistId:39543adaf4446adfab3bf796a5e45276
        //ExFor:LoadFormat
        //ExSummary:Shows how to load a Hancom Hangul document.
        FileFormatInfo info = FileFormatUtil.detectFileFormat(getMyDir() + "HWP document.hwp");
        Assert.assertEquals(LoadFormat.HWP, info.getLoadFormat());

        LoadOptions loadOptions = new LoadOptions(); { loadOptions.setLoadFormat(LoadFormat.HWP); }
        Document doc = new Document(getMyDir() + "HWP document.hwp", loadOptions);

        doc.save(getArtifactsDir() + "LoadOptions.LoadHwp.docx");
        //ExEnd:LoadHwp

        Assert.Is.Not.Emptydoc.getText().trim());
    }

    @Test
    public void loadWordPerfect() throws Exception
    {
        //ExStart:LoadWordPerfect
        //GistId:39543adaf4446adfab3bf796a5e45276
        //ExFor:LoadFormat
        //ExSummary:Shows how to load a WordPerfect document.
        FileFormatInfo info = FileFormatUtil.detectFileFormat(getMyDir() + "WordPerfect document.wpd");
        Assert.assertEquals(LoadFormat.WORD_PERFECT, info.getLoadFormat());

        LoadOptions loadOptions = new LoadOptions(); { loadOptions.setLoadFormat(LoadFormat.WORD_PERFECT); }
        Document doc = new Document(getMyDir() + "WordPerfect document.wpd", loadOptions);

        doc.save(getArtifactsDir() + "LoadOptions.LoadWordPerfect.docx");
        //ExEnd:LoadWordPerfect

        Assert.Is.Not.Emptydoc.getText().trim());
    }
}

