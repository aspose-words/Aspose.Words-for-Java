package DocsExamples.Programming_with_documents.Split_documents;

import DocsExamples.DocsExamplesBase;
import com.aspose.words.*;
import org.apache.commons.io.FileUtils;
import org.apache.commons.io.filefilter.WildcardFileFilter;
import org.testng.annotations.Test;

import java.io.File;
import java.nio.file.DirectoryStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.text.MessageFormat;
import java.util.ArrayList;
import java.util.Collection;
import java.util.Comparator;
import java.util.regex.Pattern;

@Test
public class SplitDocument extends DocsExamplesBase {
    @Test
    public void byHeadings() throws Exception {
        //ExStart:SplitDocumentByHeadings
        //GistId:c2ec8aa36ef37670eceec8da5c612b86
        Document doc = new Document(getMyDir() + "Rendering.docx");

        HtmlSaveOptions options = new HtmlSaveOptions();
        // Split a document into smaller parts, in this instance split by heading.
        options.setDocumentSplitCriteria(DocumentSplitCriteria.HEADING_PARAGRAPH);

        doc.save(getArtifactsDir() + "SplitDocument.ByHeadings.epub", options);
        //ExEnd:SplitDocumentByHeadings
    }

    @Test
    public void bySectionsHtml() throws Exception {
        Document doc = new Document(getMyDir() + "Rendering.docx");

        //ExStart:SplitDocumentBySectionsHtml
        //GistId:961539231ee8e8975461be3947e750f6
        HtmlSaveOptions options = new HtmlSaveOptions();
        options.setDocumentSplitCriteria(DocumentSplitCriteria.SECTION_BREAK);
        //ExEnd:SplitDocumentBySectionsHtml

        doc.save(getArtifactsDir() + "SplitDocument.BySections.html", options);
    }

    @Test
    public void bySections() throws Exception {
        //ExStart:SplitDocumentBySections
        //GistId:961539231ee8e8975461be3947e750f6
        Document doc = new Document(getMyDir() + "Big document.docx");

        for (int i = 0; i < doc.getSections().getCount(); i++) {
            // Split a document into smaller parts, in this instance, split by section.
            Section section = doc.getSections().get(i).deepClone();

            Document newDoc = new Document();
            newDoc.getSections().clear();

            Section newSection = (Section) newDoc.importNode(section, true);
            newDoc.getSections().add(newSection);

            // Save each section as a separate document.
            newDoc.save(getArtifactsDir() + MessageFormat.format("SplitDocument.BySections_{0}.docx", i));
        }
        //ExEnd:SplitDocumentBySections
    }

    @Test
    public void pageByPage() throws Exception {
        //ExStart:SplitDocumentPageByPage
        //GistId:961539231ee8e8975461be3947e750f6
        Document doc = new Document(getMyDir() + "Big document.docx");

        int pageCount = doc.getPageCount();

        for (int page = 0; page < pageCount; page++) {
            // Save each page as a separate document.
            Document extractedPage = doc.extractPages(page, 1);
            extractedPage.save(getArtifactsDir() + MessageFormat.format("SplitDocument.PageByPage_{0}.docx", page + 1));
        }
        //ExEnd:SplitDocumentPageByPage

        mergeDocuments();
    }

    //ExStart:MergeSplitDocuments
//GistId:961539231ee8e8975461be3947e750f6
    private void mergeDocuments() throws Exception {
        Path artifactsDir = Paths.get(getArtifactsDir());
        String prefix = "SplitDocument.PageByPage_";
        String extension = ".docx";
        Pattern pageName = Pattern.compile(
                Pattern.quote(prefix) + "[0-9]+" + Pattern.quote(extension));

        ArrayList<Path> documentPaths = new ArrayList<>();
        try (DirectoryStream<Path> files = Files.newDirectoryStream(artifactsDir,
                path -> Files.isRegularFile(path)
                        && pageName.matcher(path.getFileName().toString()).matches())) {
            for (Path file : files) {
                documentPaths.add(file);
            }
        }

        if (documentPaths.isEmpty()) {
            throw new IllegalStateException("No split documents found in " + artifactsDir);
        }

        // Sort by page number so page 10 comes after page 2.
        documentPaths.sort(Comparator.comparingInt(path -> {
            String name = path.getFileName().toString();
            return Integer.parseInt(name.substring(prefix.length(), name.length() - extension.length()));
        }));

        Document mergedDoc = new Document(documentPaths.get(0).toString());
        DocumentBuilder builder = new DocumentBuilder(mergedDoc);

        for (int i = 1; i < documentPaths.size(); i++) {
            Document part = new Document(documentPaths.get(i).toString());
            builder.moveToDocumentEnd();
            builder.insertDocument(part, ImportFormatMode.KEEP_SOURCE_FORMATTING);
        }

        mergedDoc.save(artifactsDir.resolve("SplitDocument.MergeDocuments.docx").toString());
    }
//ExEnd:MergeSplitDocuments

    @Test
    public void byPageRange() throws Exception {
        //ExStart:SplitDocumentByPageRange
        //GistId:961539231ee8e8975461be3947e750f6
        Document doc = new Document(getMyDir() + "Big document.docx");

        // Get part of the document.
        Document extractedPages = doc.extractPages(3, 6);
        extractedPages.save(getArtifactsDir() + "SplitDocument.ByPageRange.docx");
        //ExEnd:SplitDocumentByPageRange
    }
}