package DocsExamples.Mail_Merge_and_Reporting;

// ********* THIS FILE IS AUTO PORTED *********

import DocsExamples.DocsExamplesBase;
import org.testng.annotations.Test;
import com.aspose.words.Document;
import com.aspose.words.net.System.Data.DataSet;
import com.aspose.words.MailMergeCleanupOptions;
import com.aspose.words.DocumentBuilder;
import com.aspose.words.FieldMergeField;
import com.aspose.words.net.System.Data.DataTable;


class WorkingWithCleanupOptions extends DocsExamplesBase
{
    @Test
    public void removeRowsFromTable() throws Exception
    {
        //ExStart:RemoveRowsFromTable
        Document doc = new Document(getMyDir() + "Mail merge destination - Northwind suppliers.docx");
        
        DataSet data = new DataSet();
        doc.getMailMerge().setCleanupOptions(MailMergeCleanupOptions.REMOVE_UNUSED_REGIONS |
                                       MailMergeCleanupOptions.REMOVE_EMPTY_TABLE_ROWS);

        doc.getMailMerge().setMergeDuplicateRegions(true);
        doc.getMailMerge().executeWithRegions(data);

        doc.save(getArtifactsDir() + "WorkingWithCleanupOptions.RemoveRowsFromTable.docx");
        //ExEnd:RemoveRowsFromTable
    }

    @Test
    public void cleanupParagraphsWithPunctuationMarks() throws Exception
    {
        //ExStart:CleanupParagraphsWithPunctuationMarks
        Document doc = new Document();
        DocumentBuilder builder = new DocumentBuilder(doc);

        FieldMergeField mergeFieldOption1 = (FieldMergeField) builder.insertField("MERGEFIELD", "Option_1");
        mergeFieldOption1.setFieldName("Option_1");

        // Here is the complete list of cleanable punctuation marks: ! , . : ; ? ¡ ¿.
        builder.write(" ?  ");

        FieldMergeField mergeFieldOption2 = (FieldMergeField) builder.insertField("MERGEFIELD", "Option_2");
        mergeFieldOption2.setFieldName("Option_2");

        doc.getMailMerge().setCleanupOptions(MailMergeCleanupOptions.REMOVE_EMPTY_PARAGRAPHS);
        // The option's default value is true, which means that the behavior was changed to mimic MS Word.
        // If you rely on the old behavior can revert it by setting the option to false.
        doc.getMailMerge().setCleanupParagraphsWithPunctuationMarks(true);

        doc.getMailMerge().execute(new String[] { "Option_1", "Option_2" }, new Object[] { null, null });

        doc.save(getArtifactsDir() + "WorkingWithCleanupOptions.CleanupParagraphsWithPunctuationMarks.docx");
        //ExEnd:CleanupParagraphsWithPunctuationMarks
    }

    @Test
    public void removeUnmergedRegions() throws Exception
    {
        //ExStart:RemoveUnmergedRegions
        //GistId:f39874821cb317d245a769c9ce346fea
        Document doc = new Document(getMyDir() + "Mail merge destination - Northwind suppliers.docx");

        DataSet data = new DataSet();
        //ExStart:MailMergeCleanupOptions
        doc.getMailMerge().setCleanupOptions(MailMergeCleanupOptions.REMOVE_UNUSED_REGIONS);
        // doc.MailMerge.CleanupOptions = MailMergeCleanupOptions.RemoveContainingFields;
        // doc.MailMerge.CleanupOptions |= MailMergeCleanupOptions.RemoveStaticFields;
        // doc.MailMerge.CleanupOptions |= MailMergeCleanupOptions.RemoveEmptyParagraphs;
        // doc.MailMerge.CleanupOptions |= MailMergeCleanupOptions.RemoveUnusedFields;
        //ExEnd:MailMergeCleanupOptions

        // Merge the data with the document by executing mail merge which will have no effect as there is no data.
        // However the regions found in the document will be removed automatically as they are unused.
        doc.getMailMerge().executeWithRegions(data);

        doc.save(getArtifactsDir() + "WorkingWithCleanupOptions.RemoveUnmergedRegions.docx");
        //ExEnd:RemoveUnmergedRegions
    }

    @Test
    public void removeEmptyParagraphs() throws Exception
    {
        //ExStart:RemoveEmptyParagraphs
        //GistId:f39874821cb317d245a769c9ce346fea
        Document doc = new Document(getMyDir() + "Table with fields.docx");

        doc.getMailMerge().setCleanupOptions(MailMergeCleanupOptions.REMOVE_EMPTY_PARAGRAPHS);

        doc.getMailMerge().execute(new String[] { "FullName", "Company", "Address", "Address2", "City" },
            new Object[] { "James Bond", "MI5 Headquarters", "Milbank", "", "London" });

        doc.save(getArtifactsDir() + "WorkingWithCleanupOptions.RemoveEmptyParagraphs.docx");
        //ExEnd:RemoveEmptyParagraphs
    }

    @Test
    public void removeUnusedFields() throws Exception
    {
        //ExStart:RemoveUnusedFields
        //GistId:f39874821cb317d245a769c9ce346fea
        Document doc = new Document(getMyDir() + "Table with fields.docx");

        doc.getMailMerge().setCleanupOptions(MailMergeCleanupOptions.REMOVE_UNUSED_FIELDS);

        doc.getMailMerge().execute(new String[] { "FullName", "Company", "Address", "Address2", "City" },
            new Object[] { "James Bond", "MI5 Headquarters", "Milbank", "", "London" });

        doc.save(getArtifactsDir() + "WorkingWithCleanupOptions.RemoveUnusedFields.docx");
        //ExEnd:RemoveUnusedFields
    }

    @Test
    public void removeContainingFields() throws Exception
    {
        //ExStart:RemoveContainingFields
        //GistId:f39874821cb317d245a769c9ce346fea
        Document doc = new Document(getMyDir() + "Table with fields.docx");

        doc.getMailMerge().setCleanupOptions(MailMergeCleanupOptions.REMOVE_CONTAINING_FIELDS);

        doc.getMailMerge().execute(new String[] { "FullName", "Company", "Address", "Address2", "City" },
            new Object[] { "James Bond", "MI5 Headquarters", "Milbank", "", "London" });

        doc.save(getArtifactsDir() + "WorkingWithCleanupOptions.RemoveContainingFields.docx");
        //ExEnd:RemoveContainingFields
    }

    @Test
    public void removeEmptyTableRows() throws Exception
    {
        //ExStart:RemoveEmptyTableRows
        //GistId:f39874821cb317d245a769c9ce346fea
        Document doc = new Document();
        DocumentBuilder builder = new DocumentBuilder(doc);
        builder.startTable();
        builder.insertCell();
        builder.insertField("MERGEFIELD TableStart:Courses");
        builder.insertField("MERGEFIELD CourseName");
        builder.insertCell();
        builder.insertField("MERGEFIELD TableEnd:Courses");
        builder.endRow();
        builder.endTable();

        DataTable courses = new DataTable("Courses");
        courses.getColumns().add("CourseName");
        courses.getRows().add("History");
        courses.getRows().add("");
        doc.getMailMerge().setCleanupOptions(MailMergeCleanupOptions.REMOVE_EMPTY_TABLE_ROWS);
        doc.getMailMerge().executeWithRegions(courses);

        doc.save(getArtifactsDir() + "WorkingWithCleanupOptions.RemoveEmptyTableRows.docx");
        //ExEnd:RemoveEmptyTableRows
    }
}
