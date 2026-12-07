package DocsExamples.Mail_Merge_And_Reporting;

import DocsExamples.DocsExamplesBase;
import com.aspose.words.Document;
import com.aspose.words.DocumentBuilder;
import com.aspose.words.MailMergeRegionInfo;
import com.aspose.words.net.System.Data.DataRow;
import com.aspose.words.net.System.Data.DataSet;
import com.aspose.words.net.System.Data.DataTable;
import com.aspose.words.net.System.Data.DataView;
import org.testng.Assert;
import org.testng.annotations.Test;

import java.nio.file.Paths;
import java.sql.*;
import java.util.ArrayList;

@Test
public class BaseOperations extends DocsExamplesBase {
    @Test
    public void simpleMailMerge() throws Exception {
        //ExStart:ExecuteSimpleMailMerge
        //GistId:c1173266e34062134a6f4178cd531c15
        // Include the code for our template.
        Document doc = new Document();
        DocumentBuilder builder = new DocumentBuilder(doc);

        // Create Merge Fields.
        builder.insertField(" MERGEFIELD CustomerName ");
        builder.insertParagraph();
        builder.insertField(" MERGEFIELD Item ");
        builder.insertParagraph();
        builder.insertField(" MERGEFIELD Quantity ");

        // Fill the fields in the document with user data.
        doc.getMailMerge().execute(new String[]{"CustomerName", "Item", "Quantity"},
                new Object[]{"John Doe", "Hawaiian", "2"});

        doc.save(getArtifactsDir() + "BaseOperations.SimpleMailMerge.docx");
        //ExEnd:ExecuteSimpleMailMerge
    }

    @Test
    public void useIfElseMustache() throws Exception {
        //ExStart:UseIfElseMustache
        //GistId:c0c6109b3d172b64370a9684b6330fe4
        Document doc = new Document(getMyDir() + "Mail merge destinations - Mustache syntax.docx");

        doc.getMailMerge().setUseNonMergeFields(true);
        doc.getMailMerge().execute(new String[]{"GENDER"}, new Object[]{"MALE"});

        doc.save(getArtifactsDir() + "BaseOperations.IfElseMustache.docx");
        //ExEnd:UseIfElseMustache
    }

    @Test
    public void mustacheSyntaxUsingDataTable() throws Exception {
        //ExStart:MustacheSyntaxUsingDataTable
        //GistId:c0c6109b3d172b64370a9684b6330fe4
        Document doc = new Document(getMyDir() + "Mail merge destinations - Vendor.docx");

        // Loop through each row and fill it with data.
        DataTable dataTable = new DataTable("list");
        dataTable.getColumns().add("Number");
        for (int i = 0; i < 10; i++) {
            DataRow dataRow = dataTable.newRow();
            dataTable.getRows().add(dataRow);
            dataRow.set(0, "Number " + i);
        }

        // Activate performing a mail merge operation into additional field types.
        doc.getMailMerge().setUseNonMergeFields(true);

        doc.getMailMerge().executeWithRegions(dataTable);

        doc.save(getArtifactsDir() + "WorkingWithXmlData.MustacheSyntaxUsingDataTable.docx");
        //ExEnd:MustacheSyntaxUsingDataTable
    }

    @Test
    public void executeWithRegionsDataTable() throws Exception {
        //ExStart:ExecuteWithRegionsDataTable
        //GistId:cb1cd45863a6c54154294f1778b4f991
        Document doc = new Document();
        DocumentBuilder builder = new DocumentBuilder(doc);

        // Build a template with two mail merge regions, Suppliers and Products.
        builder.insertField(" MERGEFIELD TableStart:Suppliers");
        builder.write("Company: ");
        builder.insertField(" MERGEFIELD CompanyName");
        builder.write(", Contact: ");
        builder.insertField(" MERGEFIELD ContactName");
        builder.insertField(" MERGEFIELD TableEnd:Suppliers");
        builder.insertParagraph();
        builder.insertField(" MERGEFIELD TableStart:Products");
        builder.write("Product: ");
        builder.insertField(" MERGEFIELD ProductName");
        builder.write(", Price: ");
        builder.insertField(" MERGEFIELD UnitPrice");
        builder.insertField(" MERGEFIELD TableEnd:Products");

        // Use a DataTable as the data source for the Suppliers region.
        DataTable suppliersTable = executeDataTable("Suppliers",
                "SELECT CompanyName, ContactName FROM Suppliers");
        doc.getMailMerge().executeWithRegions(suppliersTable);

        // Sort the products in SQLite, then merge the ordered rows through a DataView.
        DataTable productsTable = executeDataTable("Products",
                "SELECT ProductName, UnitPrice FROM Products ORDER BY UnitPrice DESC, ProductName");
        DataView productsView = new DataView(productsTable);
        doc.getMailMerge().executeWithRegions(productsView);

        doc.save(getArtifactsDir() + "BaseOperations.ExecuteWithRegions.docx");
        //ExEnd:ExecuteWithRegionsDataTable
    }

    //ExStart:ExecuteWithRegionsDataTableMethods
    private DataTable executeDataTable(String tableName, String commandText) throws Exception {
        String connectionString = "jdbc:sqlite:" + Paths.get(getDatabaseDir(), "Northwind.db");
        DataTable table = new DataTable(tableName);

        try (Connection connection = DriverManager.getConnection(connectionString);
             Statement statement = connection.createStatement();
             ResultSet rows = statement.executeQuery(commandText)) {
            ResultSetMetaData metadata = rows.getMetaData();
            int columnCount = metadata.getColumnCount();
            for (int i = 1; i <= columnCount; i++) {
                table.getColumns().add(metadata.getColumnLabel(i), Object.class);
            }

            while (rows.next()) {
                Object[] values = new Object[columnCount];
                for (int i = 0; i < columnCount; i++) {
                    values[i] = rows.getObject(i + 1);
                }
                table.getRows().add(values);
            }
        }

        return table;
    }
    //ExEnd:ExecuteWithRegionsDataTableMethods

    @Test
    public void produceMultipleDocuments() throws Exception {
        //ExStart:ProduceMultipleDocuments
        //GistId:c1173266e34062134a6f4178cd531c15
        String databasePath = Paths.get(getDatabaseDir(), "Northwind.db").toString();
        String connectionString = "jdbc:sqlite:" + databasePath;

        Document doc = new Document(
                getMyDir() + "Mail merge destination - Northwind suppliers.docx");

        MailMergeRegionInfo region = doc.getMailMerge().getRegionsByName("Suppliers").get(0);
        region.getEndField().remove();
        region.getStartField().remove();

        String query = "SELECT * FROM Suppliers ORDER BY SupplierID";
        try (Connection connection = DriverManager.getConnection(connectionString);
             Statement statement = connection.createStatement();
             ResultSet rows = statement.executeQuery(query)) {

            ResultSetMetaData metadata = rows.getMetaData();
            int columnCount = metadata.getColumnCount();
            String[] fieldNames = new String[columnCount];
            for (int i = 0; i < columnCount; i++) {
                fieldNames[i] = metadata.getColumnLabel(i + 1);
            }

            // Load the template once and clone it for each supplier.
            int counter = 1;
            while (rows.next()) {
                Object[] fieldValues = new Object[columnCount];
                for (int i = 0; i < columnCount; i++) {
                    fieldValues[i] = rows.getObject(i + 1);
                }

                Document dstDoc = doc.deepClone();
                dstDoc.getMailMerge().execute(fieldNames, fieldValues);
                dstDoc.save(Paths.get(getArtifactsDir(),
                        "BaseOperations.ProduceMultipleDocuments_" + counter++ + ".docx").toString());
            }
        }
        //ExEnd:ProduceMultipleDocuments
    }

    @Test
    public void mailMergeWithRegions() throws Exception {
        //ExStart:MailMergeWithRegions
        //GistId:c1173266e34062134a6f4178cd531c15
        Document doc = new Document();
        DocumentBuilder builder = new DocumentBuilder(doc);

        // The start point of mail merge with regions the dataset.
        builder.insertField(" MERGEFIELD TableStart:Customers");

        // Data from rows of the "CustomerName" column of the "Customers" table will go in this MERGEFIELD.
        builder.write("Orders for ");
        builder.insertField(" MERGEFIELD CustomerName");
        builder.write(":");

        // Create column headers.
        builder.startTable();
        builder.insertCell();
        builder.write("Item");
        builder.insertCell();
        builder.write("Quantity");
        builder.endRow();

        // We have a second data table called "Orders", which has a many-to-one relationship with "Customers"
        // picking up rows with the same CustomerID value.
        builder.insertCell();
        builder.insertField(" MERGEFIELD TableStart:Orders");
        builder.insertField(" MERGEFIELD ItemName");
        builder.insertCell();
        builder.insertField(" MERGEFIELD Quantity");
        builder.insertField(" MERGEFIELD TableEnd:Orders");
        builder.endTable();

        // The end point of mail merge with regions.
        builder.insertField(" MERGEFIELD TableEnd:Customers");

        // Pass our dataset to perform mail merge with regions.
        DataSet customersAndOrders = createDataSet();
        doc.getMailMerge().executeWithRegions(customersAndOrders);

        doc.save(getArtifactsDir() + "BaseOperations.MailMergeWithRegions.docx");
        //ExEnd:MailMergeWithRegions
    }

    //ExStart:CreateDataSet
    //GistId:c1173266e34062134a6f4178cd531c15
    private DataSet createDataSet() {
        // Create the customers table.
        DataTable tableCustomers = new DataTable("Customers");
        tableCustomers.getColumns().add("CustomerID");
        tableCustomers.getColumns().add("CustomerName");
        tableCustomers.getRows().add(new Object[]{1, "John Doe"});
        tableCustomers.getRows().add(new Object[]{2, "Jane Doe"});

        // Create the orders table.
        DataTable tableOrders = new DataTable("Orders");
        tableOrders.getColumns().add("CustomerID");
        tableOrders.getColumns().add("ItemName");
        tableOrders.getColumns().add("Quantity");
        tableOrders.getRows().add(new Object[]{1, "Hawaiian", 2});
        tableOrders.getRows().add(new Object[]{2, "Pepperoni", 1});
        tableOrders.getRows().add(new Object[]{2, "Chicago", 1});

        // Add both tables to a data set.
        DataSet dataSet = new DataSet();
        dataSet.getTables().add(tableCustomers);
        dataSet.getTables().add(tableOrders);

        // The "CustomerID" column, also the primary key of the customers table is the foreign key for the Orders table.
        dataSet.getRelations().add(tableCustomers.getColumns().get("CustomerID"), tableOrders.getColumns().get("CustomerID"));

        return dataSet;
    }
    //ExEnd:CreateDataSet

    @Test
    public void getRegionsByName() throws Exception {
        //ExStart:GetRegionsByName
        //GistId:7d267f5905ac7f3d5144e8d4126a0d6d
        Document doc = new Document(getMyDir() + "Mail merge regions.docx");

        //ExStart:GetRegionsHierarchy
        //GistId:7d267f5905ac7f3d5144e8d4126a0d6d
        MailMergeRegionInfo regionInfo = doc.getMailMerge().getRegionsHierarchy();
        //ExEnd:GetRegionsHierarchy

        ArrayList<MailMergeRegionInfo> regions = doc.getMailMerge().getRegionsByName("Region1");
        Assert.assertEquals(1, doc.getMailMerge().getRegionsByName("Region1").size());
        for (MailMergeRegionInfo region : regions) Assert.assertEquals("Region1", region.getName());

        regions = doc.getMailMerge().getRegionsByName("Region2");
        Assert.assertEquals(1, doc.getMailMerge().getRegionsByName("Region2").size());
        for (MailMergeRegionInfo region : regions) Assert.assertEquals("Region2", region.getName());

        regions = doc.getMailMerge().getRegionsByName("NestedRegion1");
        Assert.assertEquals(2, doc.getMailMerge().getRegionsByName("NestedRegion1").size());
        for (MailMergeRegionInfo region : regions) Assert.assertEquals("NestedRegion1", region.getName());
        //ExEnd:GetRegionsByName
    }
}
