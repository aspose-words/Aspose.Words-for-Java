package DocsExamples.File_formats_and_conversions.Complex_examples_and_helpers;

import DocsExamples.DocsExamplesBase;
import com.aspose.words.Document;
import com.aspose.words.SaveFormat;
import org.testng.annotations.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.nio.file.StandardCopyOption;
import java.sql.Connection;
import java.sql.DriverManager;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;

@Test
public class WorkingWithDocumentInDatabase extends DocsExamplesBase {
    @Test
    public void loadAndSaveDocToDatabase() throws Exception {
        String fileName = "Document.docx";
        Document doc = new Document(getMyDir() + fileName);
        Path databasePath = Paths.get(getDatabaseDir(), "Northwind.db");

        // Use a temporary copy of Northwind.db for the write operations.
        Path databaseCopy = Files.createTempFile("northwind-", ".db");
        try {
            Files.copy(databasePath, databaseCopy, StandardCopyOption.REPLACE_EXISTING);

            //ExStart:OpenRetrieveAndDelete
            //GistId:86d59d944009f305e7e24b3e276cd17d
            try (Connection connection = openDatabaseConnection(databaseCopy)) {
                storeToDatabase(doc, fileName, connection);

                Document dbDoc = readFromDatabase(fileName, connection);
                dbDoc.save(getArtifactsDir() + "WorkingWithDocumentInDatabase.LoadAndSaveDocToDatabase.docx");

                deleteFromDatabase(fileName, connection);
            }
            //ExEnd:OpenRetrieveAndDelete
        } finally {
            Files.deleteIfExists(databaseCopy);
        }
    }

    //ExStart:OpenDatabaseConnection
    //GistId:86d59d944009f305e7e24b3e276cd17d
    private Connection openDatabaseConnection(Path databasePath) throws SQLException {
        return DriverManager.getConnection("jdbc:sqlite:" + databasePath.toAbsolutePath());
    }
    //ExEnd:OpenDatabaseConnection

    //ExStart:StoreToDatabase
    //GistId:86d59d944009f305e7e24b3e276cd17d
    private void storeToDatabase(Document doc, String fileName, Connection connection) throws Exception {
        ByteArrayOutputStream stream = new ByteArrayOutputStream();
        doc.save(stream, SaveFormat.DOCX);

        String sql = "INSERT INTO Documents (Name, Data) VALUES (?, ?)";
        try (PreparedStatement statement = connection.prepareStatement(sql)) {
            statement.setString(1, fileName);
            statement.setBytes(2, stream.toByteArray());
            statement.executeUpdate();
        }
    }
    //ExEnd:StoreToDatabase

    //ExStart:ReadFromDatabase
    //GistId:86d59d944009f305e7e24b3e276cd17d
    private Document readFromDatabase(String fileName, Connection connection) throws Exception {
        String sql = "SELECT Data FROM Documents WHERE Name = ?";
        try (PreparedStatement statement = connection.prepareStatement(sql)) {
            statement.setString(1, fileName);
            try (ResultSet resultSet = statement.executeQuery()) {
                if (!resultSet.next()) {
                    throw new IllegalArgumentException("Could not find document \"" + fileName + "\" in the database.");
                }

                // Load the DOCX from the bytes stored in the Data column.
                byte[] buffer = resultSet.getBytes("Data");
                return new Document(new ByteArrayInputStream(buffer));
            }
        }
    }
    //ExEnd:ReadFromDatabase

    //ExStart:DeleteFromDatabase
    //GistId:86d59d944009f305e7e24b3e276cd17d
    private void deleteFromDatabase(String fileName, Connection connection) throws SQLException {
        String sql = "DELETE FROM Documents WHERE Name = ?";
        try (PreparedStatement statement = connection.prepareStatement(sql)) {
            statement.setString(1, fileName);
            statement.executeUpdate();
        }
    }
    //ExEnd:DeleteFromDatabase
}
