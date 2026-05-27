using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using Ionic.Zip;
namespace Word2XML
{
class Program
{
    static void Main(string[] args)
    {
        if(args.Length==0|| args==null)
        {
          Console.WriteLine("\nSytax Error: <App> <inputFilepath>");
          Console.WriteLine("\nExample: Word2XML.exe SampleInput.docx");
                
        }
        else
        {
        // Define paths
        //string currentDir = AppDomain.CurrentDomain.BaseDirectory;
        if(File.Exists(args[0])&& Regex.IsMatch(args[0],@"(\.docx)$")==true)
        {
        string currentDir=Path.GetDirectoryName(args[0]);
        string filename=Path.GetFileNameWithoutExtension(args[0]);

        string zipFile = Path.Combine(currentDir, filename+"_"+"input.zip");

        string inputFile = args[0];
        string extractDir = Path.Combine(currentDir, filename + "_" + "extracted_xml");
        string outputFile = Path.Combine(currentDir, filename + "_" + "output.xml"); 

        try
        {

            //// Clean up previous runs
            if (File.Exists(zipFile)) File.Delete(zipFile);
            if (Directory.Exists(extractDir)) Directory.Delete(extractDir, true);
            if (File.Exists(outputFile)) File.Delete(outputFile);

            File.Copy(inputFile, zipFile);
            ExtractToDirectory(zipFile, extractDir);
            CreateFlatOpcWordML(extractDir, outputFile);

            Console.WriteLine("\n[SUCCESS] Single WordML created successfully at: {0}",outputFile);

        }
        catch (Exception ex)
        {
            Console.WriteLine("\n[ERROR] An error occurred: {0}", ex.Message);
        }

        }
        }
        
    }

    static void ExtractToDirectory(string zipFile, string extractDir) 
    {

        using (ZipFile zip = ZipFile.Read(zipFile))
        {
            foreach (ZipEntry entry in zip)
            {

                try
                {
                    entry.Extract(extractDir, ExtractExistingFileAction.OverwriteSilently);
                }
                catch (Exception e)
                {
                }
            }
        }
    }


    /// <summary>
    /// Converts an extracted DOCX package back into a single, cohesive Flat OPC XML file.
    /// This formats the parts into <pkg:part> components that Word natively reconstructs.
    /// </summary>
    static void CreateFlatOpcWordML(string sourceDir, string targetXmlPath)
    {
        // Define the namespaces required for standard Flat OPC OpenXML
        string pkgNs = "http://schemas.microsoft.com/office/2006/xmlPackage";

        using (XmlTextWriter writer = new XmlTextWriter(targetXmlPath, Encoding.UTF8))
        {
            writer.Formatting = Formatting.Indented;
            
            // Start the main package element
            writer.WriteStartDocument();
            writer.WriteStartElement("pkg", "package", pkgNs);
            writer.WriteAttributeString("xmlns", "pkg", null, pkgNs);

            // Recursively process all files inside the extracted Office Open XML directory
            ProcessDirectory(sourceDir, sourceDir, writer);

            writer.WriteEndElement(); // </pkg:package>
            writer.WriteEndDocument();
        }
    }

    static void ProcessDirectory(string rootDir, string currentDir, XmlTextWriter writer)
    {
        // Process files in current directory
        foreach (string filePath in Directory.GetFiles(currentDir))
        {
            // Get relative path inside the zip structure (e.g., "word/document.xml" or "[Content_Types].xml")
            string relativePath = filePath.Substring(rootDir.Length).Replace('\\', '/');
            if (!relativePath.StartsWith("/")) relativePath = "/" + relativePath;

            // Determine content type based on the file layout mapping
            string contentType = GetContentType(relativePath);

            writer.WriteStartElement("pkg", "part", null);
            writer.WriteAttributeString("pkg", "name", null, relativePath);
            writer.WriteAttributeString("pkg", "contentType", null, contentType);

            string ext = Path.GetExtension(filePath).ToLower();

            // Treat standard configuration and text structures as XML data
            if (ext == ".xml" || ext == ".rels")
            {
                writer.WriteAttributeString("pkg", "padding", null, "0");
                writer.WriteStartElement("pkg", "xmlData", null);

                // Load the child XML cleanly to strip standalone declarations that violate nesting
                XmlDocument doc = new XmlDocument();
                doc.Load(filePath);
                doc.DocumentElement.WriteTo(writer);

                writer.WriteEndElement(); // </pkg:xmlData>
            }
            else 
            {
                // Treat binary assets like embedded images (.png, .jpeg) as Base64 data
                writer.WriteAttributeString("pkg", "compression", null, "store");
                writer.WriteStartElement("pkg", "binaryData", null);

                byte[] binaryData = File.ReadAllBytes(filePath);
                string base64String = Convert.ToBase64String(binaryData);
                writer.WriteString(base64String);

                writer.WriteEndElement(); // </pkg:binaryData>
            }

            writer.WriteEndElement(); // </pkg:part>
        }

        // Drill down into subdirectories
        foreach (string subDir in Directory.GetDirectories(currentDir))
        {
            ProcessDirectory(rootDir, subDir, writer);
        }
    }

    /// <summary>
    /// Resolves basic Content Types expected by Word's packaging architecture.
    /// </summary>
    static string GetContentType(string relativePath)
    {
        string lowerPath = relativePath.ToLower();

        if (lowerPath == "/[content_types].xml") return "application/vnd.openxmlformats-package.content-types+xml";
        if (lowerPath.EndsWith(".rels")) return "application/vnd.openxmlformats-package.relationships+xml";
        if (lowerPath.Contains("word/document.xml")) return "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
        if (lowerPath.Contains("word/styles.xml")) return "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
        if (lowerPath.Contains("word/settings.xml")) return "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
        if (lowerPath.Contains("word/fonttable.xml")) return "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml";
        if (lowerPath.Contains("word/theme/")) return "application/vnd.openxmlformats-officedocument.theme+xml";
        
        // Image Fallbacks
        if (lowerPath.EndsWith(".png")) return "image/png";
        if (lowerPath.EndsWith(".jpg") || lowerPath.EndsWith(".jpeg")) return "image/jpeg";
        if (lowerPath.EndsWith(".gif")) return "image/gif";

        // Default fallback generic package stream
        return "application/xml";
    }
}
}