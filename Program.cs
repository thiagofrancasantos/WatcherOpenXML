using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Office2010.Drawing.ChartDrawing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Threading;

class Program
{
    static void Main(string[] args)
    {
        FileSystemWatcher watcher = new FileSystemWatcher();
        watcher.Path = @"C:\Users\4134634\source\documentos\PastaInputFilesWatcherOpenXML";
        watcher.Filter = "*.*";
        watcher.Created += OnCreated;
        watcher.EnableRaisingEvents = true;

        Console.WriteLine("Monitorando pasta... Pressione ENTER para sair.");
        Console.ReadLine();
    }

    private static void OnCreated(object sender, FileSystemEventArgs e)
    {
        // Esperra o arquivo estar pronto
        WaitForFile(e.FullPath);

        string ext = System.IO.Path.GetExtension(e.FullPath).ToLower();
        string destino = System.IO.Path.Combine(
            @"C:\Users\4134634\source\documentos\PastaOutputFilesWatcherOpenXML",
            System.IO.Path.GetFileName(e.FullPath));

        try
        {
            switch (ext)
            {
                case ".docx":
                    EditWord(e.FullPath, destino);
                    break;
                case ".xlsx":
                    EditExcel(e.FullPath, destino);
                    break;
                case ".pptx":
                    EditPowerPoint(e.FullPath, destino);
                    break;
                case ".pdf":
                    EditPdf(e.FullPath, destino);
                    break;
                default:
                    Console.WriteLine($"Extensão não suportada: {ext}");
                    break;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Erro processando {e.FullPath}: {ex.Message}");
        }
    }

    private static void WaitForFile(string path)
    {
        int retries = 10;
        while (retries > 0)
        {
            try
            {
                using (FileStream stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.None))
                {
                    return; // Arquivo está pronto
                }
            }
            catch (IOException)
            {
                Thread.Sleep(500);
                retries--;
            }
        }
    }

    // ===== WORD =====
    private static void EditWord(string inputPath, string outputPath)
    {
        File.Copy(inputPath, outputPath, true);

        using (var doc = WordprocessingDocument.Open(outputPath, true))
        {
            var body = doc.MainDocumentPart.Document.Body;

            var paragraph = new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                new DocumentFormat.OpenXml.Wordprocessing.Run(
                    new DocumentFormat.OpenXml.Wordprocessing.Text("ESTE é um Word colocado pelo programa C#")
                )
            );

            body.Append(paragraph);
            doc.MainDocumentPart.Document.Save();
        }
    }


    // ===== EXCEL =====
    private static void EditExcel(string inputPath, string outputPath)
    {
        File.Copy(inputPath, outputPath, true);
        using (var doc = SpreadsheetDocument.Open(outputPath, true))
        {
            var sheet = doc.WorkbookPart.WorksheetParts.First().Worksheet;
            var cell = new DocumentFormat.OpenXml.Spreadsheet.Cell()
            {
                CellValue = new CellValue("ESTE é um Excel colocado pelo programa C#"),
                DataType = CellValues.String
            };
            var row = new Row();
            row.Append(cell);
            sheet.GetFirstChild<SheetData>().Append(row);
            sheet.Save();
        }
    }

    // ===== POWERPOINT =====
    private static void EditPowerPoint(string inputPath, string outputPath)
    {
        File.Copy(inputPath, outputPath, true);
        using (var doc = PresentationDocument.Open(outputPath, true))
        {
            var slidePart = doc.PresentationPart.SlideParts.First();
            var shapeTree = slidePart.Slide.CommonSlideData.ShapeTree;

            var shape = new DocumentFormat.OpenXml.Presentation.Shape(
                new DocumentFormat.OpenXml.Presentation.NonVisualShapeProperties(
                    new DocumentFormat.OpenXml.Presentation.NonVisualDrawingProperties() { Id = 1025, Name = "TextoAdicionado" },
                    new DocumentFormat.OpenXml.Presentation.NonVisualShapeDrawingProperties(new ShapeLocks() { NoGrouping = true }),
                    new ApplicationNonVisualDrawingProperties()),
                new DocumentFormat.OpenXml.Presentation.ShapeProperties(),
                new DocumentFormat.OpenXml.Presentation.TextBody(
                    new BodyProperties(),
                    new ListStyle(),
                    new DocumentFormat.OpenXml.Drawing.Paragraph(
                        new DocumentFormat.OpenXml.Drawing.Run(
                            new DocumentFormat.OpenXml.Drawing.Text("ESTE é um PowerPoint colocado pelo programa C#")
                        )
                    )
                )
            );
            shapeTree.Append(shape);
            slidePart.Slide.Save();
        }
    }

    // ===== PDF =====
    private static void EditPdf(string inputPath, string outputPath)
    {
        Console.WriteLine($"(PDF) Edição não implementada: {inputPath}");
    }
}

