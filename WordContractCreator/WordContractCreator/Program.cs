using System;
using System.Configuration;
using System.Data;
using System.IO;
using Microsoft.Data.SqlClient;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using DocumentFormat.OpenXml.Presentation;
using Text = DocumentFormat.OpenXml.Wordprocessing.Text;
using System.Net;
using System.Net.Http;


class Program
{
    static async Task Main(string[] args)
    {
        string connectionString = ConfigurationManager.ConnectionStrings["DatabaseConnection"].ConnectionString;
        string outputFolder = ConfigurationManager.AppSettings["OutputFolderPath"];

       

        if (!File.Exists(outputFolder))
        {
            Directory.CreateDirectory(outputFolder);
        }

        using (SqlConnection connection = new SqlConnection(connectionString))
        {
            string query = @"
            select l.Id,
                l.CreatedDate,
                c.Name,
                d.CustomerId,
                c.Phone,
                c.Phone1,
                c.Area,
                c.District,
                c.SubDistrict, 
                c.Street,
                c.Number,
                c.CasId,
                c.PassportImage0,
                c.PassportImage1,
                c.SignatureImage,
                l.Paid
            from sales.dbo.Loans l
                left join (select LoanId, 
                                sum(iif(IsPaid = 0, 1, 0)) as NotPaid
                            from sales.dbo.LoanSchedules
                            where Date < getdate()
                            group by LoanId) t 
                            on l.Id = t.LoanId
                    left join cas.dbo.Devices d
                    on l.CasId = d.NetworkId
                    left join cas.dbo.Customers c
                    on d.CustomerId = c.Register
            where t.NotPaid > 2";

            SqlCommand command = new SqlCommand(query, connection);
            connection.Open();

            SqlDataReader reader = command.ExecuteReader();

            while (reader.Read())
            {
                string id = reader["Id"].ToString();
                string createdDate = reader["CreatedDate"].ToString();
                string name = reader["Name"].ToString();
                string customerId = reader["CustomerId"].ToString();
                string phone1 = reader["Phone"].ToString();
                string phone2 = reader["Phone1"].ToString();
                string city = reader["Area"].ToString();
                string district = reader["District"].ToString();
                string subDistrict = reader["SubDistrict"].ToString();
                string street = reader["Street"].ToString();
                string number = reader["Number"].ToString();
                string casId = reader["CasId"].ToString();
                string passportimage0 = reader["PassportImage0"].ToString();
                string passportimage1 = reader["PassportImage1"].ToString();
                string signatureimage = reader["SignatureImage"].ToString();
                string paid = reader["Paid"].ToString();

                DateTime CreatedDate = DateTime.Parse(createdDate);

                string passportUrl0 = $"https://mongolsat.mn/cas.api/images/{passportimage0}.jpg";
                string passportUrl1 = $"https://mongolsat.mn/cas.api/images/{passportimage1}.jpg";
                string signatureUrl = $"https://mongolsat.mn/cas.api/images/{signatureimage}.jpg";


                byte[] image0 = await TryDownloadImageAsync(passportUrl0);
                byte[] image1 = await TryDownloadImageAsync(passportUrl1);
                byte[] image2 = await TryDownloadImageAsync(signatureUrl);
                Console.WriteLine(signatureimage);

                if (image0 != null || image1 != null)
                {
                    string fileNames = $"{SanitizeFileName(name)}_Contract.docx";
                    string filePaths = Path.Combine(outputFolder, fileNames);
                    CreateContractDocument(id, CreatedDate, filePaths, name, casId, phone1, phone2, city, district, subDistrict, street, number, image0, image1, image2, casId, paid);
                }
                else
                {
                    Console.WriteLine($"Zurag oldoogui: {casId}");
                }

                string fileName = $"{SanitizeFileName(name)}_Contract.docx";
                string filePath = Path.Combine(outputFolder, fileName);

                CreateContractDocument(id, CreatedDate, filePath, name, customerId, phone1, phone2, city, district, subDistrict, street, number, image0, image1, image2, casId, paid);
            }

            reader.Close();
        }

        Console.WriteLine("Amjilttai uusgej duussan!");
    }

    private static async Task<byte[]> TryDownloadImageAsync(string url)
    {
        using (HttpClient client = new HttpClient())
        {
            try
            {
                HttpResponseMessage response = await client.GetAsync(url);
                if (response.IsSuccessStatusCode)
                {
                    return await response.Content.ReadAsByteArrayAsync();
                }
                return null; 
            }
            catch
            {
                return null; 
            }
        }
    }
    static byte[] DownloadImage(string url)
    {
        try
        {
            using (HttpClient client = new HttpClient())
            {
                HttpResponseMessage response = client.GetAsync(url).Result;
                if (response.IsSuccessStatusCode)
                {
                    return response.Content.ReadAsByteArrayAsync().Result;
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Zurag tatahad aldaa garlaa: {url}\nAldaa garlaa: {ex.Message}");
        }
        return null;
    }


    static string SanitizeFileName(string fileName)
    {
        foreach (char c in Path.GetInvalidFileNameChars())
        {
            fileName = fileName.Replace(c, '_');
        }
        return fileName;
    }
    public async Task GenerateDocumentAsync(byte[] signatureimage, MainDocumentPart mainPart)
    {
        string signatureUrl = $"https://mongolsat.mn/cas.api/images/{signatureimage}.jpg";
        byte[] clientSignatureBytes;

        using (HttpClient httpClient = new HttpClient())
        {
            clientSignatureBytes = await httpClient.GetByteArrayAsync(signatureUrl);
        }

        var clientSignatureCell = CreateImageCell(mainPart, clientSignatureBytes);
    }


    static async Task CreateContractDocument(string id, DateTime CreatedDate, string filePath, string name, string customerId, string phone1, string phone2,
                                    string city, string district, string subDistrict, string street, string number,
                                    byte[] image0, byte[] image1, byte[] image2, string casId, string paid)
    {
        using (WordprocessingDocument doc = WordprocessingDocument.Create(filePath, WordprocessingDocumentType.Document))
        {
            MainDocumentPart mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document();
            Body body = mainPart.Document.AppendChild(new Body());

            byte[] signatureImage0 = File.ReadAllBytes("C:\\Users\\Newtech\\Desktop\\MongolsatSignature.png");


            body.AppendChild(CreateStyledParagraph("ХИЙМЭЛ ДАГУУЛААР ТЕЛЕВИЗИЙН ОЛОН СУВАГ ДАМЖУУЛАХ", 16, true));
            body.AppendChild(CreateStyledParagraph("ҮЙЛЧИЛГЭЭНИЙ ГЭРЭЭ", 16, true));

            Table loanIdCreatedDateTable = new Table();

            Run firstRowRun = new Run(
                new RunProperties(new Bold()),
                new Text("Гэрээний хавсралт: № "),
                new Text(id.ToString())
            );

            Run secondRowRun = new Run(
                new RunProperties(new Bold()),
                new Text($"Гэрээ байгуулсан огноо:"),
                new Text(CreatedDate.ToString("yyyy/MM/dd"))
            );

            TableRow firstRow = new TableRow(
                new TableCell(new Paragraph(firstRowRun))
            );

            TableRow secondRow = new TableRow(
                new TableCell(new Paragraph(secondRowRun))
            );

            loanIdCreatedDateTable.AppendChild(firstRow);
            loanIdCreatedDateTable.AppendChild(secondRow);
            body.Append(loanIdCreatedDateTable);


            CreateCustomerInfoTable(body, name, customerId, phone1, phone2,
                      city, district, subDistrict, street, number);

            body.AppendChild(CreateStyledParagraph("Гэрээний хавсралт №2", 16, true));

            Table paymentHeaderTable = new Table();
            paymentHeaderTable.AppendChild(CreateTableBorders());
            paymentHeaderTable.Append(
                new TableRow(
                    CreateBoldTableCell("ТӨЛБӨРИЙН НӨХЦӨЛ:"),
                    CreateBoldTableCell("БЭЛЭН"),
                    CreateBoldTableCell("ЗЭЭЛ ✓")
                )
            );
            body.AppendChild(paymentHeaderTable);

            Paragraph paymentTitle = CreateParagraph("ТӨХӨӨРӨМЖИЙГ ЗЭЭЛЭЭР ХУДАЛДАХ, ХУДАЛДАН АВАХ НӨХЦӨЛ", JustificationValues.Center);
            paymentTitle.PrependChild(new ParagraphProperties(
                new RunProperties(new Bold())
            ));
            body.AppendChild(paymentTitle);

            Table paymentTable = new Table();
            paymentTable.AppendChild(CreateTableBorders());

            paymentTable.Append(
                new TableRow(
                    CreateTableCell("ТӨХӨӨРӨМЖИЙН ТӨРӨЛ", true),
                    CreateTableCell("ЗЭЭЛИЙН АНГИЛАЛ", true),
                    CreateTableCell("УРЬДЧИЛГАА ТӨЛБӨР", true),
                    CreateTableCell("ЗЭЭЛИЙН ХУГАЦАА", true),
                    CreateTableCell("САРД ТӨЛӨХ ЗЭЭЛИЙН ТӨЛБӨР ДҮН", true),
                    CreateTableCell("ТӨЛБӨРИЙН НИЙТ ДҮН", true),
                    CreateTableCell("Сонгосон нөхцлийн ард (Зөвшөөрөв) гэж бичив", true)
                )
            );
            string userPaidStr = paid.ToString().Replace(",", "").Trim();
            var paymentOptions = new[]
            {
                new { Type = "Иж бүрэн төхөөрөмж", Code = "А", DownPayment = "126,000", Term = "4 сар", Monthly = "23,500", Total = "220,000" },
                new { Type = "Иж бүрэн төхөөрөмж", Code = "Б", DownPayment = "84,000", Term = "5 сар", Monthly = "28,200", Total = "225,000" },
                new { Type = "Иж бүрэн төхөөрөмж", Code = "В", DownPayment = "80,000", Term = "6 сар", Monthly = "20,000", Total = "200,000" },
                new { Type = "Иж бүрэн төхөөрөмж", Code = "Г", DownPayment = "60,000", Term = "6 сар", Monthly = "25,000", Total = "210,000" },
                new { Type = "Иж бүрэн төхөөрөмж", Code = "Д", DownPayment = "42,000", Term = "6 сар", Monthly = "33,000", Total = "240,000" },
                new { Type = "Иж бүрэн төхөөрөмж", Code = "Е", DownPayment = "40,000", Term = "6 сар", Monthly = "30,000", Total = "220,000" },
                new { Type = "Иж бүрэн төхөөрөмж", Code = "Ё", DownPayment = "20,000", Term = "11 сар", Monthly = "20,000", Total = "240,000" },
                new { Type = "Дан төхөөрөмж", Code = "Ж", DownPayment = "35,000", Term = "6 сар", Monthly = "27,500", Total = "200,000" },
                new { Type = "Дан төхөөрөмж", Code = "З", DownPayment = "45,000", Term = "5 сар", Monthly = "25,000", Total = "170,000" },
                new { Type = "Дан төхөөрөмж", Code = "И", DownPayment = "65,000", Term = "5 сар", Monthly = "20,000", Total = "165,000" },
                
            };

            foreach (var option in paymentOptions)
            {
                string optionDownPayment = option.DownPayment.Replace(",", "").Trim();

                string checkMark = (userPaidStr == optionDownPayment) ? "✓" : "";

                paymentTable.Append(
                    new TableRow(
                        CreateTableCell(option.Type),
                        CreateTableCell(option.Code),
                        CreateTableCell(option.DownPayment),
                        CreateTableCell(option.Term),
                        CreateTableCell(option.Monthly),
                        CreateTableCell(option.Total),
                        new TableCell(
                            new Paragraph(
                                new ParagraphProperties(
                                    new Justification() { Val = JustificationValues.Center }
                                ),
                                new Run(
                                    new RunProperties(
                                        new FontSize() { Val = "28" } 
                                    ),
                                    new Text(checkMark)
                                )
                            )
                        )

                    )
                );
            }
            Console.WriteLine(paid);

            body.AppendChild(paymentTable);

            body.AppendChild(CreateStyledParagraph("1. Хэрэлэгч зээлийн төлбөрөө төгс дуусгавал төхөөрөмжийг бүрэн эрх дээр шилжүүлэх эрх үүсэх болно.", 8, true));
            body.AppendChild(CreateStyledParagraph("2. Хэрэлэгч зээлийн төлбөрөө хугацаандаа төлөхгүй тохиолдолд хэрэлэгчийн үйлчилгээг хаах болохыг анхаарна уу.", 8, true));
            body.AppendChild(CreateStyledParagraph("3. Банкны төлбөр төлөлт хийсэн болон зээлийн нөхцөлөөр худалдан авсан аль ч тохиолдолд тоног төхөөрөмжийн баталгаа хийхгүй тул хэрэлэгч та сонголтоо зөв хийнэ үү.", 8, true));

            body.AppendChild(CreateStyledParagraph("Гэрээний хавсралт №3", 16, true));

            body.AppendChild(CreateStyledParagraph("ХУЛЭЭЛГЭН ӨГСӨН ТӨХӨӨРӨМЖИЙН ЖАГСААЛТ", 16, true));

            body.AppendChild(CreateStyledParagraph($"Хүлээн авагчийн дугаар: СА:N {casId}",16, true));

            var selectedOption = paymentOptions.FirstOrDefault(option =>
                userPaidStr == option.DownPayment.Replace(",", "").Trim());

            bool isBasicDeviceOnly = selectedOption != null && selectedOption.Type == "Дан төхөөрөмж";

            var equipmentItems = new[]
            {
                new { Name = "Хүлээн авагч", Quantity = "1ш" },
                new { Name = "Удирдлага", Quantity = "1ш" },
                new { Name = "Батарей", Quantity = "2ш" },
                new { Name = "HDMI кабель", Quantity = "1ш" },
                new { Name = "16v адаптер", Quantity = "1ш" },
                new { Name = "AV кабель", Quantity = "1ш" },
                new { Name = "Гарын авлага", Quantity = "1ш" },
                new { Name = "Тавган антен (бэхэлгээний хамт)", Quantity = "1ш" },
                new { Name = "LNB дуран", Quantity = "1ш" },
                new { Name = "Кабель", Quantity = "15м" }
            };

            Table equipmentTable = new Table();
            equipmentTable.AppendChild(CreateTableBorders());

            equipmentTable.Append(
                new TableRow(
                    CreateBoldTableCell("№"),
                    CreateBoldTableCell("Дагалдах хэрэгслийн нэр"),
                    CreateBoldTableCell("Тоо ширхэг")
                )
            );

            int maxRows = isBasicDeviceOnly ? 4 : equipmentItems.Length;

            for (int i = 0; i < maxRows; i++)
            {
                equipmentTable.Append(
                    new TableRow(
                        CreateTableCell((i + 1).ToString()),
                        CreateTableCell(equipmentItems[i].Name),
                        CreateTableCell(equipmentItems[i].Quantity)
                    )
                );
            }

            body.AppendChild(equipmentTable);

            body.AppendChild(CreateStyledParagraph("ТӨЛБӨР ТӨЛӨХ БАНКНЫ ДАНС:", 16, true));
            body.AppendChild(CreateParagraph("1. Төрийн банк - 109000126176", JustificationValues.Left));
            body.AppendChild(CreateParagraph("   Хүлээн авагчийн нэр: МОНГОЛСАТ НЭТВОРКС ХХК", JustificationValues.Left));
            body.AppendChild(CreateParagraph("2. Хаан банк - 5163363676", JustificationValues.Left));
            body.AppendChild(CreateParagraph("   Хүлээн авагчийн нэр: МОНГОЛСАТ НЭТВОРКС ХХК", JustificationValues.Left));

            body.AppendChild(CreateStyledParagraph("ҮЙЛЧИЛГЭЭНИЙ ГЭРЭЭ БОЛОН ТОНОГ ТӨХӨӨРӨМЖ ХУДАЛДАХ, ХУДАЛДАН АВАХ", 12, true));
            body.AppendChild(CreateStyledParagraph("ГЭРЭЭТЭЙ ТАНИЛЦАЖ ЗӨВШӨӨРСӨН:", 12, true));

            byte[] clientSignatureBytes = image2;

            Table signatureTable = new Table(
                new TableProperties(
                    new TableWidth() { Width = "10000", Type = TableWidthUnitValues.Dxa } 
                ),
                new TableGrid(
                    new GridColumn() { Width = "3000" }, 
                    new GridColumn() { Width = "3000" }  
                )
            );

            TableRow row1 = new TableRow(
                CreateTableCell("Үйлчилгээ үзүүлэгчийг төлөөлж:", true),
                CreateTableCell("Хэрэглэгчийг төлөөлж:", true)
            );

            TableRow row2 = new TableRow(
                CreateImageCell(mainPart, signatureImage0),
                CreateImageCell(mainPart, image2)
            );

            TableRow row3 = new TableRow(
                CreateDateTableCell("Огноо: " + CreatedDate.ToString("yyyy/MM/dd")),
                CreateDateTableCell("Огноо: " + CreatedDate.ToString("yyyy/MM/dd"))
            );

            signatureTable.Append(row1, row2, row3);
            body.AppendChild(signatureTable);

            body.AppendChild(CreateStyledParagraph("Хэрэглэгчийн иргэний үнэмлэхний зураг.", 14, true));
            if (image0?.Length > 0)
            {
                body.AppendChild(CreateParagraph("", JustificationValues.Center));
                AddJpegImage(mainPart, image0, body);
            }
            if (image1?.Length > 0)
            {
                body.AppendChild(CreateParagraph("", JustificationValues.Center));
                AddJpegImage(mainPart, image1, body);
            }

            mainPart.Document.Save();
        }
    }

    static TableCell CreateDateTableCell(string text)
    {
        var cell = new TableCell(
            new Paragraph(
                new Run(
                    new Text(text)
                )
            )
        );

        cell.TableCellProperties = new TableCellProperties();

        var rightMargin = new TableCellMargin();
        rightMargin.Append(new TableWidth()
        {
            Type = TableWidthUnitValues.Dxa,
            Width = "25"
        });

        cell.TableCellProperties.Append(rightMargin);

        return cell;
    }

    private static Paragraph CreateStyledParagraph(string text, int fontSize, bool isBold)
    {
        Paragraph paragraph = new Paragraph(
            new ParagraphProperties(
                new SpacingBetweenLines() { After = "0" } 
            ),
            new Run(
                new RunProperties(
                    new FontSize() { Val = (fontSize * 2).ToString() }, 
                    new Bold() { Val = isBold }
                ),
                new Text(text)
            )
        );
        return paragraph;
    }

    static void CreateCustomerInfoTable(Body body, string name, string customerId, string phone1, string phone2,
                                 string city, string district, string subDistrict, string street, string number)
    {
        Table table = new Table();

        TableProperties tableProperties = new TableProperties(
            new TableBorders(
                new TopBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new BottomBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new LeftBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new RightBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new InsideHorizontalBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new InsideVerticalBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" }
            ),
            new TableWidth() { Width = "100%", Type = TableWidthUnitValues.Pct }
        );

        table.AppendChild(tableProperties);

        table.Append(
            new TableRow(
                CreateTableCellWithBorders("ХУВИЙН МЭДЭЭЛЭЛ", isBold: true),
                CreateTableCellWithBorders("ОРШИН СУУГАА ХАЯГ", isBold: true)
            )
        );

        table.Append(
            new TableRow(
                CreateTableCellWithBorders("Эцэг/Эх/-ийн нэр*:"),
                CreateTableCellWithBorders($"Хот/аймаг*: {city}    Дүүрэг/сум*: {district}")
            ),
            new TableRow(
                CreateTableCellWithBorders($"Өөрийн нэр*: {name}"),
                CreateTableCellWithBorders($"Хороо/баг*: {subDistrict}    Гудамж*: {street}")
            ),
            new TableRow(
                CreateTableCellWithBorders($"Регистрийн дугаар*: {customerId}"),
                CreateTableCellWithBorders($"Байр*:     Тоот*: {number}")
            ),
            new TableRow(
                CreateTableCellWithBorders($"Утасны дугаар 1*: {phone1}"),
                CreateTableCellWithBorders($"Утасны дугаар 2*: {phone2}")
            )
        );
        

        body.AppendChild(table);
    }

    private static TableCell CreateBoldTableCell(string text)
    {
        return new TableCell(
            new Paragraph(
                new Run(
                    new Text(text),
                    new RunProperties(new Bold())
                )
            )
        );
    }

    private static TableCell CreateTableCellWithBorders(string text, bool isBold = false)
    {
        TableCell cell = new TableCell(
            new TableCellProperties(
                new TableCellBorders(
                    new TopBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                    new BottomBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                    new LeftBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                    new RightBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" }
                )
            ),
            new Paragraph(
                new Run(
                    new Text(text) { Space = SpaceProcessingModeValues.Preserve }
                )
                { RunProperties = isBold ? new RunProperties(new Bold()) : null }
            )
        );

        return cell;
    }
    private static TableProperties CreateTableBorders()
    {
        return new TableProperties(
            new TableBorders(
                new TopBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new BottomBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new LeftBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new RightBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new InsideHorizontalBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new InsideVerticalBorder() { Val = BorderValues.Single, Size = 4, Color = "000000" }
            ),
            new TableWidth() { Width = "100%", Type = TableWidthUnitValues.Pct }
        );
    }

    private static TableCell CreateTableCell(string text, bool isBold = false)
    {
        return new TableCell(
            new Paragraph(
                new Run(
                    new Text(text) { Space = SpaceProcessingModeValues.Preserve }
                )
                { RunProperties = isBold ? new RunProperties(new Bold()) : null }
            )
        );
    }

    static Paragraph CreateParagraph(string text, JustificationValues justification)
    {
        Paragraph paragraph = new Paragraph(
            new ParagraphProperties(
                new Justification() { Val = justification }
            ),
            new Run(
                new Text(text)
            )
        );
        return paragraph;
    }

    static TableCell CreateTableCell(string text)
    {
        return new TableCell(
            new Paragraph(
                new Run(
                    new Text(text)
                )
            )
        );
    }

    static TableRow CreateInfoRow(string leftLabel, string leftValue, string rightLabel, string rightValue)
    {
        TableRow row = new TableRow();

        string leftContent = string.IsNullOrEmpty(leftLabel) ? leftValue : $"{leftLabel}    {leftValue}";
        string rightContent = string.IsNullOrEmpty(rightLabel) ? rightValue : $"{rightLabel}    {rightValue}";

        row.Append(
            CreateTableCell(leftContent),
            CreateTableCell(rightContent)
        );

        return row;
    }
    


    static void AddJpegImage(MainDocumentPart mainPart, byte[] imageBytes, Body body)
    {
        ImagePart imagePart = mainPart.AddImagePart(ImagePartType.Jpeg);
        using (MemoryStream stream = new MemoryStream(imageBytes))
        {
            imagePart.FeedData(stream);
        }
    
        var element = new Drawing(
            new DW.Inline(
                new DW.Extent() { Cx = 4000000L, Cy = 3000000L },
                new DW.EffectExtent() { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                new DW.DocProperties() { Id = 1U, Name = "Picture 1" },
                new DW.NonVisualGraphicFrameDrawingProperties(
                    new A.GraphicFrameLocks() { NoChangeAspect = true }),
                new A.Graphic(
                    new A.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties() { Id = 0U, Name = "Image.jpg" },
                                new PIC.NonVisualPictureDrawingProperties()),
                            new PIC.BlipFill(
                                new A.Blip() { Embed = mainPart.GetIdOfPart(imagePart) },
                                new A.Stretch(new A.FillRectangle())),
                            new PIC.ShapeProperties(
                                new A.Transform2D(
                                    new A.Offset() { X = 0L, Y = 0L },
                                    new A.Extents() { Cx = 3000000L, Cy = 2000000L }),
                                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }))
                    ) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" })
            ) { DistanceFromTop = 0U, DistanceFromBottom = 0U, DistanceFromLeft = 0U, DistanceFromRight = 0U });
    
        body.AppendChild(new Paragraph(new Run(element)));
    }

    static TableCell CreateSignatureImageCell(MainDocumentPart mainPart, byte[] imageBytes)
    {
        if (imageBytes == null || imageBytes.Length == 0)
            return new TableCell(new Paragraph(new Run(new Text(""))));


        ImagePart imagePart = mainPart.AddImagePart(ImagePartType.Png);
        using (MemoryStream stream = new MemoryStream(imageBytes))
        {
            imagePart.FeedData(stream);
        }

        string imagePartId = mainPart.GetIdOfPart(imagePart);

        var element = new Drawing(
            new DW.Inline(
                new DW.Extent() { Cx = 1500000L, Cy = 400000L }, 
                new DW.EffectExtent()
                {
                    LeftEdge = 0L,
                    TopEdge = 0L,
                    RightEdge = 0L,
                    BottomEdge = 0L
                },
                new DW.DocProperties() { Id = 1U, Name = "Signature" },
                new DW.NonVisualGraphicFrameDrawingProperties(
                    new A.GraphicFrameLocks() { NoChangeAspect = true }),
                new A.Graphic(
                    new A.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties() { Id = 0U, Name = "Signature.jpg" },
                                new PIC.NonVisualPictureDrawingProperties()),
                            new PIC.BlipFill(
                                new A.Blip() { Embed = mainPart.GetIdOfPart(imagePart) },
                                new A.Stretch(new A.FillRectangle())),
                            new PIC.ShapeProperties(
                                new A.Transform2D(
                                    new A.Offset() { X = 0L, Y = 0L },
                                    new A.Extents() { Cx = 1500000L, Cy = 500000L }),
                                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }))
                    )
                    { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" })
            )
            {
                DistanceFromTop = 0U,
                DistanceFromBottom = 0U,
                DistanceFromLeft = 0U,
                DistanceFromRight = 0U
            });

        return new TableCell(new Paragraph(new Run(element)));
    }

    static TableCell CreateImageCell(MainDocumentPart mainPart, byte[] imageBytes, long width = 1500000L, long height = 400000L)
    {
        if (imageBytes == null || imageBytes.Length == 0)
            return new TableCell(new Paragraph(new Run(new Text(""))));

        ImagePart imagePart = mainPart.AddImagePart(ImagePartType.Jpeg);
        using (MemoryStream stream = new MemoryStream(imageBytes))
        {
            imagePart.FeedData(stream);
        }

        string imagePartId = mainPart.GetIdOfPart(imagePart);

        var drawing = new Drawing(
            new DW.Inline(
                new DW.Extent() { Cx = width, Cy = height },
                new DW.EffectExtent() { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                new DW.DocProperties() { Id = (UInt32Value)1U, Name = "Image" },
                new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks() { NoChangeAspect = true }),
                new A.Graphic(
                    new A.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties() { Id = 0U, Name = "Image" },
                                new PIC.NonVisualPictureDrawingProperties()),
                            new PIC.BlipFill(
                                new A.Blip() { Embed = imagePartId },
                                new A.Stretch(new A.FillRectangle())),
                            new PIC.ShapeProperties(
                                new A.Transform2D(
                                    new A.Offset() { X = 0L, Y = 0L },
                                    new A.Extents() { Cx = width, Cy = height }),
                                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })
                        )
                    )
                    { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }
                )
            )
        );

        return new TableCell(new Paragraph(new Run(drawing)));
    }






    static void AddPngImage(MainDocumentPart mainPart, byte[] imageBytes, Body body)
    {
        if (imageBytes == null || imageBytes.Length == 0)
            return;

        ImagePart imagePart = mainPart.AddImagePart(ImagePartType.Png);
        using (MemoryStream stream = new MemoryStream(imageBytes))
        {
            imagePart.FeedData(stream);
        }

        string imagePartId = mainPart.GetIdOfPart(imagePart);

        long imageWidth = 6500000L; 
        long imageHeight = 8000000L; 

        var drawing = new Drawing(
            new DW.Inline(
                new DW.Extent() { Cx = imageWidth, Cy = imageHeight },

                new DW.EffectExtent()
                {
                    LeftEdge = 0L,
                    TopEdge = 0L,
                    RightEdge = 0L,
                    BottomEdge = 0L
                },

                new DW.DocProperties()
                {
                    Id = 1U,
                    Name = "Picture 1"
                },

                new DW.NonVisualGraphicFrameDrawingProperties(
                    new A.GraphicFrameLocks() { NoChangeAspect = true }
                ),

                new A.Graphic(
                    new A.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties()
                                {
                                    Id = 0U,
                                    Name = "Image.png"
                                },
                                new PIC.NonVisualPictureDrawingProperties()
                            ),

                            new PIC.BlipFill(
                                new A.Blip()
                                {
                                    Embed = imagePartId,
                                    CompressionState = A.BlipCompressionValues.Print
                                },
                                new A.Stretch(
                                    new A.FillRectangle()
                                )
                            ),

                            new PIC.ShapeProperties(
                                new A.Transform2D(
                                    new A.Offset() { X = 0L, Y = 0L },
                                    new A.Extents() { Cx = imageWidth, Cy = imageHeight }
                                ),
                                new A.PresetGeometry(
                                    new A.AdjustValueList()
                                )
                                { Preset = A.ShapeTypeValues.Rectangle }
                            )
                        )
                    )
                    { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }
                )
            )
            {
                DistanceFromTop = 0U,
                DistanceFromBottom = 0U,
                DistanceFromLeft = 0U,
                DistanceFromRight = 0U
            }
        );

        body.AppendChild(
            new Paragraph(
                new Run(drawing)
            )
        );
    }

    private static readonly string TermsImagePath = @"C:\\Users\\Newtech\\Desktop\\contractterms.png";

    static void AddContractTerms(MainDocumentPart mainPart, Body body)
    {
        if (!File.Exists(TermsImagePath))
        {
            Console.WriteLine($"Terms image not found at: {TermsImagePath}");
            return;
        }

        try
        {
            byte[] termsImage = File.ReadAllBytes(TermsImagePath);
            AddPngImage(mainPart, termsImage, body);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error adding terms image: {ex.Message}");
        }
    }

    static void AddJpegImageFromUrl(MainDocumentPart mainPart, string imageUrl, Body body, string localFolderPath)
    {
        if (string.IsNullOrEmpty(imageUrl)) return;

        try
        {
            if (!imageUrl.ToLower().EndsWith(".jpg"))
            {
                imageUrl += ".jpg";
            }

            if (!Directory.Exists(localFolderPath))
            {
                Directory.CreateDirectory(localFolderPath);
            }

            string fileName = Path.GetFileName(new Uri(imageUrl).LocalPath);
            string localPath = Path.Combine(localFolderPath, fileName);

            using (HttpClient client = new HttpClient())
            {
                byte[] imageBytes = client.GetByteArrayAsync(imageUrl).Result;

                File.WriteAllBytes(localPath, imageBytes);

                ImagePart imagePart = mainPart.AddImagePart(ImagePartType.Jpeg);
                using (MemoryStream stream = new MemoryStream(imageBytes))
                {
                    imagePart.FeedData(stream);
                }

                AppendImage(mainPart, imagePart, 4000000L, 3000000L, body);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error processing image: {ex.Message}");
        }
    }

    static void AppendImage(MainDocumentPart mainPart, ImagePart imagePart, long cx, long cy, Body body)
    {
        string relId = mainPart.GetIdOfPart(imagePart);
        var drawing = new Drawing(
            new DW.Inline(
                new DW.Extent() { Cx = cx, Cy = cy },
                new DW.EffectExtent(),
                new DW.DocProperties { Id = 1U, Name = "Image" },
                new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
                new A.Graphic(
                    new A.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties { Id = 0U, Name = "Image.jpg" },
                                new PIC.NonVisualPictureDrawingProperties()),
                            new PIC.BlipFill(
                                new A.Blip { Embed = relId },
                                new A.Stretch(new A.FillRectangle())),
                            new PIC.ShapeProperties(
                                new A.Transform2D(
                                    new A.Offset { X = 0L, Y = 0L },
                                    new A.Extents { Cx = cx, Cy = cy }),
                                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle })
                        )
                    )
                    { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" })
            )
        );

        body.AppendChild(new Paragraph(new Run(drawing)));
    }

    static TableCell CreateCell(string text)
    {
        TableCell cell = new TableCell();
        cell.Append(new Paragraph(new Run(new DocumentFormat.OpenXml.Math.Text(text))));
        return cell;
    }
}