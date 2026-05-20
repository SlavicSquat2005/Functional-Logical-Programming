using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.IO;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;

namespace SimpleLetterGenerator
{
    public class DocxGenerator
    {
        public void CreateMay9Letter(
            string filePath,
            string imagePath,
            string studentName,
            string group,
            string phone,
            string email,
            string recordBook,
            string date,
            string number,
            string recipientPost,
            string recipientCompany,
            string recipientName,
            string subject,
            string body,
            string attachments)
        {
            using (WordprocessingDocument doc = WordprocessingDocument.Create(filePath,
                WordprocessingDocumentType.Document))
            {
                MainDocumentPart mainPart = doc.AddMainDocumentPart();
                mainPart.Document = new Document();
                Body docBody = new Body();
                mainPart.Document.Append(docBody);

                if (!string.IsNullOrEmpty(imagePath) && File.Exists(imagePath))
                {
                    AddImageToDocument(docBody, mainPart, imagePath);
                }

                AddMultiLineParagraph(docBody,
                    "МИНОБРНАУКИ РОССИИ\n" +
                    "федеральное государственное автономное образовательное\n" +
                    "учреждение высшего образования\n" +
                    "«Московский государственный технологический университет\n" +
                    "«СТАНКИН»\n" +
                    "(ФГАОУ ВО «МГТУ «СТАНКИН»)",
                    true, JustificationValues.Center, "24", false);

                AddEmptyParagraph(docBody);
                AddInstituteAndDepartment(docBody);
                AddHorizontalLine(docBody);

                AddParagraph(docBody, $"От {date} № {number}",
                    false, JustificationValues.Left, "24", false);
                AddParagraph(docBody, "На № ______ от __________",
                    false, JustificationValues.Left, "24", false);

                AddEmptyParagraph(docBody);

                AddParagraph(docBody, recipientPost,
                    false, JustificationValues.Right, "24", false);
                AddParagraph(docBody, "ФГАОУ ВО «МГТУ «СТАНКИН»",
                    false, JustificationValues.Right, "20", false);
                AddParagraph(docBody, recipientName,
                    false, JustificationValues.Right, "24", false);

                AddEmptyParagraph(docBody);
                AddEmptyParagraph(docBody);

                AddMultiLineParagraph(docBody, subject,
                    true, JustificationValues.Center, "24", false);

                AddEmptyParagraph(docBody);
                AddBodyWithMixedAlignment(docBody, body);

                // Блок приложений
                if (!string.IsNullOrEmpty(attachments))
                {
                    AddEmptyParagraph(docBody);
                    AddParagraph(docBody, "Приложение:",
                        true, JustificationValues.Center, "24", false);
                    AddEmptyParagraph(docBody);

                    string[] attLines = attachments.Split(new[] { '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries);
                    foreach (string line in attLines)
                    {
                        AddParagraph(docBody, line.Trim(),
                            false, JustificationValues.Left, "24", false);
                    }
                }

                AddEmptyParagraph(docBody);
                AddEmptyParagraph(docBody);

                AddParagraph(docBody, "Студент группы " + group,
                    false, JustificationValues.Left, "24", false);
                AddEmptyParagraph(docBody);
                AddEmptyParagraph(docBody);

                AddParagraph(docBody, $"_______________ {studentName}",
                    false, JustificationValues.Right, "24", false);
                AddEmptyParagraph(docBody);

                AddParagraph(docBody, $"«___» __________ {DateTime.Now.Year} г.",
                    false, JustificationValues.Right, "24", false);

                docBody.Append(CreateSectionProperties());
                mainPart.Document.Save();
            }
        }

        // Создание таблицы для двух колонок
        private void AddInstituteAndDepartment(Body body)
        {
            Table table = new Table();

            TableProperties tableProperties = new TableProperties(
                new TableBorders(
                    new TopBorder() { Val = BorderValues.None },
                    new BottomBorder() { Val = BorderValues.None },
                    new LeftBorder() { Val = BorderValues.None },
                    new RightBorder() { Val = BorderValues.None },
                    new InsideHorizontalBorder() { Val = BorderValues.None },
                    new InsideVerticalBorder() { Val = BorderValues.None }
                ),
                new TableWidth() { Width = "5000", Type = TableWidthUnitValues.Pct }
            );
            table.Append(tableProperties);
            // Ширина колонок
            TableGrid tableGrid = new TableGrid();
            // Левая колонка
            tableGrid.Append(new GridColumn() { Width = "3500" });
            // Правая колонка
            tableGrid.Append(new GridColumn() { Width = "6500" });
            table.Append(tableGrid);

            TableRow row = new TableRow();

            // Левая ячейка
            TableCell leftCell = new TableCell();

            TableCellProperties leftCellProps = new TableCellProperties(
                new TableCellWidth() { Width = "3500", Type = TableWidthUnitValues.Pct }
            );
            leftCell.Append(leftCellProps);

            // Выравнивание влево
            Paragraph leftPara = CreateMultiLineParagraphContent(
                "Институт\nинформационных\nтехнологий",
                false, JustificationValues.Left, "20", false);
            leftCell.Append(leftPara);

            // Правая ячейка
            TableCell rightCell = new TableCell();

            TableCellProperties rightCellProps = new TableCellProperties(
                new TableCellWidth() { Width = "6500", Type = TableWidthUnitValues.Pct }
            );
            rightCell.Append(rightCellProps);

            // Выравнивание вправо
            Paragraph rightPara = CreateMultiLineParagraphContent(
                "Кафедра\nинформационных технологий\nи вычислительных систем",
                false, JustificationValues.Right, "20", false);
            rightCell.Append(rightPara);

            row.Append(leftCell);
            row.Append(rightCell);
            table.Append(row);

            body.Append(table);
        }

        // Создание параграфа с переносами
        private Paragraph CreateMultiLineParagraphContent(string text, bool bold,
            JustificationValues justification, string fontSize, bool uppercase)
        {
            Paragraph paragraph = new Paragraph();

            ParagraphProperties paragraphProperties = new ParagraphProperties();
            paragraphProperties.Append(new Justification() { Val = justification });
            paragraphProperties.Append(new SpacingBetweenLines()
            {
                After = "0",
                Line = "240",
                LineRule = LineSpacingRuleValues.Auto
            });
            paragraph.Append(paragraphProperties);

            string[] lines = text.Split(new[] { '\n', '\r' }, StringSplitOptions.None);

            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];

                if (i > 0)
                {
                    Run breakRun = CreateBreakRun(fontSize);
                    paragraph.Append(breakRun);
                }

                if (!string.IsNullOrEmpty(line))
                {
                    Run run = CreateRun(line.TrimEnd(), bold, fontSize, uppercase);
                    paragraph.Append(run);
                }
            }

            return paragraph;
        }

        // Текст заявки
        private void AddBodyWithMixedAlignment(Body body, string bodyText)
        {
            string[] lines = bodyText.Split(new[] { '\n', '\r' }, StringSplitOptions.None);

            foreach (string line in lines)
            {
                string trimmedLine = line.Trim();

                if (string.IsNullOrEmpty(trimmedLine))
                {
                    AddEmptyParagraph(body);
                }
                else if (trimmedLine.StartsWith("Уважаемый") ||
                         trimmedLine.StartsWith("Уважаемая"))
                {
                    AddParagraph(body, trimmedLine, false, JustificationValues.Left, "24", false);
                }
                else if (trimmedLine.StartsWith("Предлагаемый план") ||
                         trimmedLine.StartsWith("План мероприятий"))
                {
                    AddParagraph(body, trimmedLine, false, JustificationValues.Left, "24", false);
                }
                else if (trimmedLine.Contains("С уважением") ||
                         trimmedLine.Contains("студент группы"))
                {
                    AddParagraph(body, trimmedLine, false, JustificationValues.Left, "24", false);
                }
                else if (trimmedLine.StartsWith("1.") ||
                         trimmedLine.StartsWith("2.") ||
                         trimmedLine.StartsWith("3.") ||
                         trimmedLine.StartsWith("4.") ||
                         trimmedLine.StartsWith("5.") ||
                         trimmedLine.StartsWith("-") ||
                         trimmedLine.StartsWith("•"))
                {
                    AddParagraph(body, trimmedLine, false, JustificationValues.Both, "24", false);
                }
                else
                {
                    AddParagraph(body, trimmedLine, false, JustificationValues.Both, "24", false);
                }
            }
        }

        // Многострочный параграф
        private void AddMultiLineParagraph(Body body, string text, bool bold,
            JustificationValues justification, string fontSize, bool uppercase)
        {
            Paragraph paragraph = new Paragraph();

            ParagraphProperties paragraphProperties = new ParagraphProperties();
            paragraphProperties.Append(new Justification() { Val = justification });
            paragraphProperties.Append(new SpacingBetweenLines()
            {
                After = "60",
                Line = "240",
                LineRule = LineSpacingRuleValues.Auto
            });
            paragraph.Append(paragraphProperties);

            string[] lines = text.Split(new[] { '\n', '\r' }, StringSplitOptions.None);

            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];

                if (i > 0)
                {
                    Run breakRun = CreateBreakRun(fontSize);
                    paragraph.Append(breakRun);
                }

                if (!string.IsNullOrEmpty(line))
                {
                    Run run = CreateRun(line.TrimEnd(), bold, fontSize, uppercase);
                    paragraph.Append(run);
                }
            }

            body.Append(paragraph);
        }

        // Обычный параграф
        private void AddParagraph(Body body, string text, bool bold,
            JustificationValues justification, string fontSize, bool uppercase)
        {
            Paragraph paragraph = new Paragraph();

            ParagraphProperties paragraphProperties = new ParagraphProperties();
            paragraphProperties.Append(new Justification() { Val = justification });
            paragraphProperties.Append(new SpacingBetweenLines()
            {
                After = "60",
                Line = "240",
                LineRule = LineSpacingRuleValues.Auto
            });

            RunProperties runProperties = new RunProperties();
            runProperties.Append(new RunFonts()
            {
                Ascii = "Times New Roman",
                HighAnsi = "Times New Roman",
                EastAsia = "Times New Roman",
                ComplexScript = "Times New Roman"
            });
            runProperties.Append(new FontSize() { Val = fontSize });
            runProperties.Append(new FontSizeComplexScript() { Val = fontSize });
            runProperties.Append(new Languages() { Val = "ru-RU" });

            if (bold)
                runProperties.Append(new Bold());

            if (uppercase)
                runProperties.Append(new Caps());

            Run run = new Run();
            run.Append(runProperties);
            run.Append(new Text(text) { Space = SpaceProcessingModeValues.Preserve });

            paragraph.Append(paragraphProperties);
            paragraph.Append(run);
            body.Append(paragraph);
        }

        // Пустой параграф
        private void AddEmptyParagraph(Body body)
        {
            Paragraph paragraph = new Paragraph();
            ParagraphProperties paragraphProperties = new ParagraphProperties();
            paragraphProperties.Append(new SpacingBetweenLines()
            {
                After = "60",
                Line = "240",
                LineRule = LineSpacingRuleValues.Auto
            });
            paragraph.Append(paragraphProperties);
            body.Append(paragraph);
        }

        // Создание Run (т.е. непрерывного фрагмента текста с одинаковым форматированием)
        private Run CreateRun(string text, bool bold, string fontSize, bool uppercase)
        {
            RunProperties runProperties = new RunProperties();
            runProperties.Append(new RunFonts()
            {
                Ascii = "Times New Roman",
                HighAnsi = "Times New Roman",
                EastAsia = "Times New Roman",
                ComplexScript = "Times New Roman"
            });
            runProperties.Append(new FontSize() { Val = fontSize });
            runProperties.Append(new FontSizeComplexScript() { Val = fontSize });
            runProperties.Append(new Languages() { Val = "ru-RU" });

            if (bold)
                runProperties.Append(new Bold());

            if (uppercase)
                runProperties.Append(new Caps());

            Run run = new Run();
            run.Append(runProperties);
            run.Append(new Text(text) { Space = SpaceProcessingModeValues.Preserve });

            return run;
        }

        // Создание Run (перенос строки)
        private Run CreateBreakRun(string fontSize)
        {
            RunProperties runProperties = new RunProperties();
            runProperties.Append(new RunFonts()
            {
                Ascii = "Times New Roman",
                HighAnsi = "Times New Roman"
            });
            runProperties.Append(new FontSize() { Val = fontSize });

            Run run = new Run();
            run.Append(runProperties);
            run.Append(new Break());

            return run;
        }

        private void AddHorizontalLine(Body body)
        {
            Paragraph paragraph = new Paragraph();

            ParagraphProperties paragraphProperties = new ParagraphProperties();

            ParagraphBorders paragraphBorders = new ParagraphBorders();
            paragraphBorders.Append(new BottomBorder()
            {
                Val = BorderValues.Single,
                Size = 6,
                Space = 1,
                Color = "000000"
            });

            paragraphProperties.Append(paragraphBorders);
            paragraphProperties.Append(new SpacingBetweenLines() { After = "120" });

            paragraph.Append(paragraphProperties);
            body.Append(paragraph);
        }

        // Добавление изображения
        private void AddImageToDocument(Body body, MainDocumentPart mainPart, string imagePath)
        {
            try
            {
                string ext = Path.GetExtension(imagePath).ToLower();

                ImagePart imagePart;

                if (ext == ".png")
                    imagePart = mainPart.AddImagePart(ImagePartType.Png);
                else if (ext == ".jpg" || ext == ".jpeg")
                    imagePart = mainPart.AddImagePart(ImagePartType.Jpeg);
                else if (ext == ".bmp")
                    imagePart = mainPart.AddImagePart(ImagePartType.Bmp);
                else if (ext == ".gif")
                    imagePart = mainPart.AddImagePart(ImagePartType.Gif);
                else if (ext == ".tiff" || ext == ".tif")
                    imagePart = mainPart.AddImagePart(ImagePartType.Tiff);
                else if (ext == ".ico")
                    imagePart = mainPart.AddImagePart(ImagePartType.Icon);
                else if (ext == ".pcx")
                    imagePart = mainPart.AddImagePart(ImagePartType.Pcx);
                else if (ext == ".svg")
                    imagePart = mainPart.AddImagePart(ImagePartType.Svg);
                else
                    imagePart = mainPart.AddImagePart(ImagePartType.Png);

                using (FileStream stream = new FileStream(imagePath, FileMode.Open))
                {
                    imagePart.FeedData(stream);
                }

                string imageId = mainPart.GetIdOfPart(imagePart);

                long width = 5400000;
                long height = 3000000;

                Drawing drawing = new Drawing(
                    new DW.Inline(
                        new DW.Extent() { Cx = width, Cy = height },
                        new DW.EffectExtent()
                        {
                            LeftEdge = 0L,
                            TopEdge = 0L,
                            RightEdge = 0L,
                            BottomEdge = 0L
                        },
                        new DW.DocProperties() { Id = 1U, Name = "Image1" },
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
                                            Name = "Image1.jpg"
                                        },
                                        new PIC.NonVisualPictureDrawingProperties()
                                    ),
                                    new PIC.BlipFill(
                                        new A.Blip() { Embed = imageId },
                                        new A.Stretch(new A.FillRectangle())
                                    ),
                                    new PIC.ShapeProperties(
                                        new A.Transform2D(
                                            new A.Offset() { X = 0L, Y = 0L },
                                            new A.Extents() { Cx = width, Cy = height }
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

                Paragraph paragraph = new Paragraph(
                    new ParagraphProperties(
                        new Justification() { Val = JustificationValues.Center }
                    ),
                    new Run(drawing)
                );

                body.Append(paragraph);
            }
            catch
            {
                AddParagraph(body, "⭐ 9 МАЯ - ДЕНЬ ПОБЕДЫ ⭐", true,
                    JustificationValues.Center, "36", true);
                AddParagraph(body, "81 лет Великой Победы", true,
                    JustificationValues.Center, "28", true);
            }
        }

        // Настройка свойств страницы
        private SectionProperties CreateSectionProperties()
        {
            SectionProperties sectionProps = new SectionProperties();

            sectionProps.Append(new PageSize()
            {
                Width = 11906,
                Height = 16838,
                Orient = PageOrientationValues.Portrait
            });

            sectionProps.Append(new PageMargin()
            {
                Top = 1134,
                Right = 1134,
                Bottom = 1134,
                Left = 1701,
                Header = 720,
                Footer = 720
            });

            return sectionProps;
        }
    }
}