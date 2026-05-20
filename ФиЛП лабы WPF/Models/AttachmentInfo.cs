using System.IO;

namespace SimpleLetterGenerator.Models
{
    public class AttachmentInfo
    {
        public string FilePath { get; set; }
        public string FileName { get; set; }
        public int PageCount { get; set; }

        private static readonly HashSet<string> ImageExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".png", ".jpg", ".jpeg", ".jfif", ".pjpeg", ".pjp",
            ".webp", ".gif", ".bmp", ".dib",
            ".tiff", ".tif",
            ".heic", ".heif", ".heics", ".heifs",
            ".raw", ".cr2", ".cr3", ".nef", ".nrw", ".dng", ".arw", ".orf", ".rw2", ".pef", ".raf",
            ".svg", ".svgz", ".eps", ".ai",
            ".pdf",
            ".ico", ".cur",
            ".xcf", ".psd", ".psb"
        };

        public AttachmentInfo(string filePath)
        {
            FilePath = filePath;
            FileName = Path.GetFileName(filePath);
            PageCount = CalculatePages(filePath);
        }

        private int CalculatePages(string filePath)
        {
            try
            {
                string ext = Path.GetExtension(filePath).ToLower();

                if (ext == ".txt" || ext == ".log" || ext == ".csv")
                {
                    int lines = File.ReadAllLines(filePath).Length;
                    return Math.Max(1, (int)Math.Ceiling(lines / 60.0));
                }
                else if (ext == ".docx")
                {
                    return CountDocxPages(filePath);
                }
                else
                {
                    return 1;
                }
            }
            catch
            {
                return 1;
            }
        }

        private int CountDocxPages(string filePath)
        {
            try
            {
                using (var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(filePath, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    int paragraphs = body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>().Count();
                    return Math.Max(1, (int)Math.Ceiling(paragraphs / 30.0));
                }
            }
            catch
            {
                return 1;
            }
        }

        // Проверка наличия изображений
        public bool IsImageOrContainsImages()
        {
            string ext = Path.GetExtension(FilePath).ToLower();

            // Проверка по расширению
            if (ImageExtensions.Contains(ext))
            {
                return true;
            }

            // Проверка наличия изображений внутри
            if (ext == ".docx")
            {
                return ContainsImagesInsideDocx();
            }

            return false;
        }

        // Дополнительная проверка на наличие изображений
        private bool ContainsImagesInsideDocx()
        {
            try
            {
                using (var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(FilePath, false))
                {
                    var imageParts = doc.MainDocumentPart.ImageParts;
                    if (imageParts.Any()) return true;

                    var blips = doc.MainDocumentPart.Document.Body
                        .Descendants<DocumentFormat.OpenXml.Drawing.Blip>();
                    if (blips.Any()) return true;

                    var drawings = doc.MainDocumentPart.Document.Body
                        .Descendants<DocumentFormat.OpenXml.Wordprocessing.Drawing>();
                    if (drawings.Any()) return true;

                    return false;
                }
            }
            catch
            {
                return true;
            }
        }

        public string GetContent()
        {
            try
            {
                string ext = Path.GetExtension(FilePath).ToLower();

                if (ext == ".txt" || ext == ".log" || ext == ".csv")
                {
                    return File.ReadAllText(FilePath);
                }
                else if (ext == ".docx")
                {
                    return ExtractDocxText(FilePath);
                }
                else
                {
                    return $"[Файл типа {ext} - предпросмотр недоступен]";
                }
            }
            catch (Exception ex)
            {
                return $"[Ошибка чтения файла: {ex.Message}]";
            }
        }

        private string ExtractDocxText(string filePath)
        {
            try
            {
                using (var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(filePath, false))
                {
                    var body = doc.MainDocumentPart.Document.Body;
                    var texts = body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>()
                        .Select(t => t.Text);
                    return string.Join("\n", texts);
                }
            }
            catch
            {
                return "[Не удалось извлечь текст из DOCX]";
            }
        }
    }
}