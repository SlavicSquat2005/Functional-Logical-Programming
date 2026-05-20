using Microsoft.Win32;
using SimpleLetterGenerator.Models;
using System.Collections.ObjectModel;
using System.IO;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Animation;

namespace SimpleLetterGenerator
{
    public partial class MainWindow : Window
    {
        private ObservableCollection<AttachmentInfo> attachments = new ObservableCollection<AttachmentInfo>();
        private bool isPreviewVisible = false;

        public MainWindow()
        {
            InitializeComponent();
            AttachmentsList.ItemsSource = attachments;
            attachments.CollectionChanged += Attachments_CollectionChanged;
            LoadDefaultData();
        }

        private void LoadDefaultData()
        {
            txtImagePath.Text = @"C:\Users\slav2\OneDrive\Изображения\День Победы.jpg";
            txtStudentName.Text = "Галица Вячеслав Андреевич";
            txtGroup.Text = "ИДБ-23-03";
            txtStudentPhone.Text = "+7 (965) 341-95-80";
            txtStudentEmail.Text = "slav2005pro@gmail.com";
            txtRecordBook.Text = "123074";
            txtRecipientPost.Text = "Ректору";
            txtRecipientCompany.Text = "ФГАОУ ВО \"МГТУ \"СТАНКИН\"";
            txtRecipientName.Text = "Падалкину Борису Васильевичу";
            txtDate.Text = DateTime.Now.ToString("dd.MM.yyyy");
            txtNumber.Text = "09-05/" + DateTime.Now.Year;
            txtSubject.Text = "О проведении образовательно-развлекательных мероприятий, " +
                              "посвящённых празднованию Дня Победы 9 мая";
            txtBody.Text = "Уважаемый Борис Васильевич!\n\n" +
                          "В преддверии 81-й годовщины Победы в Великой Отечественной войне 1941-1945 годов " +
                          "студенческий актив факультета информационных систем и технологий выступает с инициативой " +
                          "проведения комплекса образовательно-развлекательных мероприятий, посвящённых этому великому празднику.\n\n" +
                          "Предлагаемый план мероприятий включает:\n" +
                          "1. Историческую викторину «Дорогами Победы» (5 мая, аудитория 0806).\n" +
                          "2. Выставку студенческих проектов «Технологии военных лет» (6-8 мая, холл главного корпуса).\n" +
                          "3. Торжественный концерт «Песни, с которыми мы победили» (8 мая, актовый зал, 16:00).\n" +
                          "4. Военно-патриотический квест «Зарница» (9 мая, университетский парк, 12:00).\n" +
                          "5. Полевую кухню для ветеранов и студентов (9 мая, центральная площадь, 14:00).\n\n" +
                          "Мероприятия направлены на сохранение исторической памяти, патриотическое воспитание молодёжи " +
                          "и укрепление связи поколений. Планируется участие ветеранов Великой Отечественной войны, " +
                          "тружеников тыла и детей войны.\n\n" +
                          "Студенческий совет берёт на себя полную организацию мероприятий. Просим Вашего разрешения " +
                          "на проведение указанных мероприятий и оказание содействия в предоставлении помещений " +
                          "и технического оборудования.\n\n" +
                          "С уважением и глубокой признательностью за Вашу поддержку,\n" +
                          "студент группы ИДБ-23-03 Галица Вячеслав Андреевич.";

            attachments.Clear();
            ClearFieldHighlights();
        }

        private void Attachments_CollectionChanged(object sender, System.Collections.Specialized.NotifyCollectionChangedEventArgs e)
        {
            UpdateAttachmentsSummary();
        }

        private void UpdateAttachmentsSummary()
        {
            if (attachments.Count == 0)
            {
                txtAttachmentsSummary.Text = "Нет приложений";
                return;
            }

            string summary = "";
            if (attachments.Count == 1)
            {
                var att = attachments[0];
                summary = $"Приложение: {att.FileName}, {att.PageCount} л.";
            }
            else
            {
                for (int i = 0; i < attachments.Count; i++)
                {
                    var att = attachments[i];
                    summary += $"Приложение {i + 1}: {att.FileName}, {att.PageCount} л.";
                    if (i < attachments.Count - 1) summary += "\n";
                }
            }
            txtAttachmentsSummary.Text = summary;
        }

        private void BrowseImage_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dialog = new OpenFileDialog
            {
                Filter = "Изображения (*.png;*.jpg;*.jpeg;*.bmp)|*.png;*.jpg;*.jpeg;*.bmp|Все файлы (*.*)|*.*",
                Title = "Выберите изображение для шапки документа"
            };

            if (dialog.ShowDialog() == true)
            {
                txtImagePath.Text = dialog.FileName;
            }
        }

        private void AttachFile_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dialog = new OpenFileDialog
            {
                Filter = "Документы (*.txt;*.docx;*.log;*.csv)|*.txt;*.docx;*.log;*.csv|Все файлы (*.*)|*.*",
                Title = "Выберите файл для приложения (изображения запрещены)",
                Multiselect = true
            };

            if (dialog.ShowDialog() == true)
            {
                foreach (string filePath in dialog.FileNames)
                {
                    try
                    {
                        AttachmentInfo info = new AttachmentInfo(filePath);

                        // Проверка наличия изображений
                        if (info.IsImageOrContainsImages())
                        {
                            string ext = Path.GetExtension(filePath).ToUpper();
                            MessageBox.Show(
                                $"Файл '{info.FileName}' является изображением или содержит изображения!\n\n" +
                                $"Тип файла: {ext}\n\n" +
                                $"Вложения с изображениями строго запрещены.",
                                "Изображения запрещены",
                                MessageBoxButton.OK,
                                MessageBoxImage.Error);
                            continue;
                        }

                        // Проверка наличия дубликатов
                        if (attachments.Any(a => a.FilePath == filePath))
                        {
                            MessageBox.Show($"Файл '{info.FileName}' уже добавлен.",
                                "Предупреждение", MessageBoxButton.OK, MessageBoxImage.Warning);
                            continue;
                        }

                        attachments.Add(info);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Ошибка при добавлении файла '{Path.GetFileName(filePath)}':\n{ex.Message}",
                            "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
                    }
                }
            }
        }

        private void ViewAttachment_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.Tag is AttachmentInfo info)
            {
                ShowPreview(info);
            }
        }

        private void DeleteAttachment_Click(object sender, RoutedEventArgs e)
        {
            if (sender is Button button && button.Tag is AttachmentInfo info)
            {
                attachments.Remove(info);
            }
        }

        private void ShowPreview(AttachmentInfo info)
        {
            txtPreviewContent.Text = info.GetContent();
            txtPreviewInfo.Text = $"Файл: {info.FileName} | Листов: {info.PageCount}";

            if (!isPreviewVisible)
            {
                ShowPreviewPanel();
            }
        }

        private void ShowPreviewPanel()
        {
            DoubleAnimation animation = new DoubleAnimation
            {
                From = 0,
                To = 500,
                Duration = TimeSpan.FromMilliseconds(300),
                EasingFunction = new QuadraticEase { EasingMode = EasingMode.EaseOut }
            };

            PreviewPanel.BeginAnimation(WidthProperty, animation);
            isPreviewVisible = true;
        }

        private void HidePreview_Click(object sender, RoutedEventArgs e)
        {
            DoubleAnimation animation = new DoubleAnimation
            {
                From = PreviewPanel.ActualWidth,
                To = 0,
                Duration = TimeSpan.FromMilliseconds(300),
                EasingFunction = new QuadraticEase { EasingMode = EasingMode.EaseIn }
            };

            animation.Completed += (s, args) =>
            {
                PreviewPanel.Width = 0;
            };

            PreviewPanel.BeginAnimation(WidthProperty, animation);
            isPreviewVisible = false;
        }

        private void ClearButton_Click(object sender, RoutedEventArgs e)
        {
            // Очищаем все текстовые поля
            txtImagePath.Text = "";
            txtStudentName.Text = "";
            txtGroup.Text = "";
            txtStudentPhone.Text = "";
            txtStudentEmail.Text = "";
            txtRecordBook.Text = "";
            txtRecipientPost.Text = "";
            txtRecipientCompany.Text = "";
            txtRecipientName.Text = "";
            txtDate.Text = "";
            txtNumber.Text = "";
            txtSubject.Text = "";
            txtBody.Text = "";

            attachments.Clear();

            // Сбрас панели предпросмотра
            if (isPreviewVisible)
            {
                DoubleAnimation animation = new DoubleAnimation
                {
                    From = PreviewPanel.ActualWidth,
                    To = 0,
                    Duration = TimeSpan.FromMilliseconds(300),
                    EasingFunction = new QuadraticEase { EasingMode = EasingMode.EaseIn }
                };

                animation.Completed += (s, args) =>
                {
                    PreviewPanel.Width = 0;
                };

                PreviewPanel.BeginAnimation(WidthProperty, animation);
                isPreviewVisible = false;
            }

            ClearFieldHighlights();

            UpdateAttachmentsSummary();
        }

        private void GenerateButton_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (!ValidateForm()) return;

                SaveFileDialog saveDialog = new SaveFileDialog
                {
                    Filter = "Документы Word (*.docx)|*.docx",
                    FileName = $"Заявка_9мая_{txtStudentName.Text.Split(' ')[0]}_{DateTime.Now:dd.MM.yyyy}.docx",
                    InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
                };

                if (saveDialog.ShowDialog() == true)
                {
                    DocxGenerator generator = new DocxGenerator();
                    string imagePath = File.Exists(txtImagePath.Text) ? txtImagePath.Text : null;
                    string attachmentsText = GetAttachmentsTextForDocument();

                    generator.CreateMay9Letter(
                        saveDialog.FileName,
                        imagePath,
                        txtStudentName.Text,
                        txtGroup.Text,
                        txtStudentPhone.Text,
                        txtStudentEmail.Text,
                        txtRecordBook.Text,
                        txtDate.Text,
                        txtNumber.Text,
                        txtRecipientPost.Text,
                        txtRecipientCompany.Text,
                        txtRecipientName.Text,
                        txtSubject.Text,
                        txtBody.Text,
                        attachmentsText
                    );

                    MessageBox.Show($"Заявка успешно создана!\n\nФайл сохранён:\n{saveDialog.FileName}",
                        "Успех", MessageBoxButton.OK, MessageBoxImage.Information);

                    if (MessageBox.Show("Открыть созданный документ?", "Открыть файл",
                        MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
                    {
                        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                        {
                            FileName = saveDialog.FileName,
                            UseShellExecute = true
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при создании документа:\n\n{ex.Message}",
                    "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        // Базовая валидация
        private bool ValidateForm()
        {
            bool isValid = true;
            ClearFieldHighlights();

            if (string.IsNullOrWhiteSpace(txtStudentName.Text))
            {
                HighlightField(txtStudentName, "Заполните ФИО студента");
                isValid = false;
            }

            if (string.IsNullOrWhiteSpace(txtGroup.Text))
            {
                HighlightField(txtGroup, "Заполните группу");
                isValid = false;
            }

            if (!string.IsNullOrWhiteSpace(txtStudentPhone.Text))
            {
                if (!Regex.IsMatch(txtStudentPhone.Text, @"^\+\d{1,3}\s*\(\d{3,5}\)\s*\d{2,3}-\d{2}-\d{2}$"))
                {
                    HighlightField(txtStudentPhone, "Формат: +7 (999) 123-45-67");
                    isValid = false;
                }
            }

            if (!string.IsNullOrWhiteSpace(txtStudentEmail.Text))
            {
                if (!txtStudentEmail.Text.Contains("@"))
                {
                    HighlightField(txtStudentEmail, "Email должен содержать @");
                    isValid = false;
                }
            }

            if (string.IsNullOrWhiteSpace(txtDate.Text))
            {
                HighlightField(txtDate, "Заполните дату");
                isValid = false;
            }
            else if (!Regex.IsMatch(txtDate.Text, @"^\d{2}\.\d{2}\.\d{4}$"))
            {
                HighlightField(txtDate, "Формат: дд.мм.гггг");
                isValid = false;
            }

            if (string.IsNullOrWhiteSpace(txtNumber.Text))
            {
                HighlightField(txtNumber, "Заполните номер");
                isValid = false;
            }

            if (string.IsNullOrWhiteSpace(txtRecipientPost.Text))
            {
                HighlightField(txtRecipientPost, "Заполните должность");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(txtRecipientCompany.Text))
            {
                HighlightField(txtRecipientCompany, "Заполните организацию");
                isValid = false;
            }
            if (string.IsNullOrWhiteSpace(txtRecipientName.Text))
            {
                HighlightField(txtRecipientName, "Заполните ФИО получателя");
                isValid = false;
            }

            if (string.IsNullOrWhiteSpace(txtSubject.Text))
            {
                HighlightField(txtSubject, "Заполните тему");
                isValid = false;
            }

            if (string.IsNullOrWhiteSpace(txtBody.Text))
            {
                HighlightField(txtBody, "Заполните текст заявки");
                isValid = false;
            }

            if (!isValid)
            {
                MessageBox.Show("Исправьте ошибки в полях, выделенных красным.\nНаведите курсор на поле для подсказки.",
                    "Ошибка валидации", MessageBoxButton.OK, MessageBoxImage.Warning);
            }

            return isValid;
        }

        private void HighlightField(TextBox textBox, string tooltip)
        {
            textBox.BorderBrush = new SolidColorBrush(Colors.Red);
            textBox.BorderThickness = new Thickness(2);
            textBox.Background = new SolidColorBrush(Color.FromArgb(20, 255, 0, 0));
            textBox.ToolTip = tooltip;
        }

        private void ClearFieldHighlights()
        {
            var allTextBoxes = new[] {
                txtStudentName, txtGroup, txtStudentPhone, txtStudentEmail, txtRecordBook,
                txtRecipientPost, txtRecipientCompany, txtRecipientName,
                txtDate, txtNumber, txtSubject, txtBody
            };

            foreach (var tb in allTextBoxes)
            {
                tb.BorderBrush = new SolidColorBrush(Colors.Gray);
                tb.BorderThickness = new Thickness(1);
                tb.Background = new SolidColorBrush(Colors.White);
                tb.ClearValue(ToolTipProperty);
            }
        }

        private string GetAttachmentsTextForDocument()
        {
            if (attachments.Count == 0) return "";

            string result = "";
            for (int i = 0; i < attachments.Count; i++)
            {
                result += $"{i + 1}. {attachments[i].FileName} на {attachments[i].PageCount} л.";
                if (i < attachments.Count - 1) result += "\n";
            }
            return result;
        }

        private void ResetButton_Click(object sender, RoutedEventArgs e)
        {
            LoadDefaultData();
        }
    }
}