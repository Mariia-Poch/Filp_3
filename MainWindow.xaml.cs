using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;

namespace DocxGenerator
{
    public partial class MainWindow : Window
    {
        public ObservableCollection<Attachment> Attachments { get; set; }

        public MainWindow()
        {
            InitializeComponent();
            Attachments = new ObservableCollection<Attachment>();
            AttachmentsGrid.ItemsSource = Attachments;

            AddTextChangedHandlers();
            UpdatePreview();
        }

        private void AddTextChangedHandlers()
        {
            var textBoxes = new[] {
                DateTextBox, SenderPositionTextBox, SenderNameTextBox, SignatureNameTextBox,
                RecipientPositionTextBox, RecipientNameTextBox, ThemeTextBox, BodyTextBox
            };
            foreach (var tb in textBoxes)
            {
                tb.TextChanged += (s, e) => { UpdatePreview(); ValidateForm(); };
            }
            Attachments.CollectionChanged += (s, e) => { UpdatePreview(); };
        }

        private void ValidateForm()
        {
            bool isThemeValid = !string.IsNullOrWhiteSpace(ThemeTextBox.Text);
            bool isRecipientValid = !string.IsNullOrWhiteSpace(RecipientNameTextBox.Text);
            bool isSenderValid = !string.IsNullOrWhiteSpace(SenderNameTextBox.Text);

            if (!isThemeValid)
            {
                ValidationWarning.Text = "⚠️ Тема письма обязательна для заполнения!";
                ValidationWarning.Visibility = Visibility.Visible;
            }
            else
            {
                ValidationWarning.Visibility = Visibility.Collapsed;
            }

            GenerateButton.IsEnabled = isThemeValid && isRecipientValid && isSenderValid;
        }

        // ОБНОВЛЁННЫЙ ПРЕДПРОСМОТР БЕЗ ТАБЛИЦ
        private void UpdatePreview()
        {
            var preview = new StringBuilder();

            // Шапка компании
            preview.AppendLine("OAO «Банановый рай»");
            preview.AppendLine("Телефон 8 800-555-35-35");
            preview.AppendLine("E-mail: Bebezyana@monkey.com");
            preview.AppendLine("ОКПО 171717171, ОГРН 8080808080, ИНН 969696969, КПП 525252525");
            preview.AppendLine();

            // Дата и получатель (простой текст, без таблиц)
            preview.AppendLine($"Дата: {DateTextBox.Text}");
            if (!string.IsNullOrWhiteSpace(RecipientPositionTextBox.Text))
                preview.AppendLine($"Должность получателя: {RecipientPositionTextBox.Text}");
            preview.AppendLine($"ФИО получателя: {RecipientNameTextBox.Text}");
            preview.AppendLine();

            // Тема
            preview.AppendLine(ThemeTextBox.Text);
            preview.AppendLine();

            // Приложения
            preview.AppendLine("Приложения:");
            if (Attachments.Count > 0)
            {
                for (int i = 0; i < Attachments.Count; i++)
                {
                    var att = Attachments[i];
                    string pagesStr = att.Pages > 0 ? $" на {att.Pages} л." : "";
                    preview.AppendLine($"{i + 1}. {att.Title}{pagesStr}");
                }
            }
            else
                preview.AppendLine("(нет)");
            preview.AppendLine();

            // Обращение
            preview.AppendLine($"Уважаемый {RecipientNameTextBox.Text},");
            preview.AppendLine();

            // Текст письма
            preview.AppendLine(BodyTextBox.Text);
            preview.AppendLine();

            // Отправитель и подпись
            preview.AppendLine("С уважением,");
            if (!string.IsNullOrWhiteSpace(SenderPositionTextBox.Text))
                preview.AppendLine(SenderPositionTextBox.Text);
            preview.AppendLine(SenderNameTextBox.Text);
            preview.AppendLine($"Подпись: {SignatureNameTextBox.Text}");

            PreviewTextBlock.Text = preview.ToString();
        }

        // ---- Обработчики кнопок для приложений ----
        private void AddFilesAttachment_Click(object sender, RoutedEventArgs e)
        {
            var openFileDialog = new OpenFileDialog();
            openFileDialog.Multiselect = true;
            openFileDialog.Filter = "Документы (*.txt;*.docx)|*.txt;*.docx|Все файлы (*.*)|*.*";
            openFileDialog.Title = "Выберите файлы приложений";

            if (openFileDialog.ShowDialog() == true)
            {
                foreach (string filePath in openFileDialog.FileNames)
                {
                    try
                    {
                        string title = Path.GetFileNameWithoutExtension(filePath);
                        string content = ExtractTextFromFile(filePath);
                        int pagesEstimate = EstimatePages(content);
                        Attachments.Add(new Attachment { Title = title, Text = content, Pages = pagesEstimate });
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"Ошибка при чтении файла {Path.GetFileName(filePath)}:\n{ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                }
                UpdatePreview();
            }
        }

        private void AddEmptyAttachment_Click(object sender, RoutedEventArgs e)
        {
            Attachments.Add(new Attachment { Title = "Новое приложение", Text = "Введите текст приложения", Pages = 1 });
            UpdatePreview();
        }

        private void RemoveAttachment_Click(object sender, RoutedEventArgs e)
        {
            if (AttachmentsGrid.SelectedItem is Attachment att)
                Attachments.Remove(att);
            UpdatePreview();
        }

        // ---- Вспомогательные методы для работы с файлами ----
        private string ExtractTextFromFile(string filePath)
        {
            string extension = Path.GetExtension(filePath).ToLower();
            if (extension == ".txt")
                return File.ReadAllText(filePath, Encoding.UTF8);
            else if (extension == ".docx")
            {
                using (WordprocessingDocument wordDoc = WordprocessingDocument.Open(filePath, false))
                {
                    var body = wordDoc.MainDocumentPart.Document.Body;
                    if (body == null) return "";
                    var texts = body.Descendants<Text>().Select(t => t.Text);
                    return string.Join(Environment.NewLine, texts);
                }
            }
            else
                throw new NotSupportedException("Неподдерживаемый формат файла");
        }

        private int EstimatePages(string text)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            return Math.Max(1, (int)Math.Ceiling(text.Length / 1800.0));
        }

        // ---- Генерация DOCX ----
        private void GenerateButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(ThemeTextBox.Text))
            {
                MessageBox.Show("Тема письма не заполнена!", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(RecipientNameTextBox.Text) || string.IsNullOrWhiteSpace(SenderNameTextBox.Text))
            {
                MessageBox.Show("Заполните ФИО получателя и отправителя.", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.Filter = "Word документы (*.docx)|*.docx";
            openFileDialog.Title = "Выберите файл-шаблон";

            if (openFileDialog.ShowDialog() == true)
            {
                string templatePath = openFileDialog.FileName;
                string outputDir = Path.GetDirectoryName(templatePath);
                string outputName = $"Письмо_{RecipientNameTextBox.Text.Replace(" ", "_")}.docx";
                string outputPath = Path.Combine(outputDir, outputName);

                try
                {
                    File.Copy(templatePath, outputPath, true);

                    var replacements = new Dictionary<string, string>
                    {
                        {"DATE", DateTextBox.Text},
                        {"RECIPIENT_POSITION", RecipientPositionTextBox.Text},
                        {"RECIPIENT_NAME", RecipientNameTextBox.Text},
                        {"SENDER_POSITION", SenderPositionTextBox.Text},
                        {"SENDER_NAME", SenderNameTextBox.Text},
                        {"THEME", ThemeTextBox.Text},
                        {"LETTER_BODY", BodyTextBox.Text},
                        {"SIGNATURE_NAME", SignatureNameTextBox.Text}
                    };

                    using (WordprocessingDocument wordDoc = WordprocessingDocument.Open(outputPath, true))
                    {
                        ReplacePlaceholdersInDocument(wordDoc.MainDocumentPart.Document, replacements);

                        string appendixListText = GenerateAppendixListText();
                        ReplacePlaceholdersInDocument(wordDoc.MainDocumentPart.Document,
                            new Dictionary<string, string> { { "APPENDICES_LIST", appendixListText } });

                        if (Attachments.Any())
                        {
                            InsertAppendicesPages(wordDoc);
                        }

                        RemovePlaceholderParagraphs(wordDoc.MainDocumentPart.Document, "{APPENDICES_HERE}");
                        wordDoc.MainDocumentPart.Document.Save();
                    }

                    StatusLabel.Content = $"Готово: {outputName}";
                    MessageBox.Show($"Документ сохранён:\n{outputPath}", "Успех", MessageBoxButton.OK, MessageBoxImage.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка: {ex.Message}", "Сбой", MessageBoxButton.OK, MessageBoxImage.Error);
                    StatusLabel.Content = "Ошибка при генерации.";
                }
            }
        }

        private string GenerateAppendixListText()
        {
            if (Attachments.Count == 0) return string.Empty;
            var sb = new StringBuilder();
            sb.AppendLine("Приложение:");
            for (int i = 0; i < Attachments.Count; i++)
            {
                var att = Attachments[i];
                string pagesStr = att.Pages > 0 ? $" на {att.Pages} л." : "";
                sb.AppendLine($"{i + 1}. {att.Title}{pagesStr}");
            }
            return sb.ToString().TrimEnd();
        }

        private void InsertAppendicesPages(WordprocessingDocument wordDoc)
        {
            var body = wordDoc.MainDocumentPart.Document.Body;
            OpenXmlElement insertionPoint = FindPlaceholderParagraph(body, "{APPENDICES_HERE}");
            if (insertionPoint == null)
                insertionPoint = FindSignatureParagraph(body);

            if (insertionPoint == null)
            {
                foreach (var el in BuildAppendicesElements())
                    body.AppendChild(el);
                return;
            }

            var newElements = BuildAppendicesElements();
            if (insertionPoint is Paragraph p && p.InnerText.Contains("{APPENDICES_HERE}"))
            {
                var parent = insertionPoint.Parent;
                int index = 0;
                foreach (var child in parent.ChildElements)
                {
                    if (child == insertionPoint) break;
                    index++;
                }
                insertionPoint.Remove();
                for (int i = 0; i < newElements.Count; i++)
                    parent.InsertAt(newElements[i], index + i);
            }
            else
            {
                for (int i = newElements.Count - 1; i >= 0; i--)
                    insertionPoint.InsertBeforeSelf(newElements[i]);
            }
        }

        private List<OpenXmlElement> BuildAppendicesElements()
        {
            var elements = new List<OpenXmlElement>();
            for (int i = 0; i < Attachments.Count; i++)
            {
                var att = Attachments[i];
                if (i > 0)
                    elements.Add(new Paragraph(new Run(new Break() { Type = BreakValues.Page })));

                string appendixLabel = Attachments.Count == 1 ? "Приложение" : $"Приложение {i + 1}";
                var rightPara = new Paragraph(new ParagraphProperties(new Justification() { Val = JustificationValues.Right }));
                rightPara.AppendChild(new Run(new Text(appendixLabel)));
                elements.Add(rightPara);

                var centerPara = new Paragraph(new ParagraphProperties(new Justification() { Val = JustificationValues.Center }));
                centerPara.AppendChild(new Run(new Text(att.Title)));
                elements.Add(centerPara);

                var textLines = att.Text.Split(new[] { Environment.NewLine }, StringSplitOptions.None);
                foreach (var line in textLines)
                {
                    var p = new Paragraph();
                    p.AppendChild(new Run(new Text(line)));
                    elements.Add(p);
                }
                elements.Add(new Paragraph());
            }
            return elements;
        }

        private OpenXmlElement FindPlaceholderParagraph(Body body, string placeholder)
        {
            return body.Descendants<Paragraph>().FirstOrDefault(p => p.InnerText.Contains(placeholder));
        }

        private OpenXmlElement FindSignatureParagraph(Body body)
        {
            var signaturePara = body.Descendants<Paragraph>()
                .FirstOrDefault(p => p.InnerText.Contains("Подпись") && p.InnerText.Contains("_"));
            if (signaturePara != null) return signaturePara;
            var table = body.Descendants<Table>().LastOrDefault();
            return table;
        }

        private void RemovePlaceholderParagraphs(Document document, string placeholder)
        {
            var paras = document.Body.Descendants<Paragraph>()
                .Where(p => p.InnerText.Contains(placeholder)).ToList();
            foreach (var p in paras)
                p.Remove();
        }

        private void ReplacePlaceholdersInDocument(Document document, Dictionary<string, string> replacements)
        {
            if (document.Body == null) return;
            var regex = new Regex(@"\{([^\}]+)\}");
            var paragraphs = document.Body.Descendants<Paragraph>().ToList();
            foreach (var paragraph in paragraphs)
                ProcessParagraph(paragraph, replacements, regex);
        }

        private void ProcessParagraph(Paragraph paragraph, Dictionary<string, string> replacements, Regex regex)
        {
            string fullText = paragraph.InnerText;
            if (!regex.IsMatch(fullText)) return;

            string newText = fullText;
            foreach (var kvp in replacements)
                newText = newText.Replace("{" + kvp.Key + "}", kvp.Value ?? "");

            if (newText != fullText && paragraph.Descendants<Run>().Any())
            {
                var firstRun = paragraph.Descendants<Run>().First();
                foreach (var run in paragraph.Descendants<Run>().Skip(1))
                    run.RemoveAllChildren<Text>();

                var textElement = firstRun.GetFirstChild<Text>();
                if (textElement != null)
                    textElement.Text = newText;
                else
                    firstRun.AppendChild(new Text(newText));
            }
        }
    }

    public class Attachment : INotifyPropertyChanged
    {
        private string _title;
        private string _text;
        private int _pages;

        public string Title { get => _title; set { _title = value; OnPropertyChanged(nameof(Title)); } }
        public string Text { get => _text; set { _text = value; OnPropertyChanged(nameof(Text)); } }
        public int Pages { get => _pages; set { _pages = value; OnPropertyChanged(nameof(Pages)); } }

        public event PropertyChangedEventHandler PropertyChanged;
        protected void OnPropertyChanged(string name) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(name));
    }
}