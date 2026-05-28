using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using System.Windows;
using System.Windows.Controls;

namespace LetterGenerator
{
    public partial class MainWindow : Window
    {
        private readonly string templatePath = "Шаблон.docx";

        public ObservableCollection<AttachmentItem> Attachments { get; } = new();

        public MainWindow()
        {
            InitializeComponent();

            AttachmentsGrid.ItemsSource = Attachments;
            Attachments.CollectionChanged += Attachments_CollectionChanged;

            Attachments.Add(new AttachmentItem
            {
                Title = "Причина отмены лабораторной",
                Pages = "3",
                Text = "Данное приложение содержит описание причины отмены лабораторной работы."
            });

            UpdatePreview();
        }

        private void AddAttachmentButton_Click(object sender, RoutedEventArgs e)
        {
            Attachments.Add(new AttachmentItem
            {
                Title = "Новое приложение",
                Pages = "1",
                Text = "Введите текст приложения."
            });

            UpdatePreview();
        }

        private void RemoveAttachmentButton_Click(object sender, RoutedEventArgs e)
        {
            if (AttachmentsGrid.SelectedItem is AttachmentItem selectedAttachment)
            {
                Attachments.Remove(selectedAttachment);
                UpdatePreview();
            }
            else
            {
                MessageBox.Show("Выберите приложение для удаления.");
            }
        }

        private void Input_TextChanged(object sender, TextChangedEventArgs e)
        {
            if (PreviewTextBlock != null)
            {
                UpdatePreview();
            }
        }

        private void Attachments_CollectionChanged(object? sender, NotifyCollectionChangedEventArgs e)
        {
            if (e.NewItems != null)
            {
                foreach (AttachmentItem item in e.NewItems)
                {
                    item.PropertyChanged += Attachment_PropertyChanged;
                }
            }

            if (e.OldItems != null)
            {
                foreach (AttachmentItem item in e.OldItems)
                {
                    item.PropertyChanged -= Attachment_PropertyChanged;
                }
            }

            UpdatePreview();
        }

        private void Attachment_PropertyChanged(object? sender, PropertyChangedEventArgs e)
        {
            UpdatePreview();
        }

        private void GenerateButton_Click(object sender, RoutedEventArgs e)
        {
            if (!ValidateInput())
                return;

            if (!File.Exists(templatePath))
            {
                MessageBox.Show("Файл шаблона Шаблон.docx не найден.");
                return;
            }

            SaveFileDialog saveDialog = new SaveFileDialog
            {
                Filter = "Word Document (*.docx)|*.docx",
                FileName = "Сформированное_письмо.docx"
            };

            if (saveDialog.ShowDialog() != true)
                return;

            try
            {
                File.Copy(templatePath, saveDialog.FileName, true);

                Dictionary<string, string> replacements = new Dictionary<string, string>
                {
                    ["{ORG_FULL}"] = OrgFullBox.Text,
                    ["{ORG_SHORT}"] = OrgShortBox.Text,
                    ["{PHONE}"] = PhoneBox.Text,
                    ["{FAX}"] = FaxBox.Text,
                    ["{EMAIL}"] = EmailBox.Text,
                    ["{OKPO}"] = OkpoBox.Text,
                    ["{OGRN}"] = OgrnBox.Text,
                    ["{INN}"] = InnBox.Text,
                    ["{KPP}"] = KppBox.Text,

                    ["{LETTER_DATE}"] = LetterDateBox.Text,
                    ["{OUT_NUMBER}"] = OutNumberBox.Text,
                    ["{IN_NUMBER}"] = InNumberBox.Text,
                    ["{IN_DATE}"] = InDateBox.Text,

                    ["{RECIPIENT_POST}"] = RecipientPostBox.Text,
                    ["{RECIPIENT_ORG}"] = RecipientOrgBox.Text,
                    ["{RECIPIENT_NAME}"] = RecipientNameBox.Text,

                    ["{LETTER_THEME}"] = ThemeBox.Text,
                    ["{GREETING}"] = GreetingBox.Text,

                    ["{SENDER_POST}"] = SenderPostBox.Text,
                    ["{SENDER_NAME}"] = SenderNameBox.Text
                };

                ReplaceSimplePlaceholders(saveDialog.FileName, replacements);
                InsertDynamicContent(saveDialog.FileName, Attachments.ToList());

                MessageBox.Show("Документ успешно сформирован.");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка при создании документа: " + ex.Message);
            }
        }

        private bool ValidateInput()
        {
            if (string.IsNullOrWhiteSpace(OrgFullBox.Text))
            {
                MessageBox.Show("Заполните полное название организации.");
                return false;
            }

            if (string.IsNullOrWhiteSpace(ThemeBox.Text))
            {
                MessageBox.Show("Заполните поле «Тема письма».");
                return false;
            }

            if (string.IsNullOrWhiteSpace(RecipientNameBox.Text))
            {
                MessageBox.Show("Заполните поле «ФИО адресата».");
                return false;
            }

            if (string.IsNullOrWhiteSpace(BodyBox.Text))
            {
                MessageBox.Show("Заполните поле «Текст письма».");
                return false;
            }

            if (string.IsNullOrWhiteSpace(SenderNameBox.Text))
            {
                MessageBox.Show("Заполните поле «ФИО отправителя».");
                return false;
            }

            for (int i = 0; i < Attachments.Count; i++)
            {
                AttachmentItem attachment = Attachments[i];

                if (string.IsNullOrWhiteSpace(attachment.Title))
                {
                    MessageBox.Show($"Заполните заголовок приложения №{i + 1}.");
                    return false;
                }

                if (string.IsNullOrWhiteSpace(attachment.Text))
                {
                    MessageBox.Show($"Заполните текст приложения №{i + 1}.");
                    return false;
                }

                if (!int.TryParse(attachment.Pages, out int pages) || pages <= 0)
                {
                    MessageBox.Show($"Укажите корректное количество листов для приложения №{i + 1}.");
                    return false;
                }
            }

            return true;
        }

        private void ReplaceSimplePlaceholders(string filePath, Dictionary<string, string> replacements)
        {
            using WordprocessingDocument document =
                WordprocessingDocument.Open(filePath, true);

            MainDocumentPart mainPart = document.MainDocumentPart
                ?? throw new InvalidOperationException("Не найдено основное содержимое документа.");

            ReplaceInElement(mainPart.Document.Body!, replacements);

            foreach (HeaderPart headerPart in mainPart.HeaderParts)
            {
                ReplaceInElement(headerPart.Header, replacements);
            }

            foreach (FooterPart footerPart in mainPart.FooterParts)
            {
                ReplaceInElement(footerPart.Footer, replacements);
            }

            mainPart.Document.Save();
        }

        private void ReplaceInElement(OpenXmlElement element, Dictionary<string, string> replacements)
        {
            foreach (Paragraph paragraph in element.Descendants<Paragraph>())
            {
                string paragraphText = string.Concat(
                    paragraph.Descendants<Text>().Select(t => t.Text)
                );

                string newText = paragraphText;

                foreach (var item in replacements)
                {
                    newText = newText.Replace(item.Key, item.Value);
                }

                if (newText != paragraphText)
                {
                    paragraph.RemoveAllChildren<Run>();

                    Run run = new Run();

                    Text text = new Text(newText)
                    {
                        Space = SpaceProcessingModeValues.Preserve
                    };

                    run.Append(text);
                    paragraph.Append(run);
                }
            }
        }

        private void InsertDynamicContent(string filePath, List<AttachmentItem> attachments)
        {
            using WordprocessingDocument document =
                WordprocessingDocument.Open(filePath, true);

            MainDocumentPart mainPart = document.MainDocumentPart
                ?? throw new InvalidOperationException("Не найдено основное содержимое документа.");

            Body body = mainPart.Document.Body
                ?? throw new InvalidOperationException("Не найдено тело документа.");

            InsertParagraphsAtPlaceholder(
                body,
                "{LETTER_BODY}",
                CreateTextParagraphs(BodyBox.Text, JustificationValues.Both)
            );

            InsertParagraphsAtPlaceholder(
                body,
                "{ATTACHMENTS_LIST}",
                CreateAttachmentsListParagraphs(attachments)
            );

            InsertParagraphsAtPlaceholder(
                body,
                "{ATTACHMENTS_BLOCKS}",
                CreateAttachmentBlockParagraphs(attachments)
            );

            mainPart.Document.Save();
        }

        private List<Paragraph> CreateTextParagraphs(string text, JustificationValues justification)
        {
            List<Paragraph> paragraphs = new();

            string[] lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);

            foreach (string line in lines)
            {
                paragraphs.Add(CreateParagraph(line, justification));
            }

            return paragraphs;
        }

        private List<Paragraph> CreateAttachmentsListParagraphs(List<AttachmentItem> attachments)
        {
            List<Paragraph> paragraphs = new();

            if (attachments.Count == 0)
                return paragraphs;

            paragraphs.Add(CreateParagraph("Приложение:", JustificationValues.Left, true));

            for (int i = 0; i < attachments.Count; i++)
            {
                AttachmentItem attachment = attachments[i];

                string pagesText = GetPagesText(attachment);
                paragraphs.Add(CreateParagraph($"{i + 1}. {attachment.Title}{pagesText}", JustificationValues.Left));
            }

            return paragraphs;
        }

        private List<Paragraph> CreateAttachmentBlockParagraphs(List<AttachmentItem> attachments)
        {
            List<Paragraph> paragraphs = new();

            if (attachments.Count == 0)
                return paragraphs;

            for (int i = 0; i < attachments.Count; i++)
            {
                AttachmentItem attachment = attachments[i];

                paragraphs.Add(CreatePageBreakParagraph());

                string attachmentLabel = attachments.Count == 1
                    ? "Приложение"
                    : $"Приложение {i + 1}";

                paragraphs.Add(CreateParagraph(attachmentLabel, JustificationValues.Right, true));
                paragraphs.Add(CreateParagraph(attachment.Title, JustificationValues.Center, true));
                paragraphs.Add(CreateParagraph("", JustificationValues.Left));

                string[] lines = attachment.Text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);

                foreach (string line in lines)
                {
                    paragraphs.Add(CreateParagraph(line, JustificationValues.Both));
                }
            }

            return paragraphs;
        }

        private void InsertParagraphsAtPlaceholder(
            Body body,
            string placeholder,
            List<Paragraph> newParagraphs)
        {
            Paragraph? placeholderParagraph = body
                .Descendants<Paragraph>()
                .FirstOrDefault(p =>
                    string.Concat(p.Descendants<Text>().Select(t => t.Text))
                    .Contains(placeholder));

            if (placeholderParagraph == null)
            {
                MessageBox.Show($"В шаблоне не найден плейсхолдер {placeholder}");
                return;
            }

            foreach (Paragraph paragraph in newParagraphs)
            {
                placeholderParagraph.InsertBeforeSelf(paragraph);
            }

            placeholderParagraph.Remove();
        }
        
        private Paragraph CreateParagraph(
            string text,
            JustificationValues justification,
            bool isBold = false)
        {
            Paragraph paragraph = new Paragraph();

            ParagraphProperties paragraphProperties = new ParagraphProperties
            {
                Justification = new Justification { Val = justification },
                SpacingBetweenLines = new SpacingBetweenLines
                {
                    After = "160"
                }
            };

            paragraph.Append(paragraphProperties);

            Run run = new Run();

            RunProperties runProperties = new RunProperties
            {
                FontSize = new FontSize { Val = "24" }
            };

            if (isBold)
            {
                runProperties.Append(new Bold());
            }

            run.Append(runProperties);

            Text paragraphText = new Text(text)
            {
                Space = SpaceProcessingModeValues.Preserve
            };

            run.Append(paragraphText);
            paragraph.Append(run);

            return paragraph;
        }

        private Paragraph CreatePageBreakParagraph()
        {
            Paragraph paragraph = new Paragraph();
            Run run = new Run();

            Break pageBreak = new Break
            {
                Type = BreakValues.Page
            };

            run.Append(pageBreak);
            paragraph.Append(run);

            return paragraph;
        }

        private string GetPagesText(AttachmentItem attachment)
        {
            if (int.TryParse(attachment.Pages, out int pages) && pages > 0)
            {
                return $" на {pages} л.";
            }

            return "";
        }

        private void UpdatePreview()
        {
            if (PreviewTextBlock == null)
                return;

            StringBuilder preview = new StringBuilder();

            preview.AppendLine(OrgFullBox.Text);
            preview.AppendLine($"({OrgShortBox.Text})");
            preview.AppendLine($"Телефон {PhoneBox.Text}, факс {FaxBox.Text}");
            preview.AppendLine($"E-mail: {EmailBox.Text}");
            preview.AppendLine($"ОКПО {OkpoBox.Text}, ОГРН {OgrnBox.Text}");
            preview.AppendLine($"ИНН {InnBox.Text}, КПП {KppBox.Text}");
            preview.AppendLine();

            preview.AppendLine($"От {LetterDateBox.Text} № {OutNumberBox.Text}");
            preview.AppendLine($"На № {InNumberBox.Text} от {InDateBox.Text}");
            preview.AppendLine();

            preview.AppendLine(RecipientPostBox.Text);
            preview.AppendLine(RecipientOrgBox.Text);
            preview.AppendLine(RecipientNameBox.Text);
            preview.AppendLine();

            preview.AppendLine(ThemeBox.Text);
            preview.AppendLine();

            preview.AppendLine(GreetingBox.Text);
            preview.AppendLine();

            preview.AppendLine(BodyBox.Text);
            preview.AppendLine();

            if (Attachments.Count > 0)
            {
                preview.AppendLine("Приложение:");

                for (int i = 0; i < Attachments.Count; i++)
                {
                    preview.AppendLine($"{i + 1}. {Attachments[i].Title}{GetPagesText(Attachments[i])}");
                }

                preview.AppendLine();
            }

            preview.AppendLine(SenderPostBox.Text);
            preview.AppendLine();
            preview.AppendLine(SenderNameBox.Text);
            preview.AppendLine();
            preview.AppendLine("Подпись_______________");

            if (Attachments.Count > 0)
            {
                preview.AppendLine();
                preview.AppendLine("----- Приложения -----");
                preview.AppendLine();

                for (int i = 0; i < Attachments.Count; i++)
                {
                    string label = Attachments.Count == 1
                        ? "Приложение"
                        : $"Приложение {i + 1}";

                    preview.AppendLine(label);
                    preview.AppendLine(Attachments[i].Title);
                    preview.AppendLine();
                    preview.AppendLine(Attachments[i].Text);
                    preview.AppendLine();
                }
            }

            PreviewTextBlock.Text = preview.ToString();
        }
    }

    public class AttachmentItem : INotifyPropertyChanged
    {
        private string title = "";
        private string pages = "1";
        private string text = "";

        public string Title
        {
            get => title;
            set
            {
                title = value;
                OnPropertyChanged();
            }
        }

        public string Pages
        {
            get => pages;
            set
            {
                pages = value;
                OnPropertyChanged();
            }
        }

        public string Text
        {
            get => text;
            set
            {
                text = value;
                OnPropertyChanged();
            }
        }

        public event PropertyChangedEventHandler? PropertyChanged;

        private void OnPropertyChanged([CallerMemberName] string? propertyName = null)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }
}