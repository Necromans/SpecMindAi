using System;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Windows;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Win32;

namespace ParserFormatter
{
    public class NewsItem
    {
        public string Title { get; set; }
        public string Description { get; set; }
        public string Source { get; set; }
        public string Link { get; set; }
        public DateTime Date { get; set; }
    }

    public partial class MainWindow : Window
    {
        private ObservableCollection<NewsItem> NewsList = new();
        private readonly string dataFile = "news.json";

        public MainWindow()
        {
            InitializeComponent();

            NewsDataGrid.ItemsSource = NewsList;
            NewsDataGrid.SelectionMode = System.Windows.Controls.DataGridSelectionMode.Extended; // multi-select

            NewsDatePicker.SelectedDate = DateTime.Today;
            FromDatePicker.SelectedDate = DateTime.Today.AddDays(-7);
            ToDatePicker.SelectedDate = DateTime.Today;

            LoadData();
        }

        private void AddButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(TitleBox.Text) ||
                string.IsNullOrWhiteSpace(DescriptionBox.Text) ||
                string.IsNullOrWhiteSpace(SourceBox.Text) ||
                string.IsNullOrWhiteSpace(LinkBox.Text) ||
                NewsDatePicker.SelectedDate == null)
            {
                MessageBox.Show("Please fill in all fields.");
                return;
            }

            var item = new NewsItem
            {
                Title = TitleBox.Text.Trim(),
                Description = DescriptionBox.Text.Trim(),
                Source = SourceBox.Text.Trim(),
                Link = LinkBox.Text.Trim(),
                Date = NewsDatePicker.SelectedDate.Value.Date
            };

            NewsList.Add(item);
            SaveData();
            ClearFields();
        }

        private void ClearFields()
        {
            TitleBox.Clear();
            DescriptionBox.Clear();
            SourceBox.Clear();
            LinkBox.Clear();
            NewsDatePicker.SelectedDate = DateTime.Today;
        }

        private void DeleteSelected_Click(object sender, RoutedEventArgs e)
        {
            var selectedItems = NewsDataGrid.SelectedItems.Cast<NewsItem>().ToList();

            if (!selectedItems.Any())
            {
                MessageBox.Show("Please select one or more news items to delete.");
                return;
            }

            if (MessageBox.Show($"Delete {selectedItems.Count} news items?", "Confirmation", MessageBoxButton.YesNo) == MessageBoxResult.Yes)
            {
                foreach (var item in selectedItems)
                    NewsList.Remove(item);

                SaveData();
            }
        }

        private void LoadFromWord_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFileDialog { Filter = "Word document (*.docx)|*.docx" };
            if (dialog.ShowDialog() != true) return;

            try
            {
                using var doc = WordprocessingDocument.Open(dialog.FileName, false);
                var paragraphs = doc.MainDocumentPart.Document.Body.Elements<Paragraph>();
                var text = string.Join("\n", paragraphs.Select(p => p.InnerText));

                // Regex for your Russian Word template format with line breaks
                var pattern = @"\d+\.\s*Заголовок:\s*(.+?)\nОписание:\s*(.+?)\nCсылка на статью:\s*(.+?)\nИсточник:\s*(.+?)\nДата:\s*(\d{2}\.\d{2}\.\d{4})";
                var matches = Regex.Matches(text, pattern, RegexOptions.Singleline | RegexOptions.IgnoreCase);

                if (matches.Count == 0)
                {
                    MessageBox.Show("Could not recognize news items. Please check the document format.");
                    return;
                }

                foreach (Match match in matches)
                {
                    NewsList.Add(new NewsItem
                    {
                        Title = match.Groups[1].Value.Trim(),
                        Description = match.Groups[2].Value.Trim(),
                        Link = match.Groups[3].Value.Trim(),
                        Source = match.Groups[4].Value.Trim(),
                        Date = DateTime.ParseExact(match.Groups[5].Value.Trim(), "dd.MM.yyyy", null)
                    });
                }

                SaveData();
                MessageBox.Show($"Imported {matches.Count} news items.");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error reading file: {ex.Message}");
            }
        }

        private void ExportButton_Click(object sender, RoutedEventArgs e)
        {
            var from = FromDatePicker.SelectedDate ?? DateTime.MinValue;
            var to = ToDatePicker.SelectedDate ?? DateTime.MaxValue;
            var filtered = NewsList.Where(n => n.Date >= from && n.Date <= to).ToList();

            // Save Word first
            var wordDialog = new SaveFileDialog { Filter = "Word document (*.docx)|*.docx" };
            if (wordDialog.ShowDialog() == true)
            {
                SaveWordReport(filtered, wordDialog.FileName);
            }

            // Then Excel
            var excelDialog = new SaveFileDialog { Filter = "Excel file (*.xlsx)|*.xlsx" };
            if (excelDialog.ShowDialog() == true)
            {
                SaveExcelReport(filtered, excelDialog.FileName);
            }

            MessageBox.Show("Reports saved successfully.");
        }

        private void ExportAllExcelButton_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new SaveFileDialog { Filter = "Excel file (*.xlsx)|*.xlsx" };
            if (dialog.ShowDialog() == true)
            {
                SaveExcelReport(NewsList.ToList(), dialog.FileName, fullHistory: true);
                MessageBox.Show("Full Excel report saved.");
            }
        }

        private void SaveWordReport(System.Collections.Generic.List<NewsItem> news, string path)
        {
            using var doc = WordprocessingDocument.Create(path, DocumentFormat.OpenXml.WordprocessingDocumentType.Document);
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            var body = mainPart.Document.Body;

            foreach (var item in news.OrderBy(n => n.Date))
            {
                body.Append(new Paragraph(new Run(new RunProperties(new Bold()), new Text(item.Title))));
                body.Append(new Paragraph(new Run(new Text(item.Description))));
                body.Append(new Paragraph(new Run(new Text($"Source: {item.Source}"))));
                body.Append(new Paragraph(new Run(new Text($"Link: {item.Link}"))));
                body.Append(new Paragraph(new Run(new Text($"Date: {item.Date:dd.MM.yyyy}"))));
                body.Append(new Paragraph(new Run(new Text("----------------------------"))));
            }
        }

        private void SaveExcelReport(System.Collections.Generic.List<NewsItem> allNews, string path, bool fullHistory = false)
        {
            using var workbook = new XLWorkbook();

            var sortedNews = allNews.OrderBy(n => n.Date).ToList();
            var groupedByWeek = sortedNews.GroupBy(n => GetWeekStart(n.Date));

            foreach (var group in groupedByWeek)
            {
                var start = group.Key;
                var end = start.AddDays(6);

                // English month name
                var month = start.ToString("MMMM", System.Globalization.CultureInfo.InvariantCulture);
                var sheetName = $"{start:dd}-{end:dd} {month} {start:yyyy}";

                if (sheetName.Length > 31)
                    sheetName = sheetName[..31];

                var ws = workbook.Worksheets.Add(sheetName);

                ws.Cell(1, 1).Value = "Date";
                ws.Cell(1, 2).Value = "Title";
                ws.Cell(1, 3).Value = "Description";
                ws.Cell(1, 4).Value = "Source";
                ws.Cell(1, 5).Value = "Link";

                int row = 2;
                foreach (var item in group.OrderBy(n => n.Date))
                {
                    ws.Cell(row, 1).Value = item.Date.ToString("dd.MM.yyyy");
                    ws.Cell(row, 2).Value = item.Title;
                    ws.Cell(row, 3).Value = item.Description;
                    ws.Cell(row, 4).Value = item.Source;
                    ws.Cell(row, 5).Value = item.Link;
                    row++;
                }

                ws.Columns().AdjustToContents();
            }

            workbook.SaveAs(path);
        }

        private DateTime GetWeekStart(DateTime date)
        {
            int diff = (7 + (int)date.DayOfWeek - (int)DayOfWeek.Monday) % 7;
            return date.AddDays(-diff).Date;
        }

        private void LoadData()
        {
            if (!File.Exists(dataFile)) return;

            try
            {
                var json = File.ReadAllText(dataFile);
                var loaded = JsonSerializer.Deserialize<ObservableCollection<NewsItem>>(json);
                if (loaded != null)
                {
                    NewsList = loaded;
                    NewsDataGrid.ItemsSource = NewsList;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading data: {ex.Message}");
            }
        }

        private void SaveData()
        {
            try
            {
                var json = JsonSerializer.Serialize(NewsList);
                File.WriteAllText(dataFile, json);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error saving data: {ex.Message}");
            }
        }
    }
}
