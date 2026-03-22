using Avalonia.Controls;
using Avalonia.Interactivity;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace WordLabUI.Views
{
    public partial class MainWindow : Window
    {
        private readonly string folderPath = @"C:\Temp";
        private readonly string firstName = "Илья";
        private readonly string lastName = "Ильичев";
        private readonly string patronymic = "Данилович";
        private readonly string groupId = "220632";
        private readonly string currentDate = DateTime.Now.ToString("dd.MM.yyyy");

        public MainWindow()
        {
            InitializeComponent();
            CreateFirstButton.Click += CreateFirstButton_Click;
            CreateSecondButton.Click += CreateSecondButton_Click;
            CreateBothButton.Click += CreateBothButton_Click;
        }

        private void CreateFirstButton_Click(object? sender, RoutedEventArgs e)
        {
            try
            {
                UpdateStatus("Создание первого документа...");
                ShowProgress(true);

                if (!Directory.Exists(folderPath))
                    Directory.CreateDirectory(folderPath);

                string path1 = Path.Combine(folderPath, "Ильичев.docx");

                using (WordprocessingDocument doc = WordprocessingDocument.Create(path1, WordprocessingDocumentType.Document))
                {
                    MainDocumentPart mainPart = doc.AddMainDocumentPart();
                    mainPart.Document = new Document();
                    Body body = mainPart.Document.AppendChild(new Body());


                    SetDocumentFont(doc, "Arial Black");


                    Paragraph p1 = body.AppendChild(new Paragraph());


                    p1.ParagraphProperties = new ParagraphProperties
                    {
                        Justification = new Justification() { Val = JustificationValues.Center },
                        Indentation = new Indentation() { Left = "400" }
                    };

                    Run r1 = p1.AppendChild(new Run());
                    RunProperties rp1 = new RunProperties();
                    rp1.AppendChild(new Bold());
                    rp1.AppendChild(new FontSize() { Val = "32" });
                    r1.AppendChild(rp1);
                    r1.AppendChild(new Text($"{currentDate}\n{lastName} {firstName} {patronymic}\nГруппа {groupId}"));


                    body.AppendChild(new Paragraph());


                    Paragraph p2 = body.AppendChild(new Paragraph());

                    p2.ParagraphProperties = new ParagraphProperties
                    {
                        Justification = new Justification() { Val = JustificationValues.Both },
                        Indentation = new Indentation() { Right = "600" }
                    };

                    Run r2 = p2.AppendChild(new Run());
                    RunProperties rp2 = new RunProperties();
                    rp2.AppendChild(new Italic());
                    rp2.AppendChild(new FontSize() { Val = "28" });
                    r2.AppendChild(rp2);
                    r2.AppendChild(new Text(
                        "Свойство Bold объекта Range позволяет задать или определить " +
                        "полужирное начертание текста в указанном диапазоне документа. " +
                        "Если значение равно True (1), текст отображается жирным. " +
                        "Если False (0) — обычным. Также может принимать значение wdUndefined."));

                    body.AppendChild(new Paragraph());


                    Paragraph pageBreak = body.AppendChild(new Paragraph());
                    Run breakRun = pageBreak.AppendChild(new Run());
                    breakRun.AppendChild(new Break() { Type = BreakValues.Page });


                    Paragraph p3 = body.AppendChild(new Paragraph());

                    p3.ParagraphProperties = new ParagraphProperties
                    {
                        Justification = new Justification() { Val = JustificationValues.Left },
                        Indentation = new Indentation() { FirstLine = "800" } 
                    };

                    Run r3 = p3.AppendChild(new Run());
                    RunProperties rp3 = new RunProperties();
                    rp3.AppendChild(new FontSize() { Val = "36" });
                    r3.AppendChild(rp3);
                    r3.AppendChild(new Text(
                        "Второй файл – создать таблицу значений заданной по варианту функции в выбранном пользователем диапазоне с заданным шагом. После таблицы вывести рассчитанное значение, указанное в варианте после заданной функции. Вариант - Функция f(x, y, z) = 3x² + 2xy - 8xz + z² Медиана"));

                    body.AppendChild(new Paragraph());

                    Paragraph p4 = body.AppendChild(new Paragraph());

                    p4.ParagraphProperties = new ParagraphProperties
                    {
                        Justification = new Justification() { Val = JustificationValues.Right },
                        SpacingBetweenLines = new SpacingBetweenLines() { After = "240" } // 12pt after
                    };

                    Run r4 = p4.AppendChild(new Run());
                    RunProperties rp4 = new RunProperties();
                    rp4.AppendChild(new Underline() { Val = UnderlineValues.Single });
                    rp4.AppendChild(new FontSize() { Val = "24" }); // 12pt
                    r4.AppendChild(rp4);
                    r4.AppendChild(new Text(
                        $"{BookTitleBox.Text}\n" +
                        $"Автор: {AuthorBox.Text}\n" +
                        $"{QuoteBox.Text}"));

                    mainPart.Document.Save();
                }

                UpdateStatus($"Первый документ создан: {path1}");
            }
            catch (Exception ex)
            {
                UpdateStatus($"Ошибка: {ex.Message}");
            }
            finally
            {
                ShowProgress(false);
            }
        }

        private void CreateSecondButton_Click(object? sender, RoutedEventArgs e)
        {
            try
            {
                UpdateStatus("Создание второго документа...");
                ShowProgress(true);

                if (!Directory.Exists(folderPath))
                    Directory.CreateDirectory(folderPath);

                if (!double.TryParse(StartBox.Text, out double start) ||
                    !double.TryParse(EndBox.Text, out double end) ||
                    !double.TryParse(StepBox.Text, out double step))
                {
                    UpdateStatus("Ошибка: проверьте введенные числа");
                    return;
                }

                string path2 = Path.Combine(folderPath, $"Илья {groupId}.docx");

                List<double> values = new List<double>();
                List<(double x, double y, double z, double f)> rows = new List<(double, double, double, double)>();

                // Вычисления
                for (double i = start; i <= end; i += step)
                {
                    double x = i, y = i, z = i;
                    double f = 3 * x * x + 2 * x * y - 8 * x * z + z * z;
                    values.Add(f);
                    rows.Add((x, y, z, f));
                }

                using (WordprocessingDocument doc = WordprocessingDocument.Create(path2, WordprocessingDocumentType.Document))
                {
                    MainDocumentPart mainPart = doc.AddMainDocumentPart();
                    mainPart.Document = new Document();
                    Body body = mainPart.Document.AppendChild(new Body());

                    Table table = new Table();

                    TableProperties tableProps = new TableProperties();
                    TableBorders borders = new TableBorders
                    {
                        TopBorder = new TopBorder() { Val = BorderValues.Single, Size = 1 },
                        BottomBorder = new BottomBorder() { Val = BorderValues.Single, Size = 1 },
                        LeftBorder = new LeftBorder() { Val = BorderValues.Single, Size = 1 },
                        RightBorder = new RightBorder() { Val = BorderValues.Single, Size = 1 },
                        InsideHorizontalBorder = new InsideHorizontalBorder() { Val = BorderValues.Single, Size = 1 },
                        InsideVerticalBorder = new InsideVerticalBorder() { Val = BorderValues.Single, Size = 1 }
                    };
                    tableProps.AppendChild(borders);
                    table.AppendChild(tableProps);

                    TableRow headerRow = new TableRow();
                    headerRow.AppendChild(CreateCell("X"));
                    headerRow.AppendChild(CreateCell("Y"));
                    headerRow.AppendChild(CreateCell("Z"));
                    headerRow.AppendChild(CreateCell("F(x,y,z)"));
                    table.AppendChild(headerRow);

                    foreach (var row in rows)
                    {
                        TableRow dataRow = new TableRow();
                        dataRow.AppendChild(CreateCell(row.x.ToString("F2")));
                        dataRow.AppendChild(CreateCell(row.y.ToString("F2")));
                        dataRow.AppendChild(CreateCell(row.z.ToString("F2")));
                        dataRow.AppendChild(CreateCell(row.f.ToString("F2")));
                        table.AppendChild(dataRow);
                    }

                    body.AppendChild(table);

                    body.AppendChild(new Paragraph());

                    // Медиана
                    values.Sort();
                    double median;
                    int n = values.Count;
                    if (n % 2 == 0)
                        median = (values[n / 2 - 1] + values[n / 2]) / 2;
                    else
                        median = values[n / 2];

                    Paragraph medianPara = body.AppendChild(new Paragraph());
                    Run medianRun = medianPara.AppendChild(new Run());
                    RunProperties medianProps = new RunProperties();
                    medianProps.AppendChild(new Bold());
                    medianRun.AppendChild(medianProps);
                    medianRun.AppendChild(new Text($"\nМедиана значений функции: {median:F2}"));

                    mainPart.Document.Save();
                }

                UpdateStatus($"Второй документ создан: {path2}");
            }
            catch (Exception ex)
            {
                UpdateStatus($"Ошибка: {ex.Message}");
            }
            finally
            {
                ShowProgress(false);
            }
        }

        private void CreateBothButton_Click(object? sender, RoutedEventArgs e)
        {
            CreateFirstButton_Click(sender, e);
            CreateSecondButton_Click(sender, e);
        }

        private TableCell CreateCell(string text)
        {
            TableCell cell = new TableCell();

            TableCellProperties cellProps = new TableCellProperties();
            cellProps.AppendChild(new TableCellWidth() { Width = "2400" });
            cell.AppendChild(cellProps);

            Paragraph para = new Paragraph();
            Run run = para.AppendChild(new Run());
            run.AppendChild(new Text(text));
            cell.AppendChild(para);

            return cell;
        }

        private void SetDocumentFont(WordprocessingDocument doc, string fontName)
        {
            StyleDefinitionsPart stylePart = doc.MainDocumentPart.StyleDefinitionsPart;
            if (stylePart == null)
            {
                stylePart = doc.MainDocumentPart.AddNewPart<StyleDefinitionsPart>();
                stylePart.Styles = new Styles();
            }

            Style defaultStyle = new Style()
            {
                Type = StyleValues.Paragraph,
                StyleId = "Normal",
                Default = true
            };

            StyleRunProperties defaultRunProps = new StyleRunProperties();
            defaultRunProps.AppendChild(new RunFonts() { Ascii = fontName, HighAnsi = fontName, ComplexScript = fontName });
            defaultRunProps.AppendChild(new FontSize() { Val = "24" }); 
            defaultStyle.AppendChild(defaultRunProps);
            stylePart.Styles.AppendChild(defaultStyle);
            stylePart.Styles.Save();
        }

        private void UpdateStatus(string message)
        {
            StatusText.Text = message;
        }

        private void ShowProgress(bool show)
        {
            ProgressBar.IsVisible = show;
        }
    }
}