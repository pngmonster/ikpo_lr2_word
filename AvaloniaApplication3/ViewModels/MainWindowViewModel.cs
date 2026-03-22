using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Windows.Input;
using Avalonia.Controls;
using Avalonia.Platform.Storage;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using WordLabUI.Models;
using Word = Microsoft.Office.Interop.Word;
using System.IO;
using System.Threading.Tasks;

namespace WordLabUI.ViewModels
{
    public partial class MainWindowViewModel : ObservableObject
    {
        [ObservableProperty]
        private string _firstName = "Илья";

        [ObservableProperty]
        private string _lastName = "Ильичев";

        [ObservableProperty]
        private string _patronymic = "Данилович";

        [ObservableProperty]
        private string _groupId = "220632";

        [ObservableProperty]
        private string _currentDate = DateTime.Now.ToString("dd.MM.yyyy");

        [ObservableProperty]
        private string _bookAuthor = "Сергей Лукьяненко";

        [ObservableProperty]
        private string _bookTitle = "Ночной дозор";

        [ObservableProperty]
        private string _bookQuote = "«Жизнь приятна сама по себе, а не теми благами, до которых удастся дотянуться»";

        [ObservableProperty]
        private string _functionDescription = "3x² + 2xy - 8xz + z²";

        [ObservableProperty]
        private double _startValue = 0;

        [ObservableProperty]
        private double _endValue = 10;

        [ObservableProperty]
        private double _stepValue = 1;

        [ObservableProperty]
        private double _medianValue;

        [ObservableProperty]
        private ObservableCollection<FunctionResult> _results = new();

        [ObservableProperty]
        private string _statusMessage = "Готов к работе";

        [ObservableProperty]
        private bool _isCalculating = false;

        public ICommand CreateFirstDocumentCommand { get; }
        public ICommand CreateSecondDocumentCommand { get; }
        public ICommand CalculateCommand { get; }
        public ICommand SelectFolderCommand { get; }
        public ICommand ClearResultsCommand { get; }

        private string _selectedFolderPath = @"C:\Temp";
        private Window? _mainWindow;

        public MainWindowViewModel()
        {
            CreateFirstDocumentCommand = new RelayCommand(async () => await CreateFirstDocument());
            CreateSecondDocumentCommand = new RelayCommand(async () => await CreateSecondDocument());
            CalculateCommand = new RelayCommand(CalculateFunction);
            SelectFolderCommand = new RelayCommand(async () => await SelectFolder());
            ClearResultsCommand = new RelayCommand(ClearResults);
        }

        public void SetMainWindow(Window mainWindow)
        {
            _mainWindow = mainWindow;
        }

        private async Task SelectFolder()
        {
            try
            {
                if (_mainWindow == null) return;

                var folders = await _mainWindow.StorageProvider.OpenFolderPickerAsync(new FolderPickerOpenOptions
                {
                    Title = "Выберите папку для сохранения",
                    AllowMultiple = false
                });

                if (folders.Count > 0)
                {
                    _selectedFolderPath = folders[0].Path.LocalPath;
                    StatusMessage = $"Папка выбрана: {_selectedFolderPath}";
                    await ShowMessage("Информация", $"Папка выбрана:\n{_selectedFolderPath}");
                }
            }
            catch (Exception ex)
            {
                await ShowMessage("Ошибка", $"Ошибка выбора папки: {ex.Message}");
            }
        }

        private void CalculateFunction()
        {
            try
            {
                IsCalculating = true;
                StatusMessage = "Вычисление функции...";

                Results.Clear();
                List<double> values = new List<double>();

                for (double i = StartValue; i <= EndValue; i += StepValue)
                {
                    double x = i;
                    double y = i;
                    double z = i;

                    double f = 3 * x * x + 2 * x * y - 8 * x * z + z * z;

                    Results.Add(new FunctionResult
                    {
                        X = x,
                        Y = y,
                        Z = z,
                        F = f
                    });

                    values.Add(f);
                }

                // Расчет медианы
                values.Sort();
                int n = values.Count;
                if (n % 2 == 0)
                    MedianValue = (values[n / 2 - 1] + values[n / 2]) / 2;
                else
                    MedianValue = values[n / 2];

                StatusMessage = $"Вычисления завершены. Найдено {Results.Count} значений. Медиана: {MedianValue:F2}";
            }
            catch (Exception ex)
            {
                StatusMessage = $"Ошибка: {ex.Message}";
                _ = ShowMessage("Ошибка вычисления", ex.Message);
            }
            finally
            {
                IsCalculating = false;
            }
        }

        private async Task CreateFirstDocument()
        {
            try
            {
                StatusMessage = "Создание первого документа...";

                if (!Directory.Exists(_selectedFolderPath))
                {
                    Directory.CreateDirectory(_selectedFolderPath);
                }

                string path1 = Path.Combine(_selectedFolderPath, $"{LastName}_{GroupId}_1.docx");

                Word.Application wordApp = new Word.Application();
                wordApp.Visible = false;

                try
                {
                    Word.Document doc1 = wordApp.Documents.Add();

                    // Общий шрифт документа
                    doc1.Content.Font.Name = "Arial Black";

                    // Первый абзац
                    Word.Paragraph p1 = doc1.Paragraphs.Add();
                    p1.Range.Text = $"{CurrentDate}\n{LastName} {FirstName} {Patronymic}\nГруппа {GroupId}";
                    p1.Range.Font.Size = 16;
                    p1.Range.Font.Bold = 1;
                    p1.Format.LeftIndent = 20;
                    p1.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    p1.Range.InsertParagraphAfter();

                    // Второй абзац
                    Word.Paragraph p2 = doc1.Paragraphs.Add();
                    p2.Range.Text =
                        "Свойство Bold объекта Range позволяет задать или определить " +
                        "полужирное начертание текста в указанном диапазоне документа. " +
                        "Если значение равно True (1), текст отображается жирным. " +
                        "Если False (0) — обычным. Также может принимать значение wdUndefined.";
                    p2.Range.Font.Size = 14;
                    p2.Range.Font.Italic = 1;
                    p2.Format.RightIndent = 30;
                    p2.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                    p2.Range.InsertParagraphAfter();

                    // Новая страница
                    doc1.Words.Last.InsertBreak(Word.WdBreakType.wdPageBreak);

                    Word.Paragraph p3 = doc1.Paragraphs.Add();
                    p3.Range.Text = $"Второй файл – создать таблицу значений функции {FunctionDescription}";
                    p3.Range.Font.Size = 18;
                    p3.Format.FirstLineIndent = 40;
                    p3.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                    p3.Range.InsertParagraphAfter();

                    // Книга
                    Word.Paragraph p4 = doc1.Paragraphs.Add();
                    p4.Range.Text =
                        $"{BookTitle}\n" +
                        $"Автор: {BookAuthor}\n" +
                        $"{BookQuote}";
                    p4.Range.Font.Size = 12;
                    p4.Range.Font.Bold = 0;
                    p4.Format.SpaceAfter = 12;
                    p4.Range.Font.Underline = Word.WdUnderline.wdUnderlineSingle;
                    p4.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphRight;
                    p4.Range.InsertParagraphAfter();

                    doc1.SaveAs2(path1, Word.WdSaveFormat.wdFormatXMLDocument);
                    doc1.Close();

                    StatusMessage = $"Первый документ создан: {path1}";
                    await ShowMessage("Успех", $"Документ сохранен:\n{path1}");
                }
                finally
                {
                    wordApp.Quit();
                }
            }
            catch (Exception ex)
            {
                await ShowMessage("Ошибка", $"Ошибка создания документа: {ex.Message}");
            }
        }

        private async Task CreateSecondDocument()
        {
            try
            {
                if (Results.Count == 0)
                {
                    await ShowMessage("Предупреждение", "Сначала выполните расчет функции!");
                    return;
                }

                StatusMessage = "Создание второго документа...";

                if (!Directory.Exists(_selectedFolderPath))
                {
                    Directory.CreateDirectory(_selectedFolderPath);
                }

                string path2 = Path.Combine(_selectedFolderPath, $"{LastName}_{GroupId}_2.docx");

                Word.Application wordApp = new Word.Application();
                wordApp.Visible = false;

                try
                {
                    Word.Document doc2 = wordApp.Documents.Add();

                    // Создание таблицы
                    int rowCount = Results.Count + 1;
                    int colCount = 4;

                    Word.Table table = doc2.Tables.Add(doc2.Range(0, 0), rowCount, colCount);
                    table.Borders.Enable = 1;

                    // Заголовки
                    table.Cell(1, 1).Range.Text = "X";
                    table.Cell(1, 2).Range.Text = "Y";
                    table.Cell(1, 3).Range.Text = "Z";
                    table.Cell(1, 4).Range.Text = "F(x,y,z)";

                    // Заполнение таблицы
                    for (int i = 0; i < Results.Count; i++)
                    {
                        table.Cell(i + 2, 1).Range.Text = Results[i].X.ToString("F2");
                        table.Cell(i + 2, 2).Range.Text = Results[i].Y.ToString("F2");
                        table.Cell(i + 2, 3).Range.Text = Results[i].Z.ToString("F2");
                        table.Cell(i + 2, 4).Range.Text = Results[i].F.ToString("F2");
                    }

                    // Вывод медианы
                    Word.Paragraph medianParagraph = doc2.Paragraphs.Add();
                    medianParagraph.Range.InsertParagraphAfter();
                    medianParagraph.Range.Text = $"\nМедиана значений функции: {MedianValue:F2}";
                    medianParagraph.Range.Font.Bold = 1;

                    doc2.SaveAs2(path2, Word.WdSaveFormat.wdFormatXMLDocument);
                    doc2.Close();

                    StatusMessage = $"Второй документ создан: {path2}";
                    await ShowMessage("Успех", $"Документ сохранен:\n{path2}");
                }
                finally
                {
                    wordApp.Quit();
                }
            }
            catch (Exception ex)
            {
                await ShowMessage("Ошибка", $"Ошибка создания документа: {ex.Message}");
            }
        }

        private void ClearResults()
        {
            Results.Clear();
            MedianValue = 0;
            StatusMessage = "Результаты очищены";
        }

        private async Task ShowMessage(string title, string message)
        {
            if (_mainWindow != null)
            {
                var dialog = new Window
                {
                    Title = title,
                    Width = 400,
                    Height = 200,
                    WindowStartupLocation = WindowStartupLocation.CenterOwner
                };

                var panel = new StackPanel { Margin = new Avalonia.Thickness(20) };

                var textBlock = new TextBlock
                {
                    Text = message,
                    TextWrapping = Avalonia.Media.TextWrapping.Wrap,
                    Margin = new Avalonia.Thickness(0, 0, 0, 20)
                };
                panel.Children.Add(textBlock);

                var button = new Button
                {
                    Content = "OK",
                    HorizontalAlignment = Avalonia.Layout.HorizontalAlignment.Center,
                    Width = 100
                };

                button.Click += (s, e) => dialog.Close();
                panel.Children.Add(button);

                dialog.Content = panel;

                await dialog.ShowDialog(_mainWindow);
            }
        }
    }
}