using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using System.Windows.Xps;

namespace TextEd.Views
{
    public partial class MainWindow : Window
    {
        private TextRange? _lastFoundRange;
        private bool _isDocumentModified = false;

        public MainWindow()

        {
            InitializeComponent();
            Loaded += MainWindow_Loaded;

            Editor.TextChanged += Editor_TextChanged;

            Editor.SelectionChanged += Editor_SelectionChanged;

            PreviewKeyDown += MainWindow_PreviewKeyDown;

        }

        private void DarkTheme_Checked(object sender, RoutedEventArgs e)
        {
            System.Windows.Application.Current.Resources["WindowBackground"] =
                new SolidColorBrush(System.Windows.Media.Color.FromRgb(30, 30, 30));

            System.Windows.Application.Current.Resources["RibbonBackground"] =
                new SolidColorBrush(System.Windows.Media.Color.FromRgb(37, 37, 38));

            System.Windows.Application.Current.Resources["ControlBackground"] =
                new SolidColorBrush(System.Windows.Media.Color.FromRgb(45, 45, 48));

            System.Windows.Application.Current.Resources["ControlForeground"] =
                System.Windows.Media.Brushes.White;

            System.Windows.Application.Current.Resources["NavigationBackground"] =
                new SolidColorBrush(System.Windows.Media.Color.FromRgb(37, 37, 38));

            System.Windows.Application.Current.Resources["BorderBrushColor"] =
                new SolidColorBrush(System.Windows.Media.Color.FromRgb(70, 70, 70));
        }

        private void DarkTheme_Unchecked(object sender, RoutedEventArgs e)
        {
            System.Windows.Application.Current.Resources["WindowBackground"] =
                new SolidColorBrush(System.Windows.Media.Color.FromRgb(240, 240, 240));

            System.Windows.Application.Current.Resources["RibbonBackground"] =
                System.Windows.Media.Brushes.White;

            System.Windows.Application.Current.Resources["ControlBackground"] =
                System.Windows.Media.Brushes.White;

            System.Windows.Application.Current.Resources["ControlForeground"] =
                System.Windows.Media.Brushes.Black;

            System.Windows.Application.Current.Resources["NavigationBackground"] =
                System.Windows.Media.Brushes.White;

            System.Windows.Application.Current.Resources["BorderBrushColor"] =
                new SolidColorBrush(System.Windows.Media.Color.FromRgb(208, 208, 208));
        }

        private void MainWindow_PreviewKeyDown(object sender,System.Windows.Input.KeyEventArgs e)
        {
            if (Keyboard.Modifiers == ModifierKeys.Control)
            {
                switch (e.Key)
                {
                    case Key.F:

                        SearchPopup.IsOpen = true;
                        SearchTextBox.Focus();

                        e.Handled = true;

                        break;

                    case Key.H:

                        SearchPopup.IsOpen = true;
                        ReplaceTextBox.Focus();

                        e.Handled = true;

                        break;
                }
            }
        }
        private void MainWindow_Loaded(object sender, RoutedEventArgs e)
        {
            LoadFonts();
            LoadFontSizes();
            UpdateStatistics();
        }

        private void Editor_SelectionChanged(object sender,RoutedEventArgs e)
        {
            object fontFamily =
                Editor.Selection.GetPropertyValue(
                    TextElement.FontFamilyProperty);

            if (fontFamily != DependencyProperty.UnsetValue)
            {
                FontFamilyBox.SelectedItem =
                    fontFamily.ToString();
            }

            object fontSize =
                Editor.Selection.GetPropertyValue(
                    TextElement.FontSizeProperty);

            if (fontSize != DependencyProperty.UnsetValue)
            {
                FontSizeBox.Text =
                    fontSize.ToString();
            }
        }
        #region FILE MENU

        private void FileButton_Checked(object sender,RoutedEventArgs e)
        {
            FilePopup.IsOpen = true;
        }
        private void FileButton_Unchecked(object sender, RoutedEventArgs e)
        {
            FilePopup.IsOpen = false;
        }

        private void FilePopup_Closed(object sender, EventArgs e)
        {
            FileButton.IsChecked = false;
        }
        private void NewDocument_Click(object sender,
RoutedEventArgs e)
        {
            Editor.Document = new FlowDocument();

            UpdateStatistics();

            FilePopup.IsOpen = false;
        }

        private void OpenDocument_Click(object sender,RoutedEventArgs e)
        {
            Microsoft.Win32.OpenFileDialog dlg = new();

            dlg.Filter = "Word documents (*.docx)|*.docx";

            if (dlg.ShowDialog() != true)
                return;

            FlowDocument document = new();

            using (WordprocessingDocument wordDoc =
                   WordprocessingDocument.Open(
                       dlg.FileName,
                       false))
            {
                var mainPart = wordDoc.MainDocumentPart;

                if (mainPart == null)
                {
                    System.Windows.MessageBox.Show("не знайдено");
                    return;
                }

                if (mainPart.Document == null)
                {
                    System.Windows.MessageBox.Show("не знайдено");
                    return;
                }

                var body = mainPart.Document.Body;

                if (body == null)
                {
                    System.Windows.MessageBox.Show("не знайдено");
                    return;
                }
                System.Windows.Documents.List? currentList = null;

                    foreach (var element in body.Elements())
                    {
                        if (element is
                            DocumentFormat.OpenXml.Wordprocessing.Paragraph wordParagraph)
                        {
                            Paragraph wpfParagraph = new();

                            bool isListItem =
                                wordParagraph.ParagraphProperties?
                                             .NumberingProperties != null;

                            foreach (var wordRun in
                                     wordParagraph.Descendants<
                                     DocumentFormat.OpenXml.Wordprocessing.Run>())
                            {
                                System.Windows.Documents.Run wpfRun =
                                    ConvertRunToWpf(wordRun);

                                if (!string.IsNullOrEmpty(wpfRun.Text))
                                {
                                    wpfParagraph.Inlines.Add(wpfRun);
                                }

                                foreach (var blip in
                                         wordRun.Descendants<
                                         DocumentFormat.OpenXml.Drawing.Blip>())
                                {
                                    var image =
                                        LoadImage(blip, wordDoc);

                                    if (image is not null)
                                    {
                                        InlineUIContainer container =
                                            new InlineUIContainer
                                            {
                                                Child = image
                                            };

                                        wpfParagraph.Inlines.Add(container);
                                    }
                                }
                            }

                            if (isListItem)
                            {
                            if (currentList == null)
                            {
                                currentList =
                                    new System.Windows.Documents.List();

                                var numberingProperties =
                                    wordParagraph.ParagraphProperties?.NumberingProperties;

                                if (numberingProperties?.NumberingId?.Val != null)
                                {
                                    int numId =
                                        (int)numberingProperties.NumberingId.Val.Value;

                                    currentList.MarkerStyle =
                                        numId == 1
                                            ? TextMarkerStyle.Disc
                                            : TextMarkerStyle.Decimal;
                                }

                                document.Blocks.Add(currentList);
                            }

                            currentList.ListItems.Add(
                                    new ListItem(wpfParagraph));
                            }
                            else
                            {
                                currentList = null;

                                document.Blocks.Add(wpfParagraph);
                            }
                        }
                        else if (element is
                                 DocumentFormat.OpenXml.Wordprocessing.Table table)
                        {
                            currentList = null;

                            document.Blocks.Add(
                                ConvertTableToWpf(table));
                        }
                    }

                }

            Editor.Document = document;
        }

        private System.Windows.Controls.Image? LoadImage(DocumentFormat.OpenXml.Drawing.Blip blip,
            WordprocessingDocument document)
        {
            if (blip.Embed?.Value == null)
                return null;

            var imagePart =
                (ImagePart)document.MainDocumentPart!
                                   .GetPartById(blip.Embed.Value);

            using Stream stream =
                imagePart.GetStream();

            BitmapImage bitmap = new();

            bitmap.BeginInit();
            bitmap.CacheOption =
                BitmapCacheOption.OnLoad;
            bitmap.StreamSource =
                stream;
            bitmap.EndInit();
            return new System.Windows.Controls.Image
            {
                Source = bitmap,
                Width = 300,
                Stretch = Stretch.Uniform
            };
        }

        public class ImageInfo
        {
            public double Width { get; set; }

            public double Height { get; set; }

            public TextAlignment Alignment { get; set; }
        }
        


        private System.Windows.Documents.Table ConvertTableToWpf(
    DocumentFormat.OpenXml.Wordprocessing.Table wordTable)
        {
            System.Windows.Documents.Table wpfTable =
                new System.Windows.Documents.Table();

            wpfTable.CellSpacing = 0;

            TableRowGroup rowGroup =
                new TableRowGroup();

            wpfTable.RowGroups.Add(rowGroup);

            foreach (var wordRow in
                     wordTable.Elements<DocumentFormat.OpenXml.Wordprocessing.TableRow>())
            {
                TableRow wpfRow =
                    new TableRow();

                rowGroup.Rows.Add(wpfRow);

                foreach (var wordCell in
                         wordRow.Elements<DocumentFormat.OpenXml.Wordprocessing.TableCell>())
                {
                    TableCell wpfCell =
                        new TableCell();
                    var cellProps =
                    wordCell.TableCellProperties;

                    if (cellProps?.GridSpan?.Val != null)
                    {
                        wpfCell.ColumnSpan =
                            (int)cellProps.GridSpan.Val.Value;
                    }
                    if (cellProps?.VerticalMerge != null)
                    {
                        wpfCell.RowSpan = 2;
                    }
                    wpfCell.BorderBrush =
                        System.Windows.Media.Brushes.Gray;

                    wpfCell.BorderThickness =
                        new Thickness(1);

                    wpfCell.Padding =
                        new Thickness(4);

                    foreach (var wordParagraph in
                             wordCell.Elements<DocumentFormat.OpenXml.Wordprocessing.Paragraph>())
                    {
                        Paragraph wpfParagraph =
                            new Paragraph();

                        foreach (var wordRun in
                                 wordParagraph.Elements<DocumentFormat.OpenXml.Wordprocessing.Run>())
                        {
                            wpfParagraph.Inlines.Add(
                                ConvertRunToWpf(wordRun));
                        }

                        wpfCell.Blocks.Add(
                            wpfParagraph);
                    }

                    wpfRow.Cells.Add(wpfCell);
                }
            }

            return wpfTable;
        }

        private void SaveDocument_Click(object sender,RoutedEventArgs e)
        {
            Microsoft.Win32.SaveFileDialog dlg = new Microsoft.Win32.SaveFileDialog();

            dlg.Filter =
                "Word Document (*.docx)|*.docx";

            if (dlg.ShowDialog() != true)
                return;

            using WordprocessingDocument wordDoc =
                WordprocessingDocument.Create(
                    dlg.FileName,
                    DocumentFormat.OpenXml.WordprocessingDocumentType.Document);

            MainDocumentPart mainPart =
                wordDoc.AddMainDocumentPart();

            var numberingPart =mainPart.AddNewPart<NumberingDefinitionsPart>();

            numberingPart.Numbering =
                numberingPart.Numbering =
    new DocumentFormat.OpenXml.Wordprocessing.Numbering(

        // Маркований список
        new DocumentFormat.OpenXml.Wordprocessing.AbstractNum(
            new DocumentFormat.OpenXml.Wordprocessing.Level(
                new DocumentFormat.OpenXml.Wordprocessing.NumberingFormat
                {
                    Val = DocumentFormat.OpenXml.Wordprocessing.NumberFormatValues.Bullet
                },
                new DocumentFormat.OpenXml.Wordprocessing.LevelText
                {
                    Val = "•"
                })
            {
                LevelIndex = 0
            })
        {
            AbstractNumberId = 0
        },

        // Нумерований список
        new DocumentFormat.OpenXml.Wordprocessing.AbstractNum(
            new DocumentFormat.OpenXml.Wordprocessing.Level(
                new DocumentFormat.OpenXml.Wordprocessing.NumberingFormat
                {
                    Val = DocumentFormat.OpenXml.Wordprocessing.NumberFormatValues.Decimal
                },
                new DocumentFormat.OpenXml.Wordprocessing.LevelText
                {
                    Val = "%1."
                })
            {
                LevelIndex = 0
            })
        {
            AbstractNumberId = 1
        },

        new DocumentFormat.OpenXml.Wordprocessing.NumberingInstance(
            new DocumentFormat.OpenXml.Wordprocessing.AbstractNumId
            {
                Val = 0
            })
        {
            NumberID = 1
        },

        new DocumentFormat.OpenXml.Wordprocessing.NumberingInstance(
            new DocumentFormat.OpenXml.Wordprocessing.AbstractNumId
            {
                Val = 1
            })
        {
            NumberID = 2
        });

            mainPart.Document =
                new DocumentFormat.OpenXml.Wordprocessing.Document();

            DocumentFormat.OpenXml.Wordprocessing.Body body = new DocumentFormat.OpenXml.Wordprocessing.Body();

            foreach (Block block in Editor.Document.Blocks)
            {
                if (block is Paragraph listParagraph)
                {
                    body.Append(
                        ConvertParagraph(listParagraph));
                }

                else if (block is List list)
                {
                    foreach (ListItem item in list.ListItems)
                    {
                        foreach (Block innerBlock in item.Blocks)
                        {
                            if (innerBlock is Paragraph paragraph)
                            {
                                body.Append(
                                    ConvertParagraph(paragraph));
                            }
                        }
                    }
                }
            }

            mainPart.Document.Append(body);

            mainPart.Document.Save();
            _isDocumentModified = false;

            Title = "Документ";
        }

        private static DocumentFormat.OpenXml.Wordprocessing.Paragraph ConvertParagraph(
    System.Windows.Documents.Paragraph wpfParagraph)
        {
            var paragraph =
                new DocumentFormat.OpenXml.Wordprocessing.Paragraph();

            var pPr =
                new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties();

            // Списки
            if (wpfParagraph.Parent is ListItem item)
            {
                int numberingId = 1;

                if (item.Parent is System.Windows.Documents.List list)
                {
                    if (list.MarkerStyle == TextMarkerStyle.Decimal)
                    {
                        numberingId = 2;
                    }
                }

                pPr.Append(
                    new DocumentFormat.OpenXml.Wordprocessing.NumberingProperties(
                        new DocumentFormat.OpenXml.Wordprocessing.NumberingLevelReference()
                        {
                            Val = 0
                        },
                        new DocumentFormat.OpenXml.Wordprocessing.NumberingId()
                        {
                            Val = numberingId
                        }));
            }

            // Вирівнювання
            switch (wpfParagraph.TextAlignment)
            {
                case System.Windows.TextAlignment.Center:

                    pPr.Append(
                        new DocumentFormat.OpenXml.Wordprocessing.Justification()
                        {
                            Val =
                                DocumentFormat.OpenXml.Wordprocessing.JustificationValues.Center
                        });

                    break;

                case System.Windows.TextAlignment.Right:

                    pPr.Append(
                        new DocumentFormat.OpenXml.Wordprocessing.Justification()
                        {
                            Val =
                                DocumentFormat.OpenXml.Wordprocessing.JustificationValues.Right
                        });

                    break;

                case System.Windows.TextAlignment.Justify:

                    pPr.Append(
                        new DocumentFormat.OpenXml.Wordprocessing.Justification()
                        {
                            Val =
                                DocumentFormat.OpenXml.Wordprocessing.JustificationValues.Both
                        });

                    break;
            }

            paragraph.Append(pPr);

            foreach (Inline inline in wpfParagraph.Inlines)
            {
                if (inline is System.Windows.Documents.Run run)
                {
                    paragraph.Append(
                        ConvertRun(run));
                }
            }

            return paragraph;
        }

        private System.Windows.Documents.Run ConvertRunToWpf(DocumentFormat.OpenXml.Wordprocessing.Run wordRun)
        {
            System.Windows.Documents.Run run = new System.Windows.Documents.Run();

            run.Text = wordRun.InnerText;

            var props = wordRun.RunProperties;

            if (props == null)
                return run;

            if (props.Bold != null)
                run.FontWeight = System.Windows.FontWeights.Bold;

            if (props.Italic != null)
                run.FontStyle = System.Windows.FontStyles.Italic;

            if (props.Underline != null)
                run.TextDecorations = System.Windows.TextDecorations.Underline;
            string? fontName = null;

            if (props.RunFonts != null)
            {
                fontName =
                    props.RunFonts.Ascii ??
                    props.RunFonts.HighAnsi ??
                    props.RunFonts.EastAsia ??
                    props.RunFonts.ComplexScript;
            }

            if (!string.IsNullOrWhiteSpace(fontName))
            {
                try
                {
                    run.FontFamily =
                        new System.Windows.Media.FontFamily(fontName);
                }
                catch
                {
                    run.FontFamily =
                        new System.Windows.Media.FontFamily("Times New Roman");
                }
            }
            if (props.FontSize?.Val != null)
            {
                if (double.TryParse(
                    props.FontSize.Val,
                    out double fontSize))
                {
                    run.FontSize = fontSize / 2;
                }
            }

            if (props.Color?.Val != null)
            {
                string hex = props.Color.Val;

                if (hex.Length == 6)
                {
                    byte r =
                        Convert.ToByte(
                            hex.Substring(0, 2), 16);

                    byte g =
                        Convert.ToByte(
                            hex.Substring(2, 2), 16);

                    byte b =
                        Convert.ToByte(
                            hex.Substring(4, 2), 16);

                    run.Foreground =
                        new SolidColorBrush(
                            System.Windows.Media.Color.FromRgb(
                                r,
                                g,
                                b));
                }
            }

            if (props.Strike != null)
            {
                run.TextDecorations =
                    TextDecorations.Strikethrough;
            }

            return run;
        }

        private void Exit_Click(object sender, RoutedEventArgs e)
        {
            var result =
                System.Windows.MessageBox.Show(
                    "Закрити програму?",
                    "TextEd",
                    MessageBoxButton.YesNo,
                    MessageBoxImage.Question);

            if (result == MessageBoxResult.Yes)
                Close();
        }

        private static DocumentFormat.OpenXml.Wordprocessing.Run ConvertRun(
    System.Windows.Documents.Run wpfRun)
        {
            DocumentFormat.OpenXml.Wordprocessing.Run run =
                new();

            DocumentFormat.OpenXml.Wordprocessing.RunProperties props =
                new DocumentFormat.OpenXml.Wordprocessing.RunProperties();

            FontWeight weight =
                (FontWeight)
                wpfRun.GetValue(
                    TextElement.FontWeightProperty);

            if (weight == FontWeights.Bold)
            {
                props.Append(new DocumentFormat.OpenXml.Wordprocessing.Bold());
            }

            System.Windows.FontStyle style =
                            (System.Windows.FontStyle)
                wpfRun.GetValue(
                    TextElement.FontStyleProperty);

            if (style == System.Windows.FontStyles.Italic)
            {
                props.Append(new DocumentFormat.OpenXml.Wordprocessing.Italic());
            }

            TextDecorationCollection decorations =
                wpfRun.TextDecorations;

            if (decorations != null &&
                decorations.Contains(
                    TextDecorations.Underline[0]))
            {
                props.Append(
                    new DocumentFormat.OpenXml.Wordprocessing.Underline()
                    {
                        Val =
                            DocumentFormat.OpenXml.Wordprocessing.UnderlineValues.Single
                    });
            }

            if (decorations != null &&
    decorations.Contains(
        TextDecorations.Strikethrough[0]))
            {
                props.Append(
                    new DocumentFormat.OpenXml.Wordprocessing.Strike());
            }

            System.Windows.Media.FontFamily family =
                (System.Windows.Media.FontFamily)
                wpfRun.GetValue(
                    TextElement.FontFamilyProperty);

            props.Append(
                new DocumentFormat.OpenXml.Wordprocessing.RunFonts()
                {
                    Ascii = family.Source,
                    HighAnsi = family.Source,
                    EastAsia = family.Source,
                    ComplexScript = family.Source
                });

            double size =
                (double)
                wpfRun.GetValue(
                    TextElement.FontSizeProperty);

            props.Append(
                new DocumentFormat.OpenXml.Wordprocessing.FontSize()
                {
                    Val =
                        ((int)(size * 2))
                        .ToString()
                });
            if (wpfRun.Foreground is SolidColorBrush brush)
            {
                string hex =
                    brush.Color.R.ToString("X2") +
                    brush.Color.G.ToString("X2") +
                    brush.Color.B.ToString("X2");

                props.Append(
                    new DocumentFormat.OpenXml.Wordprocessing.Color
                    {
                        Val = hex
                    });
            }
            run.Append(props);

            run.Append(
                new DocumentFormat.OpenXml.Wordprocessing.Text(wpfRun.Text)
                {
                    Space =
                        SpaceProcessingModeValues.Preserve
                });



            return run;
        }
        private void SaveAsDocument_Click(object sender,RoutedEventArgs e)
        {
            SaveDocument_Click(sender, e);
        }
        #endregion

        #region PAGE LAYOUT

        private void MarginsButton_Click(object sender, RoutedEventArgs e)
        {
            MarginsPopup.IsOpen = true;
        }

        private void SetPageMargins(double margin)
        {
            DocumentPage.Padding =
                new Thickness(margin);
        }

        private void NormalMargins_Click(object sender,RoutedEventArgs e)
        {
            SetPageMargins(96);
        }

        private void NarrowMargins_Click(object sender,RoutedEventArgs e)
        {
            SetPageMargins(48);
        }

        private void WideMargins_Click(object sender,RoutedEventArgs e)
        {
            SetPageMargins(144);
        }

        private void OrientationButton_Click(object sender, RoutedEventArgs e)
        {
            OrientationPopup.IsOpen = true;
        }

        private void Portrait_Click(object sender,RoutedEventArgs e)
        {
            DocumentPage.Width = 793;
            DocumentPage.MinHeight = 1122;
        }

        private void Landscape_Click(object sender,RoutedEventArgs e)
        {
            DocumentPage.Width = 1122;
            DocumentPage.MinHeight = 793;
        }

        private void PaperSizeButton_Click(object sender, RoutedEventArgs e)
        {
            PaperSizePopup.IsOpen = true;
        }

        private void A3_Click(object sender,RoutedEventArgs e)
        {
            DocumentPage.Width = 1122;
            DocumentPage.MinHeight = 1587;
            PaperSizePopup.IsOpen = false;
        }

        private void A4_Click(object sender,RoutedEventArgs e)
        {
            DocumentPage.Width = 793;
            DocumentPage.MinHeight = 1122;
            PaperSizePopup.IsOpen = false;
        }

        private void A5_Click(object sender,RoutedEventArgs e)
        {
            DocumentPage.Width = 559;
            DocumentPage.MinHeight = 793;
            PaperSizePopup.IsOpen = false;
        }

        #endregion
        private void UndoButton_Click(object sender,RoutedEventArgs e)
        {
            if (Editor.CanUndo)
            {
                Editor.Undo() ;
            }
        }

        private void RedoButton_Click(object sender,RoutedEventArgs e)
        {
            if (Editor.CanRedo)
            {
                Editor.Redo();
            }
        }

        #region FONTS

        private void LoadFonts()
        {
            FontFamilyBox.ItemsSource =
                System.Windows.Media.Fonts.SystemFontFamilies
                    .OrderBy(f => f.Source)
                    .Select(f => f.Source);

            FontFamilyBox.SelectedItem = "Times New Roman";

            FontFamilyBox.SelectionChanged +=
                FontFamilyBox_SelectionChanged;
        }

        private void LoadFontSizes()
        {
            int[] sizes =
            {
                2,4,6,8,9,10,11,12,14,16,18,20,
                22,24,26,28,30,32,34,36,
                38,40,42,44,46,48,50,52,
                54,56,58,60,62,64,66,68,
                70,72,74,76,78,80,82,84,
                86,88,90,92,94,96,98,100
            };

            FontSizeBox.ItemsSource = sizes;

            FontSizeBox.SelectedItem = 14;

            FontSizeBox.SelectionChanged +=
                FontSizeBox_SelectionChanged;
        }

        private void FontFamilyBox_SelectionChanged(
            object sender,
            SelectionChangedEventArgs e)
        {
            if (FontFamilyBox.SelectedItem == null)
                return;

            var font =
                new System.Windows.Media.FontFamily(
                    FontFamilyBox.SelectedItem.ToString());

            Editor.Selection.ApplyPropertyValue(
                TextElement.FontFamilyProperty,
                font);

            Editor.FontFamily = font;
        }

        private void FontSizeBox_SelectionChanged(object sender,SelectionChangedEventArgs e)
        {
            if (FontSizeBox.SelectedItem == null)
                return;

            double size =
                Convert.ToDouble(
                    FontSizeBox.SelectedItem);

            Editor.Selection.ApplyPropertyValue(
                TextElement.FontSizeProperty,
                size);

            Editor.FontSize = size;
        }
        #endregion

        #region STATISTICS

        private void Editor_TextChanged(object sender,TextChangedEventArgs e)
        {
            _isDocumentModified = true; 
            UpdateStatistics();
            UpdateNavigation();
            if (!Title.EndsWith("*"))
            {
                Title += " *";
            }
        }

        private void UpdateNavigation()
        {
            NavigationTree.Items.Clear();

            foreach (Block block in Editor.Document.Blocks)
            {
                if (block is Paragraph paragraph)
                {
                    TextRange range = new TextRange(
                        paragraph.ContentStart,
                        paragraph.ContentEnd);

                    string text = range.Text.Trim();

                    if (string.IsNullOrWhiteSpace(text))
                        continue;

                    double size = 14;

                    object value =
                        paragraph.GetValue(
                            TextElement.FontSizeProperty);

                    if (value is double fontSize)
                        size = fontSize;

                    if (size >= 18)
                    {
                        TreeViewItem item = new TreeViewItem
                        {
                            Header = text,
                            Tag = paragraph
                        };

                        item.Selected += NavigationItem_Selected;

                        NavigationTree.Items.Add(item);
                    }
                }
            }
        }

        private void NavigationItem_Selected(object sender,RoutedEventArgs e)
        {
            if (sender is TreeViewItem item &&
                item.Tag is Paragraph paragraph)
            {
                Editor.Selection.Select(
                    paragraph.ContentStart,
                    paragraph.ContentStart);

                Editor.Focus();
            }
        }

        private void HeadingButton_Click(object sender,RoutedEventArgs e)
        {
            Editor.Selection.ApplyPropertyValue(
                TextElement.FontSizeProperty,
                20.0);

            Editor.Selection.ApplyPropertyValue(
                TextElement.FontWeightProperty,
                FontWeights.Bold);
        }

        private void UpdateStatistics()
        {
            TextRange range =
                new TextRange(
                    Editor.Document.ContentStart,
                    Editor.Document.ContentEnd);

            string text = range.Text
                .Replace("\r", "")
                .Replace("\n", "");

            int words =
                Regex.Matches(
                    text,
                    @"\b[\w']+\b")
                .Count;

            int characters = text.Length;

            WordCountText.Text =
                $"Слів: {words}";

            CharacterCountText.Text =
                $"Символів: {characters}";

            double pageHeight = DocumentPage.MinHeight - 192;

            int pages = Math.Max(
                1,
                (int)Math.Ceiling(
                    Editor.ExtentHeight / pageHeight));

            PageCountText.Text =
                $"Сторінок: {pages}";

        }
        #endregion
        private void BoldButton_Click(object sender, RoutedEventArgs e)
        {
            EditingCommands.ToggleBold.Execute(null, Editor);
        }

        private void ItalicButton_Click(object sender, RoutedEventArgs e)
        {
            EditingCommands.ToggleItalic.Execute(null, Editor);
        }

        private void UnderlineButton_Click(object sender,RoutedEventArgs e)
        {
            object value =
                Editor.Selection.GetPropertyValue(
                    Inline.TextDecorationsProperty);

            TextDecorationCollection decorations =
                new TextDecorationCollection();

            if (value is TextDecorationCollection existing)
            {
                decorations = existing.Clone();
            }

            bool hasUnderline =
                decorations.Any(d =>
                    d.Location ==
                    TextDecorationLocation.Underline);

            if (hasUnderline)
            {
                for (int i = decorations.Count - 1; i >= 0; i--)
                {
                    if (decorations[i].Location ==
                        TextDecorationLocation.Underline)
                    {
                        decorations.RemoveAt(i);
                    }
                }
            }
            else
            {
                decorations.Add(
                    TextDecorations.Underline[0]);
            }

            Editor.Selection.ApplyPropertyValue(
                Inline.TextDecorationsProperty,
                decorations);
        }

        private void StrikethroughButton_Click(object sender,RoutedEventArgs e)
        {
            object value =
                Editor.Selection.GetPropertyValue(
                    Inline.TextDecorationsProperty);

            TextDecorationCollection decorations =
                new TextDecorationCollection();

            if (value is TextDecorationCollection existing)
            {
                decorations = existing.Clone();
            }

            bool hasStrike =
                decorations.Any(d =>
                    d.Location ==
                    TextDecorationLocation.Strikethrough);

            if (hasStrike)
            {
                for (int i = decorations.Count - 1; i >= 0; i--)
                {
                    if (decorations[i].Location ==
                        TextDecorationLocation.Strikethrough)
                    {
                        decorations.RemoveAt(i);
                    }
                }
            }
            else
            {
                decorations.Add(
                    TextDecorations.Strikethrough[0]);
            }

            Editor.Selection.ApplyPropertyValue(
                Inline.TextDecorationsProperty,
                decorations);
        }

        private void TextColorButton_Click(object sender,RoutedEventArgs e)
        {
            ColorPopup.IsOpen = true;
        }

        private void ColorSelect_Click(object sender,RoutedEventArgs e)
        {
            if (sender is System.Windows.Controls.Button button)
            {
                Editor.Selection.ApplyPropertyValue(
                    TextElement.ForegroundProperty,
                    button.Background);

                ColorPopup.IsOpen = false;
            }
        }

        private void AutoColor_Click(object sender,RoutedEventArgs e)
        {
            Editor.Selection.ApplyPropertyValue(
                TextElement.ForegroundProperty,
                System.Windows.Media.Brushes.Black);

            ColorPopup.IsOpen = false;
        }



        private void AlignLeftButton_Click(object sender, RoutedEventArgs e)
        {
            EditingCommands.AlignLeft.Execute(null, Editor);
        }

        private void AlignCenterButton_Click(object sender, RoutedEventArgs e)
        {
            EditingCommands.AlignCenter.Execute(null, Editor);
        }

        private void AlignRightButton_Click(object sender, RoutedEventArgs e)
        {
            EditingCommands.AlignRight.Execute(null, Editor);
        }

        private void AlignJustifyButton_Click(object sender, RoutedEventArgs e)
        {
            EditingCommands.AlignJustify.Execute(null, Editor);
        }
        private void BulletedListButton_Click(object sender, RoutedEventArgs e)
        {
            EditingCommands.ToggleBullets.Execute(null, Editor);
        }
        private void NumberedListButton_Click(object sender, RoutedEventArgs e)
        {
            EditingCommands.ToggleNumbering.Execute(null, Editor);
        }
        private void FindButton_Click(object sender, RoutedEventArgs e)
        {
            SearchPopup.IsOpen = true;

            SearchTextBox.Focus();
        }

        private void ReplaceButton_Click(object sender, RoutedEventArgs e)
        {
            SearchPopup.IsOpen = true;

            ReplaceTextBox.Focus();
        }

        private void FindInDocument_Click(object sender,RoutedEventArgs e)
        {
            string searchText = SearchTextBox.Text;

            if (string.IsNullOrWhiteSpace(searchText))
                return;

            TextRange documentRange =
                new TextRange(
                    Editor.Document.ContentStart,
                    Editor.Document.ContentEnd);

            string documentText =
                documentRange.Text;

            int index =
                documentText.IndexOf(
                    searchText,
                    StringComparison.OrdinalIgnoreCase);

            if (index < 0)
            {
                System.Windows.MessageBox.Show("Не знайдено.");
                return;
            }

            TextPointer start =
                Editor.Document.ContentStart;

            TextPointer current = start;

            int count = 0;

            while (current != null)
            {
                if (current.GetPointerContext(LogicalDirection.Forward)
                    == TextPointerContext.Text)
                {
                    string run =
                        current.GetTextInRun(
                            LogicalDirection.Forward);

                    int runLength = run.Length;

                    if (count + runLength >= index)
                    {
                        TextPointer rangeStart =
                            current.GetPositionAtOffset(
                                index - count);

                        TextPointer rangeEnd =
                            rangeStart?.GetPositionAtOffset(
                                searchText.Length);

                        if (rangeStart != null &&
                            rangeEnd != null)
                        {
                            Editor.Selection.Select(
                                rangeStart,
                                rangeEnd);

                            Editor.Focus();

                            _lastFoundRange =
                                new TextRange(
                                    rangeStart,
                                    rangeEnd);
                        }

                        return;
                    }

                    count += runLength;
                }

                current =
                    current.GetNextContextPosition(
                        LogicalDirection.Forward);
            }
        }

        private void ReplaceInDocument_Click(object sender,RoutedEventArgs e)
        {
            if (_lastFoundRange == null)
                return;

            _lastFoundRange.Text =
                ReplaceTextBox.Text;

            FindInDocument_Click(
                sender,
                e);

            UpdateStatistics();
        }

        private void ReplaceAllInDocument_Click(object sender,RoutedEventArgs e)
        {
            string searchText = SearchTextBox.Text;

            string replaceText = ReplaceTextBox.Text;

            if (string.IsNullOrWhiteSpace(searchText))
                return;

            int replacedCount = 0;

            foreach (System.Windows.Documents.Run run in GetRuns(Editor.Document))
            {
                if (string.IsNullOrEmpty(run.Text))
                    continue;

                int count =
                    Regex.Matches(
                        run.Text,
                        Regex.Escape(searchText),
                        RegexOptions.IgnoreCase)
                    .Count;

                if (count > 0)
                {
                    run.Text =
                        Regex.Replace(
                            run.Text,
                            Regex.Escape(searchText),
                            replaceText,
                            RegexOptions.IgnoreCase);

                    replacedCount += count;
                }
            }

            UpdateStatistics();

            System.Windows.MessageBox.Show(
                $"Замінено входжень: {replacedCount}");
        }

        private static IEnumerable<
            System.Windows.Documents.Run>
            GetRuns(
                FlowDocument document)
        {
            TextPointer navigator =
                document.ContentStart;

            while (navigator != null &&
                   navigator.CompareTo(
                       document.ContentEnd) < 0)
            {
                if (navigator.Parent is System.Windows.Documents.Run run)
                {
                    yield return run;
                }

                navigator =
                    navigator.GetNextContextPosition(
                        LogicalDirection.Forward);
            }
        }
        private void CancelSearch_Click(object sender,RoutedEventArgs e)
        {
            SearchPopup.IsOpen = false;
        }

    }
}
        