//document tab view model
using CommunityToolkit.Mvvm.ComponentModel;
using System.Windows.Documents;

namespace TextEd.ViewModels;

public partial class DocumentTabViewModel : ObservableObject
{
    [ObservableProperty]
    private string title = "Новий документ";

    [ObservableProperty]
    private FlowDocument document = new();

    [ObservableProperty]
    private string? filePath;

    [ObservableProperty]
    private bool isModified;
}
