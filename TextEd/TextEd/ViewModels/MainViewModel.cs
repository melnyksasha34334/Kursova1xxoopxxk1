//main view model
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using System.Collections.ObjectModel;

namespace TextEd.ViewModels;

public partial class MainViewModel : ObservableObject
{
    public ObservableCollection<DocumentTabViewModel> Documents { get; }
        = new();

    [ObservableProperty]
    private DocumentTabViewModel currentDocument;

    [ObservableProperty]
    private string wordCountText;

    [ObservableProperty]
    private string characterCountText;

    [RelayCommand]
    private void NewDocument()
    {
        Documents.Add(new DocumentTabViewModel());
    }
}
