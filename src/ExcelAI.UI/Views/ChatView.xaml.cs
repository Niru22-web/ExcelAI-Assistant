using System.Windows.Controls;

namespace ExcelAI.UI.Views
{
    public partial class ChatView : UserControl
    {
        public ChatView()
        {
            InitializeComponent();
        }

        private void OnAutoGeneratingColumn(object sender, DataGridAutoGeneratingColumnEventArgs e)
        {
            if (sender is DataGrid grid && grid.ItemsSource is System.Data.DataView view && view.Table.Columns.Contains(e.PropertyName))
                e.Column.Header = view.Table.Columns[e.PropertyName].Caption;
            e.Column.MaxWidth = 200;
        }
    }
}
