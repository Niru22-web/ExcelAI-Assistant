using System.Data;
using System.Windows.Controls;

namespace ExcelAI.UI.Views
{
    public partial class ReportsView : UserControl
    {
        public ReportsView()
        {
            InitializeComponent();
        }

        /// <summary>Preview tables use neutral column names (c0, c1...); show the real header from the caption.</summary>
        private void OnAutoGeneratingColumn(object sender, DataGridAutoGeneratingColumnEventArgs e)
        {
            if (sender is DataGrid grid && grid.ItemsSource is System.Data.DataView view && view.Table.Columns.Contains(e.PropertyName))
                e.Column.Header = view.Table.Columns[e.PropertyName].Caption;
            e.Column.MaxWidth = 220;
        }
    }
}
