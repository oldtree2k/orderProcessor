using System.Windows.Controls;

namespace WpfOrderProcessor
{
    public class DataGridIntColumn : DataGridTextColumn
    {
        protected override object PrepareCellForEdit(System.Windows.FrameworkElement editingElement, System.Windows.RoutedEventArgs editingEventArgs)
        {
            TextBox edit = editingElement as TextBox;
            edit.PreviewTextInput += OnPreviewTextInput;

            return base.PrepareCellForEdit(editingElement, editingEventArgs);
        }

        void OnPreviewTextInput(object sender, System.Windows.Input.TextCompositionEventArgs e)
        {
            TextBox edit = (TextBox)sender;
            string fullText = edit.Text.Insert(edit.CaretIndex, e.Text);
            if (fullText == "-")
                return;
            if (!int.TryParse(fullText, out _))
                e.Handled = true;
        }
    }
}
