using System.Windows;

namespace SenderMail
{
    /// <summary>
    /// Логика взаимодействия для LoadBOM.xaml
    /// </summary>
    public partial class LoadBOM : Window
    {
        public LoadBOM()
        {
            InitializeComponent();
        }

        private void btnOK_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }
    }
}
