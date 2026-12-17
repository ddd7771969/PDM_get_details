using EPDM.Interop.epdm;
using System;
using System.ComponentModel.Design;
using System.Data;
using System.Data.SqlClient;
using System.Net.Mail;
using System.Text;
using System.Windows;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Tab;

namespace SenderMail
{
    /// <summary>
    /// Логика взаимодействия для Mailer.xaml
    /// </summary>
    public partial class Mailer : Window
    {
        string[] FilesAttach = null;
        string pOpenModel = null;
        string pOpenFolder = null;
        public Mailer(string konstruktor, string designer, string manager, string measurer, string BodyText, string OpenModel, string OpenFolder)
        {
            InitializeComponent();

            Body.Text = BodyText;
            pOpenModel = OpenModel;
            pOpenFolder = OpenFolder;

            DataTable table = new DataTable();
            //connecting to SQL
            string connString = "Data Source=89.222.175.224:8080;Initial Catalog=PDM;User id=volkov;Password=ryjgjxyfz1!;";

            string strSQL = "";

            if (konstruktor != null || konstruktor != "")
                strSQL = "Users.Username = N'" + konstruktor + "' ";

            if (designer != null || designer != "")
                strSQL = strSQL + "OR Users.Username = N'" + designer + "' ";

            if (manager != null || manager != "")
                strSQL = strSQL + "OR Users.Username = N'" + manager + "' ";

            if (measurer != null || measurer != "")
                strSQL = strSQL + "OR Users.Username = N'" + measurer + "'";


            strSQL = "Select Users.Username, Users.Email FROM dbo.Users WHERE Users.Email <> '' AND (" + strSQL + ")";


            using (SqlConnection connection = new SqlConnection(connString))                

            using (SqlCommand cmd = new SqlCommand(strSQL, connection))

            using (SqlDataAdapter adapter = new SqlDataAdapter(cmd))
            {
                adapter.Fill(table);
            }

            SentTo.DataContext = table.Rows;
            SentTo.ItemsSource = table.DefaultView;
            SentTo.DisplayMemberPath = "Username";

            EdmCmdData[] ppoData = PpoDataM.ppoData;


            var filename = ppoData[0].mbsStrData1;
            filename = filename.Substring(filename.LastIndexOf(@"\") + 1);
            filename = filename.Substring(0, filename.Length - 7);
            ThemeMessage.Text = filename;
        }
        private string GetString(string QueryPath)
        {
            string str = "";
            string file = QueryPath;

            if (System.IO.File.Exists(file))
            {
                // Read all the content in one string 
                // and display the string 
                str = System.IO.File.ReadAllText(file);
                Console.WriteLine(str);
            }
            return str;
        }
        private void SentMessage_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var vault1 = new EdmVault5();
                var vault2 = (IEdmVault7)vault1;
                vault1.LoginAuto("PDM", 0);

                IEdmUserMgr5 userMgr;
                IEdmUser5 user;

                userMgr = (IEdmUserMgr5)vault2;

                user = userMgr.GetLoggedInUser();

                MailMessage mail = new MailMessage();
                SmtpClient smtp = new SmtpClient("mail.motolova.ru");
                mail.From = new MailAddress("pdm@pkmotolova.ru");

                mail.Subject = ThemeMessage.Text;

                smtp.Port = 25;
                smtp.Credentials = new System.Net.NetworkCredential("pdm@pkmotolova.ru", "mdp89stam55");
                smtp.EnableSsl = false;
                smtp.DeliveryMethod = SmtpDeliveryMethod.Network;
                smtp.Host = "mail.motolova.ru";

                string BodyText = Body.Text;

                if (BodyText == "")
                {
                    DialogResult result = (DialogResult)System.Windows.MessageBox.Show("В письме отсутствует сообщение, продолжить?", "Отправка сообщения", MessageBoxButton.YesNo, MessageBoxImage.Question);
                    if (result == System.Windows.Forms.DialogResult.No)
                        return;
                }

                var htmlBody = "<html><body>" +
                              "<a style = \"font-weight: Normal; font-family: 'Calibri', sans-serif;\"><span>" + BodyText + " </span></a>" +
                              "</body></html>";

                var MailSender = "<p></p><p></p>" + user.Name;

                AlternateView htmlView = AlternateView.CreateAlternateViewFromString(htmlBody + pOpenModel + pOpenFolder + MailSender, Encoding.UTF8, "text/html");

                mail.AlternateViews.Add(htmlView);
                mail.IsBodyHtml = true;

                if (FilesAttach != null)
                {
                    foreach (var fileAt in FilesAttach)
                    {
                        var Attachment = new Attachment(fileAt);
                        mail.Attachments.Add(Attachment);
                    }
                }

                foreach (DataRowView MailAdress in SentTo.Items)
                {
                    string adress = MailAdress["Email"].ToString();

                    mail.To.Add(adress);
                    smtp.Send(mail);
                    //h++;
                }

                this.Visibility = Visibility.Hidden;

            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(ex.Message);
            }
        }
        private void Button_Click(object sender, RoutedEventArgs e)
        {
            Microsoft.Win32.OpenFileDialog openFileDialog = new Microsoft.Win32.OpenFileDialog();
            openFileDialog.Multiselect = true;

            if (openFileDialog.ShowDialog() == true)
            {
                FirstFile.Visibility = Visibility.Visible;
                string strFileNames = "";

                string[] pgGetFileNames = new string[openFileDialog.FileNames.Length];

                int f = 0;

                foreach (var file in openFileDialog.FileNames)
                {
                    strFileNames = strFileNames + file + "\n";
                    pgGetFileNames[f] = file;
                    f++;
                }
                FilesAttach = pgGetFileNames;

                FirstFile.Content = strFileNames;

                DeleteAttachments.Visibility = Visibility.Visible;
            }
        }
        private void DeleteAttachments_Click(object sender, RoutedEventArgs e)
        {
            FilesAttach = null;
            FirstFile.Content = "";
            FirstFile.Visibility = Visibility.Hidden;
            DeleteAttachments.Visibility = Visibility.Hidden;
        }
    }
}
