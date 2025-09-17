using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using Word = Microsoft.Office.Interop.Word;

namespace labb4
{
    /// <summary>
    /// Логика взаимодействия для MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        private PaymentsBaseEntities _context = new PaymentsBaseEntities();
        
        public MainWindow()
        {
            InitializeComponent();
            DG.ItemsSource = _context.User.ToList();
            cb.ItemsSource = _context.User.ToList();
            cb.DisplayMemberPath = "FIO";
        }

        private void BtnSelectStudent_OnClick(object sender, RoutedEventArgs e)
        {
            User user = (sender as Button).DataContext as User;

            var wordApp = new Word.Application();

            try
            {
                Word.Document wordDoc = wordApp.Documents.Open(
                    @"C:\Users\tea\Desktop\Study\lab4\lab4\soslo.docx"
                );

                ReplaceWordStub("{FIO}", user.FIO, wordDoc);
                ReplaceWordStub("{PIN}", user.PIN.ToString(), wordDoc);
                ReplaceWordStub("{Login}", user.Login, wordDoc);
                ReplaceWordStub("{Password}", user.Password, wordDoc);

                wordApp.Visible = true;
            }
            catch (COMException ex)
            {
                MessageBox.Show($"Не удалось открыть документ Word:\n{ex.Message}");
            }
        }


        private void ReplaceWordStub(string stubToReplace, string text, Word.Document wordDocument)
        {
            var range = wordDocument.Content;
            range.Find.ClearFormatting();
            range.Find.Execute(FindText: stubToReplace, ReplaceWith: text);
        }

        private void ComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            User selectedUser = e.AddedItems[0] as User;

            var wordApp = new Word.Application();

            try
            {
                Word.Document wordDoc = wordApp.Documents.Open(
                    @"C:\Users\tea\Desktop\Study\lab4\lab4\soslo.docx");

                ReplaceWordStub("{FIO}", selectedUser.FIO, wordDoc);
                ReplaceWordStub("{PIN}", selectedUser.PIN.ToString(), wordDoc);
                ReplaceWordStub("{Login}", selectedUser.Login, wordDoc);
                ReplaceWordStub("{Password}", selectedUser.Password, wordDoc);

                wordApp.Visible = true;
            }
            catch (COMException ex)
            {
                MessageBox.Show($"Не удалось открыть документ Word:\n{ex.Message}");
            }
        }
    }
}
