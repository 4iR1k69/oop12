using System;
using System.Drawing;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace Lab12
{
    public partial class Form1 : Form
    {
        private Word.Application wordApp;
        private Word.Document wordDoc;

        private string templatePath = @"D:\invite_template.dotx";

        private TextBox txtGuestName, txtDate, txtTime, txtPlace;
        private Button btnCreate;

        public Form1()
        {
            Text = "Lab12";
            Width = 450; Height = 350;
            BackColor = Color.FromArgb(40, 44, 52);
            ForeColor = Color.White;

            SetupUI();

            this.FormClosed += Form1_FormClosed;
        }

        private void SetupUI()
        {
            Label lblTitle = new Label { Text = "Листівка-Запрошення", Left = 120, Top = 10, Width = 200, Font = new Font("Arial", 12, FontStyle.Bold) };
            Controls.Add(lblTitle);

            Controls.Add(new Label { Text = "Ім'я гостя:", Left = 20, Top = 60, Width = 100 });
            txtGuestName = new TextBox { Left = 130, Top = 58, Width = 250 };
            Controls.Add(txtGuestName);

            Controls.Add(new Label { Text = "Дата свята:", Left = 20, Top = 100, Width = 100 });
            txtDate = new TextBox { Left = 130, Top = 98, Width = 250 };
            Controls.Add(txtDate);

            Controls.Add(new Label { Text = "Час початку:", Left = 20, Top = 140, Width = 100 });
            txtTime = new TextBox { Left = 130, Top = 138, Width = 250 };
            Controls.Add(txtTime);

            Controls.Add(new Label { Text = "Місце (Кафе):", Left = 20, Top = 180, Width = 100 });
            txtPlace = new TextBox { Left = 130, Top = 178, Width = 250 };
            Controls.Add(txtPlace);

            btnCreate = new Button { Text = "Створити запрошення", Left = 130, Top = 230, Width = 250, Height = 40, BackColor = Color.MediumPurple, ForeColor = Color.Black, FlatStyle = FlatStyle.Flat };
            btnCreate.Click += BtnCreate_Click;
            Controls.Add(btnCreate);
        }

        private void InitializeComponent()
        {
            this.SuspendLayout();
            // 
            // Form1
            // 
            this.ClientSize = new System.Drawing.Size(284, 261);
            this.Name = "Form1";
            this.Load += new System.EventHandler(this.Form1_Load);
            this.ResumeLayout(false);

        }

        private void Form1_Load(object sender, EventArgs e)
        {

        }

        private void BtnCreate_Click(object sender, EventArgs e)
        {
            try
            {
                Object missingObj = System.Reflection.Missing.Value;
                Object trueObj = true;
                Object falseObj = false;
                Object templatePathObj = templatePath;

                wordApp = new Word.Application();

                wordDoc = wordApp.Documents.Add(ref templatePathObj, ref missingObj, ref missingObj, ref missingObj);
                wordDoc.Activate();

                foreach (Word.FormField f in wordDoc.FormFields)
                {
                    switch (f.Name)
                    {
                        case "Guest":
                            f.Range.Text = txtGuestName.Text;
                            break;
                        case "Date":
                            f.Range.Text = txtDate.Text;
                            break;
                        case "Time":
                            f.Range.Text = txtTime.Text;
                            break;
                        case "Place":
                            f.Range.Text = txtPlace.Text;
                            break;
                    }
                }

                wordApp.Visible = true;
            }
            catch (Exception ex)
            {
                if (wordDoc != null) wordDoc.Close(false);
                if (wordApp != null) wordApp.Quit();
                wordDoc = null;
                wordApp = null;
                MessageBox.Show("Помилка! Перевірь путь до шаблону: " + ex.Message);
            }
        }

        private void Form1_FormClosed(object sender, FormClosedEventArgs e)
        {
            if (wordDoc != null)
            {
                wordDoc.Close(false);
                wordDoc = null;
            }
            if (wordApp != null)
            {
                wordApp.Quit();
                wordApp = null;
            }
        }
        static class Program
        {
            [STAThread]
            static void Main()
            {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new Form1());
            }
        }
    }
}