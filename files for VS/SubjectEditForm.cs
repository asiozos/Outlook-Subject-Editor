using System.Windows.Forms;

namespace SubjectEditorAddIn
{
    /// <summary>
    /// Μικρό dialog για την εισαγωγή νέου τίτλου.
    /// Φτιαγμένο εξ' ολοκλήρου σε κώδικα, ώστε να μη χρειάζεται ξεχωριστό .Designer.cs.
    /// </summary>
    public class SubjectEditForm : Form
    {
        private readonly TextBox txtSubject;
        private readonly Button btnOk;
        private readonly Button btnCancel;

        public string NewSubject => txtSubject.Text;

        public SubjectEditForm(string currentSubject)
        {
            Text = "Αλλαγή Τίτλου Μηνύματος";
            Width = 440;
            Height = 160;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterScreen;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;

            var lbl = new Label
            {
                Text = "Νέος τίτλος (μόνο τοπικά, δεν στέλνεται στον server):",
                Left = 12,
                Top = 15,
                Width = 400
            };

            txtSubject = new TextBox
            {
                Left = 12,
                Top = 40,
                Width = 400,
                Text = currentSubject
            };

            btnOk = new Button
            {
                Text = "OK",
                Left = 236,
                Width = 80,
                Top = 80,
                DialogResult = DialogResult.OK
            };

            btnCancel = new Button
            {
                Text = "Άκυρο",
                Left = 328,
                Width = 80,
                Top = 80,
                DialogResult = DialogResult.Cancel
            };

            AcceptButton = btnOk;
            CancelButton = btnCancel;

            Controls.Add(lbl);
            Controls.Add(txtSubject);
            Controls.Add(btnOk);
            Controls.Add(btnCancel);
        }
    }
}
