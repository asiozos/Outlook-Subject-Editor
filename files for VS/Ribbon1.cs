using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace SubjectEditorAddIn
{
    [ComVisible(true)]
    public class Ribbon1 : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI ribbon;

        public Ribbon1()
        {
        }

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("SubjectEditorAddIn.Ribbon1.xml");
        }

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            this.ribbon = ribbonUI;
        }

        // Καλείται είτε από το κουμπί στο ανοιχτό μήνυμα (Inspector),
        // είτε από το κουμπί στη λίστα μηνυμάτων (Explorer selection).
        public void OnEditSubjectClick(Office.IRibbonControl control)
        {
            Outlook.MailItem mail = GetTargetMailItem();

            if (mail == null)
            {
                MessageBox.Show(
                    "Δεν βρέθηκε επιλεγμένο μήνυμα email.",
                    "Subject Editor",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            using (var form = new SubjectEditForm(mail.Subject))
            {
                if (form.ShowDialog() == DialogResult.OK)
                {
                    mail.Subject = form.NewSubject;
                    mail.Save(); // γράφει τοπικά στο .pst/.ost — δεν στέλνεται τίποτα στον POP3 server
                }
            }
        }

        private Outlook.MailItem GetTargetMailItem()
        {
            var app = Globals.ThisAddIn.Application;

            // Περίπτωση 1: το μήνυμα είναι ανοιχτό σε δικό του παράθυρο (Inspector)
            var inspector = app.ActiveInspector();
            if (inspector != null && inspector.CurrentItem is Outlook.MailItem inspectorMail)
            {
                return inspectorMail;
            }

            // Περίπτωση 2: το μήνυμα είναι απλά επιλεγμένο στη λίστα (Explorer)
            var explorer = app.ActiveExplorer();
            if (explorer != null && explorer.Selection.Count > 0)
            {
                return explorer.Selection[1] as Outlook.MailItem;
            }

            return null;
        }

        private static string GetResourceText(string resourceName)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] resourceNames = asm.GetManifestResourceNames();
            for (int i = 0; i < resourceNames.Length; ++i)
            {
                if (string.Compare(resourceName, resourceNames[i], StringComparison.OrdinalIgnoreCase) == 0)
                {
                    using (StreamReader resourceReader = new StreamReader(asm.GetManifestResourceStream(resourceNames[i])))
                    {
                        if (resourceReader != null)
                        {
                            return resourceReader.ReadToEnd();
                        }
                    }
                }
            }
            return null;
        }
    }
}
