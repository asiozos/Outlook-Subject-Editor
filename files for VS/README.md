# Subject Editor — VSTO Add-in για classic Outlook

Αλλάζει τον τίτλο (subject) ενός email **τοπικά**, γράφοντάς τον απευθείας στο
τοπικό .pst/.ost αρχείο μέσω του Outlook Object Model. Επειδή το POP3 δεν έχει
μηχανισμό συγχρονισμού της αλλαγής προς τον server, η αλλαγή μένει αυτόματα
τοπική — δεν χρειάζεται τίποτα επιπλέον για αυτό.

## Τι κάνει κάθε αρχείο

- **ThisAddIn.cs** — entry point του add-in, καταχωρεί το Ribbon.
- **Ribbon1.xml** — ορίζει το κουμπί "Αλλαγή Τίτλου" (στο tab όταν διαβάζεις
  μήνυμα, και στο tab της λίστας Inbox).
- **Ribbon1.cs** — φορτώνει το XML, βρίσκει το επιλεγμένο/ανοιχτό μήνυμα, και
  κάνει `mail.Subject = ...; mail.Save();`.
- **SubjectEditForm.cs** — μικρό dialog (textbox + OK/Cancel) για να γράφεις
  τον νέο τίτλο.

## Βήματα setup στο Visual Studio

1. **Visual Studio** με το workload "Office/SharePoint development" εγκατεστημένο
   (Visual Studio Installer → Modify → τσεκάρεις το workload αν λείπει).
2. **File → New → Project → Outlook VSTO Add-in for Outlook** (C#).
   Δώσε όνομα project **SubjectEditorAddIn** ώστε το namespace στα αρχεία να
   ταιριάζει ακριβώς (αλλιώς πρέπει να αλλάξεις το namespace σε όλα τα .cs).
3. Το template δημιουργεί ήδη ένα `ThisAddIn.cs` — **αντικατέστησέ το** με το
   δικό μου αρχείο.
4. Πρόσθεσε τα υπόλοιπα 3 αρχεία (`Ribbon1.xml`, `Ribbon1.cs`,
   `SubjectEditForm.cs`) στο project: δεξί κλικ στο project →
   Add → Existing Item.
5. **Σημαντικό:** επίλεξε το `Ribbon1.xml` στο Solution Explorer → στο
   παράθυρο Properties, όρισε **Build Action = Embedded Resource**.
   Χωρίς αυτό, το `GetResourceText` δεν θα βρει το XML και το ribbon δεν θα
   εμφανιστεί.
6. Βεβαιώσου ότι υπάρχουν references σε `Microsoft.Office.Interop.Outlook`
   και `Microsoft.Office.Core` (το template τα προσθέτει συνήθως αυτόματα).
7. **F5** για debug — ανοίγει αυτόματα το τοπικό σου Outlook με το add-in
   φορτωμένο.

## Δοκιμή

- Άνοιξε ή επίλεξε ένα μήνυμα από λογαριασμό POP3.
- Πάτα το κουμπί **"Αλλαγή Τίτλου"** στο ribbon.
- Γράψε νέο τίτλο, OK.
- Ο τίτλος αλλάζει στο Outlook. Κλείσε/ξανάνοιξε το Outlook για να
  επιβεβαιώσεις ότι η αλλαγή έμεινε (γράφτηκε στο τοπικό .ost/.pst).

## Επόμενα βήματα (προαιρετικά)

- Custom keyboard shortcut για το κουμπί.
- Context menu item (δεξί-κλικ στη λίστα) αντί για ribbon button — απαιτεί
  `CommandBars` API αντί για Ribbon XML.
- Οπτική ένδειξη (π.χ. prefix "[edited]") ώστε να ξεχωρίζεις ποια μηνύματα
  έχουν τοπικά τροποποιημένο τίτλο.
