using System;
using System.Windows.Forms;
using WordPadClone.Controls;

internal static class P
{
    [STAThread]
    private static void Main()
    {
        Form form = new Form();
        NativeDocumentEditor editor = new NativeDocumentEditor();
        form.Controls.Add(editor);
        if (string.IsNullOrEmpty(editor.AccessibleName)) throw new Exception("editor accessible name");
        if (editor.AccessibleRole != AccessibleRole.Document) throw new Exception("editor role");
        TabControl tabs = new TabControl();
        tabs.TabPages.Add(new TabPage("Inicio"));
        RibbonTabBar bar = new RibbonTabBar(tabs);
        if (string.IsNullOrEmpty(bar.AccessibleName)) throw new Exception("tab accessible name");
        if (bar.AccessibleRole != AccessibleRole.PageTabList) throw new Exception("tab role");
        form.Dispose();
        Console.WriteLine("ACCESSIBILITY_SMOKE=PASS");
    }
}
