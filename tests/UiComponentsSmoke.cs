using System;
using System.Reflection;
using System.Windows.Forms;
using WordPadClone.Controls;
using WordPadClone.Dialogs;

internal static class P
{
    [STAThread]
    private static void Main()
    {
        TableGridControl grid = new TableGridControl();
        int rows = 0, columns = 0;
        grid.TableSelected += delegate(int r, int c) { rows = r; columns = c; };
        InvokeMouse(grid, 9, 27);
        if (rows != 1 || columns != 1) throw new Exception("table grid selection");

        StyleGallery gallery = new StyleGallery();
        string chosen = string.Empty;
        gallery.StyleChosen += delegate(string name) { chosen = name; };
        InvokeMouse(gallery, 12, 12);
        if (chosen != "Normal") throw new Exception("style gallery selection");

        Console.WriteLine("UI_COMPONENTS_SMOKE=PASS");
    }

    private static void InvokeMouse(Control control, int x, int y)
    {
        MethodInfo method = control.GetType().GetMethod("OnMouseClick",
            BindingFlags.Instance | BindingFlags.NonPublic);
        method.Invoke(control, new object[] { new MouseEventArgs(MouseButtons.Left, 1, x, y, 0) });
    }
}
