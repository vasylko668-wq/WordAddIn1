// ThisAddIn.cs — the entry point of the add-in.
// It creates the "AI Assistant" task pane when Word starts.
//
// NOTE for Visual Studio: this file replaces the whole generated ThisAddIn.cs.
// If your generated file looks structurally different, keep the generated
// skeleton and only paste the body of ThisAddIn_Startup below into yours.

using System;

namespace WordAddIn1
{
    public partial class ThisAddIn
    {
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            var control = new TaskPaneControl();
            var pane = this.CustomTaskPanes.Add(control, "AI Assistant");
            pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight;
            pane.Width = 340;
            pane.Visible = true;
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }

        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
    }
}
