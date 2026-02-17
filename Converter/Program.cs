using System;
using System.Windows.Forms;

namespace FileComparisonTool
{
    static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            if (Form1.HandleIconOnlyMode(args))
                return;

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new Form1());
        }
    }
}