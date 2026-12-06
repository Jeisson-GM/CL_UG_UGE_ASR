using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;

namespace CL_UG_UGE_ASR
{
    static class Program
    {
        /// <summary>
        /// The main entry point for the application.
        /// </summary>
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            new SAPInit();
            Application.Run();
        }
    }
}
