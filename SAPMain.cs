using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace CL_UG_UGE_ASR
{
    class SAPMain
    {
        public static SAPbouiCOM.Application SBO_Application = null;
        public static SAPbobsCOM.Company oCompany = null;


        public static void MensajeExito(string mensaje)
        {
            SBO_Application.StatusBar.SetText(mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
        }

        public static void MensajeError(string mensaje, bool estado = false)
        {
            if (!estado)
                SBO_Application.MessageBox(mensaje);
            else
                SBO_Application.StatusBar.SetText(mensaje, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
        }

    }
}
