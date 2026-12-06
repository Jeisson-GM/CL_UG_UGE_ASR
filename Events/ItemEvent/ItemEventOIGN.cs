using CL_UG_UGE_ASR.Resource;
using log4net;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace CL_UG_UGE_ASR.Events.ItemEvent
{
    public class ItemEventOIGN
    {
        private static readonly ILog logger = LogManager.GetLogger(typeof(ItemEventOIGN));

        private SAPbouiCOM.Form oForm;
        public Controller.ControllerOIGN UIController { get; set; }

        public void initUIController()
        {
            UIController = new Controller.ControllerOIGN();
        }

        public void itemAction(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {

            BubbleEvent = true;

            oForm = SAPMain.SBO_Application.Forms.Item(pVal.FormUID);
            try
            {
                // FORM_LOAD: agregar botón "Reintentar Calidad" al formulario OIGN
                if ((pVal.FormTypeEx == UISettings.Default.FORM_TYPE_OIGN)
                    && (pVal.EventType == BoEventTypes.et_FORM_LOAD)
                    && !pVal.BeforeAction
                    && pVal.ActionSuccess)
                {
                    UIController.AgregarComponentesIU(pVal, pVal.FormUID, out BubbleEvent);
                }

                // CLICK: ejecutar reintento del proceso de calidad
                if ((pVal.FormTypeEx == UISettings.Default.FORM_TYPE_OIGN)
                    && (pVal.EventType == BoEventTypes.et_CLICK)
                    && (pVal.ItemUID == UISettings.Default.UI_BUTTON_REINTENTO_OIGN)
                    && (pVal.BeforeAction))
                {
                    BubbleEvent = UIController.CrearDocumentosUI(pVal.FormUID);
                }
            }
            catch (Exception ex)
            {
                logger.Error("Error : " + ex.Message);
            }

        }


        
    }
}
