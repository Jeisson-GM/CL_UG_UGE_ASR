using CL_UG_UGE_ASR.Resource;
using log4net;
using SAPbouiCOM;
using System;

namespace CL_UG_UGE_ASR.Events.ItemEvent
{
    public class ItemEventOIGE
    {
        private static readonly ILog logger = LogManager.GetLogger(typeof(ItemEventOIGE));

        private SAPbouiCOM.Form oForm;
        public Controller.ControllerOIGE UIController { get; set; }

        public void initUIController()
        {
            UIController = new Controller.ControllerOIGE();
        }

        public void itemAction(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            oForm = SAPMain.SBO_Application.Forms.Item(pVal.FormUID);
            try
            {
                // FORM_LOAD: agregar botón "Reintentar Ajuste" al formulario OIGE
                if ((pVal.FormTypeEx == UISettings.Default.FORM_TYPE_OIGE)
                    && (pVal.EventType == BoEventTypes.et_FORM_LOAD)
                    && !pVal.BeforeAction
                    && pVal.ActionSuccess)
                {
                    UIController.AgregarComponentesIU(pVal, pVal.FormUID, out BubbleEvent);
                }

                // CLICK: ejecutar reintento del asiento de ajuste
                if ((pVal.FormTypeEx == UISettings.Default.FORM_TYPE_OIGE)
                    && (pVal.EventType == BoEventTypes.et_CLICK)
                    && (pVal.ItemUID == UISettings.Default.UI_BUTTON_REINTENTO_OIGE)
                    && (pVal.BeforeAction))
                {
                    BubbleEvent = UIController.GenerarAjuste(pVal.FormUID);
                }
            }
            catch (Exception ex)
            {
                logger.Error("Error ItemEventOIGE: " + ex.Message);
            }
        }
    }
}
