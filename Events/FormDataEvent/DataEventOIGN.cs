using CL_UG_UGE_ASR.Resource;
using log4net;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace CL_UG_UGE_ASR.Events.FormDataEvent
{
    public class DataEventOIGN
    {
        private SAPbouiCOM.Form oForm;
        private static readonly ILog logger = LogManager.GetLogger(typeof(DataEventOIGN));

        public Controller.ControllerOIGN UIController { get; set; }

        public void initUIController()
        {
            UIController = new Controller.ControllerOIGN();
        }
        public void dataFormAction(ref SAPbouiCOM.BusinessObjectInfo BusinessObjectInfo, out bool BubbleEvent)
        {
            BubbleEvent = true;

            try
            {
                // Este bloque se ejecuta después de que el documento se ha creado exitosamente
                if (BusinessObjectInfo.FormTypeEx == UISettings.Default.FORM_TYPE_OIGN
                && (BusinessObjectInfo.EventType == BoEventTypes.et_FORM_DATA_ADD)
                && !BusinessObjectInfo.BeforeAction
                && BusinessObjectInfo.ActionSuccess)
                {
                    BubbleEvent = UIController.CrearDocumentosUI(BusinessObjectInfo.FormUID);
                }
            }
            catch (Exception ex)
            {
                logger.Error("Se mostro el siguiente error: " + ex.Message);
            }

        }
    }
}
