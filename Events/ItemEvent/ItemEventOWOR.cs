using CL_UG_UGE_ASR.Resource;
using log4net;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CL_UG_UGE_ASR.Events.ItemEvent
{
    public class ItemEventOWOR
    {
        private static readonly ILog logger = LogManager.GetLogger(typeof(ItemEventOWOR));

        private SAPbouiCOM.Form oForm;
        public Controller.ControllerOWOR UIController { get; set; }

        public void initUIController()
        {
            UIController = new Controller.ControllerOWOR();
        }

        public void itemAction(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {

            BubbleEvent = true;

            oForm = SAPMain.SBO_Application.Forms.Item(pVal.FormUID);
            try
            {
                //Ejecución del evento al momento en que la OF cambie a estado liberado
                if (pVal.FormTypeEx == UISettings.Default.FORM_TYPE_OWOR
                && (pVal.EventType == BoEventTypes.et_FORM_LOAD)//SAPbouiCOM.BoEventTypes.et_FORM_LOAD
                && !pVal.BeforeAction
                && pVal.ActionSuccess) //Detener la creación del recibo si fallan los documentos automaticos
                {
                    //Agregar el botón para realizar los calculos automaticos de la pureza con base en el lote
                    UIController.AgregarComponentesIU(pVal, pVal.FormUID, out BubbleEvent);
                }

                //Ejecución al momento de dar click en el boton Calculo Pureza
                if ((pVal.FormTypeEx == UISettings.Default.FORM_TYPE_OWOR)
                    && (pVal.EventType == SAPbouiCOM.BoEventTypes.et_CLICK)
                    && (pVal.ItemUID == UISettings.Default.UI_BUTTON_CALCULOPUREZA_OWOR)
                    && (pVal.BeforeAction))
                {
                    UIController.CalcularPurezaOrdenDeFabricacion(pVal, pVal.FormUID, out BubbleEvent);
                }

            }
            catch (Exception ex)
            {
                logger.Error("Error : " + ex.Message);
            }

        }

    }
}
