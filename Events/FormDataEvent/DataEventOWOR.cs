using CL_UG_UGE_ASR.Resource;
using log4net;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CL_UG_UGE_ASR.Events.FormDataEvent
{
    public class DataEventOWOR
    {
        private SAPbouiCOM.Form oForm;
        private static readonly ILog logger = LogManager.GetLogger(typeof(DataEventOWOR));

        public Controller.ControllerOWOR UIController { get; set; }

        public void initUIController()
        {
            UIController = new Controller.ControllerOWOR();
        }
        public void dataFormAction(ref SAPbouiCOM.BusinessObjectInfo BusinessObjectInfo, out bool BubbleEvent)
        {
            BubbleEvent = true;

            try
            {
                //Ejecución del evento al momento en que la OF cambie a estado liberado
                if (BusinessObjectInfo.FormTypeEx == UISettings.Default.FORM_TYPE_OWOR
                && (BusinessObjectInfo.EventType == BoEventTypes.et_FORM_LOAD)//SAPbouiCOM.BoEventTypes.et_FORM_LOAD
                && !BusinessObjectInfo.BeforeAction
                && BusinessObjectInfo.ActionSuccess) //Detener la creación del recibo si fallan los documentos automaticos
                {
                    //Validar si la cantidad corresponde a la parametrizada en la tabla de calidad "URG_ARTMUESTRA_CLD"
                    BubbleEvent = UIController.EjecutarValidacionMuestreo(BusinessObjectInfo.FormUID);
                }

                if (BusinessObjectInfo.FormTypeEx == UISettings.Default.FORM_TYPE_OWOR
                && (BusinessObjectInfo.EventType == BoEventTypes.et_FORM_DATA_UPDATE)
                && !BusinessObjectInfo.BeforeAction
                && BusinessObjectInfo.ActionSuccess) //Detener la creación del recibo si fallan los documentos automaticos
                {
                    BubbleEvent = UIController.EjecutarFlujoMuestreo(BusinessObjectInfo.FormUID);
                }
            }
            catch (Exception ex)
            {
                logger.Error("Se mostro el siguiente error: " + ex.Message);
            }

        }
    }
}
