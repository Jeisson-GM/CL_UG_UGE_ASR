using CL_UG_UGE_ASR.Resource;
using log4net;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace CL_UG_UGE_ASR.Events
{
    public class _FormDataEvent
    {
        private static readonly ILog logger = LogManager.GetLogger(typeof(_FormDataEvent));
        public void DoAction(ref BusinessObjectInfo BusinessObjectInfo, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {
                switch (BusinessObjectInfo.FormTypeEx)
                {


                    case "65214":
                        //Eventos de datos en el formulario Recibdo de Producción (RP)
                        FormDataEvent.DataEventOIGN DataEventRP = new FormDataEvent.DataEventOIGN();
                        DataEventRP.initUIController();
                        DataEventRP.dataFormAction(ref BusinessObjectInfo, out BubbleEvent);
                        break;

                    case "65213":
                        //Eventos de datos en el formulario Emisión de Producción (EP)
                        FormDataEvent.DataEventOIGE DataEventEP = new FormDataEvent.DataEventOIGE();
                        DataEventEP.initUIController();
                        DataEventEP.dataFormAction(ref BusinessObjectInfo, out BubbleEvent);
                        break;

                    case "65211":
                        //Eventos de datos en el formulario Ordenes de Fabricación (OF)
                        FormDataEvent.DataEventOWOR DataEventOF = new FormDataEvent.DataEventOWOR();
                        DataEventOF.initUIController();
                        DataEventOF.dataFormAction(ref BusinessObjectInfo, out BubbleEvent);
                        break;

                    default:
                        break;
                }
            }
            catch (Exception ex)
            {
                logger.Error(ex.Message);

            }
        }
    }
}
