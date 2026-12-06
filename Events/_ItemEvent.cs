using CL_UG_UGE_ASR.Resource;
using log4net;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace CL_UG_UGE_ASR.Events
{
    class _ItemEvent
    {
        private static readonly ILog logger = LogManager.GetLogger(typeof(_ItemEvent));
        public void DoAction(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            try
            {

                if (pVal.FormTypeEx == UISettings.Default.FORM_TYPE_OWOR)
                    if (pVal.FormTypeEx == "65211")
                    {
                        ItemEvent.ItemEventOWOR OPItemEvent = new ItemEvent.ItemEventOWOR();
                        OPItemEvent.initUIController();
                        OPItemEvent.itemAction(FormUID, ref pVal, out BubbleEvent);
                    }

                if (pVal.FormTypeEx == UISettings.Default.FORM_TYPE_OIGN)
                {
                    ItemEvent.ItemEventOIGN IGNItemEvent = new ItemEvent.ItemEventOIGN();
                    IGNItemEvent.initUIController();
                    IGNItemEvent.itemAction(FormUID, ref pVal, out BubbleEvent);
                }

                if (pVal.FormTypeEx == UISettings.Default.FORM_TYPE_OIGE)
                {
                    ItemEvent.ItemEventOIGE IGEItemEvent = new ItemEvent.ItemEventOIGE();
                    IGEItemEvent.initUIController();
                    IGEItemEvent.itemAction(FormUID, ref pVal, out BubbleEvent);
                }



            }
            catch (Exception ex)
            {
                //logger.Error("Error: " + ex.Message);
            }

        }
    }
}
