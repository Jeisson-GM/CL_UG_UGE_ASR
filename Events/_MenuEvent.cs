using CL_UG_UGE_ASR;
using log4net;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace EstructuraAddOn.Events
{
    public class _MenuEvent
    {
        private static readonly ILog logger = LogManager.GetLogger(typeof(_MenuEvent));
        public void DoAction(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form oForm = null;

            try
            {
                int oUser = SAPMain.oCompany.UserSignature;

                if (!pVal.BeforeAction)
                {
                    switch (pVal.MenuUID)
                    {

                        case "mnuStringDoc":

                            Forms.CargarDocUI trackingSegUI = new Forms.CargarDocUI();

                            break;

                    }

                    try
                    {
                        oForm = SAPMain.SBO_Application.Forms.ActiveForm;
                        oForm.Visible = true;
                    }
                    catch
                    {
                        return;
                    }



                }
                else
                {

                    try
                    {
                        oForm = SAPMain.SBO_Application.Forms.ActiveForm;
                    }
                    catch
                    {
                        return;
                    }

                }



            }
            catch (Exception ex)
            {

                logger.Error(ex);
            }
        }
    }
}
