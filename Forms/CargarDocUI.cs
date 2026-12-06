using CL_UG_UGE_ASR;
using log4net;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace EstructuraAddOn.Forms
{
    class CargarDocUI : FormGUI
    {
        private SAPbouiCOM.Form oForm;
        private static readonly ILog logger = LogManager.GetLogger(typeof(CargarDocUI));
        int userId = SAPMain.oCompany.UserSignature;

        System.Xml.XmlDocument xmlForm = new System.Xml.XmlDocument();
        SAPbouiCOM.FormCreationParams formcreation = null;
        public CargarDocUI()
        {
            try
            {

                cargarForm();

            }
            catch (Exception ex)
            {
                //oForm = SAPMain.SBO_Application.Forms.Item("frmProv2");
                //oForm.Select();
                logger.Error("Error : " + ex.Message);

            }
        }
        private void cargarForm()
        {
            try
            {
                formcreation = SAPMain.SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams);

                xmlForm.Load("FormsXML/frmCargarDoc.xml");
                formcreation.XmlData = xmlForm.InnerXml;
                formcreation.UniqueID = "frmCargarDocumento";
                formcreation.FormType = "frmCargarDocumento";

                oForm = SAPMain.SBO_Application.Forms.AddEx(formcreation);
                oForm.AutoManaged = true;

            }
            catch (Exception ex)
            {
                logger.Error(ex.Message);
            }
        }

    }
}
