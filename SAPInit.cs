using CL_UG_UGE_ASR.Resource;
using CL_UG_UGE_ASR.Events;
using log4net;
using log4net.Appender;
using log4net.Layout;
using log4net.Repository;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using EstructuraAddOn.Events;

namespace CL_UG_UGE_ASR
{
    class SAPInit
    {
        private static readonly ILog logger = LogManager.GetLogger(typeof(SAPInit));
        static string rutaDocs = Environment.GetFolderPath(Environment.SpecialFolder.Personal);

        private static bool _isLog4NetConfigured = false;
        private static readonly object _lock = new object();
        public SAPInit()
        {
            SetApplication();
            ConfigureLog4Net();
            ConnectToCompany();
            ConfigureEventFilters();
            //AddnMenuItems();
            SetEvents();
        }

        private static void SetApplication()
        {
            SAPbouiCOM.SboGuiApi SboGuiApi = null;
            string sConnectionString = null;
            SboGuiApi = new SAPbouiCOM.SboGuiApi();
            sConnectionString = Environment.GetCommandLineArgs()[1];//System.Convert.ToString(Environment.GetCommandLineArgs().GetValue(1));
            SboGuiApi.Connect(sConnectionString);

            SAPMain.SBO_Application = SboGuiApi.GetApplication(-1);
            //SAPMain.SBO_Application.SetStatusBarMessage("error",SAPbouiCOM.BoMessageTime.bmt_Medium,true);
            SAPMain.oCompany = SAPMain.SBO_Application.Company.GetDICompany();
        }

        private int ConnectToCompany()
        {
            int connectToCompanyReturn = 0;
            connectToCompanyReturn = SAPMain.oCompany.Connect();
            SAPMain.MensajeExito("AddOn - CL_UG_UGE_ASR");
            logger.Debug("AddOn - CL_UG_UGE_ASR");
            return connectToCompanyReturn;

        }



        public void SetEvents()
        {
            // Configurar filtros de eventos
            //ConfigureEventFilters();

            _AppEvent oAppEvent = new _AppEvent();
            _MenuEvent oMenuEvent = new _MenuEvent();
            _ItemEvent oItemEvent = new _ItemEvent();
            _FormDataEvent oFormDataEvent = new _FormDataEvent();
            //_RightClickEvent oRevalorizacionInvghtClickEvent = new _RightClickEvent();
            SAPMain.SBO_Application.AppEvent += new SAPbouiCOM._IApplicationEvents_AppEventEventHandler(oAppEvent.DoAction);
            SAPMain.SBO_Application.FormDataEvent += new SAPbouiCOM._IApplicationEvents_FormDataEventEventHandler(oFormDataEvent.DoAction);
            //SAPMain.SBO_Application.MenuEvent += new SAPbouiCOM._IApplicationEvents_MenuEventEventHandler(oMenuEvent.DoAction);
            SAPMain.SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(oItemEvent.DoAction);
            //ClsMain.SBO_Application.RightClickEvent += new SAPbouiCOM._IApplicationEvents_RightClickEventEventHandler(oRevalorizacionInvghtClickEvent.DoAction);

        }


        private void AddnMenuItems()
        {

            SAPbouiCOM.Menus oMenus = null;
            SAPbouiCOM.MenuItem oMenuItem = null;
            SAPbouiCOM.MenuCreationParams oCreationPackage = null;

            try
            {
                oCreationPackage = ((SAPbouiCOM.MenuCreationParams)(SAPMain.SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_MenuCreationParams)));

                oMenuItem = SAPMain.SBO_Application.Menus.Item("2048");
                oMenus = oMenuItem.SubMenus;

                string uidmenuCab = "MenuAddOn";
                if (!oMenus.Exists(uidmenuCab))
                {
                    oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_POPUP;
                    oCreationPackage.UniqueID = uidmenuCab;
                    oCreationPackage.String = "Menu AddOn";
                    oCreationPackage.Position = 1;

                    oMenus.AddEx(oCreationPackage);
                }

            }
            catch (Exception ex)
            {
                logger.Error(ex);
            }



        }

        private static void ConfigureEventFilters()
        {
            try
            {
                // Crear objeto EventFilters
                EventFilters filters = new EventFilters();

                // Filtro para et_CLICK en un formulario específico
                EventFilter itemPressedFilter = filters.Add(BoEventTypes.et_CLICK);
                itemPressedFilter.AddEx(UISettings.Default.FORM_TYPE_OIGN);
                itemPressedFilter.AddEx(UISettings.Default.FORM_TYPE_OIGE);
                itemPressedFilter.AddEx(UISettings.Default.FORM_TYPE_OWOR);

                // Filtro para capturar eventos en el formulario principal (menú)
                EventFilter frmDataAdd = filters.Add(BoEventTypes.et_FORM_DATA_ADD);
                frmDataAdd.AddEx(UISettings.Default.FORM_TYPE_OIGN); // Recbido de Producción
                frmDataAdd.AddEx(UISettings.Default.FORM_TYPE_OIGE);// Emisión de Producción

                // Filtro para capturar eventos en el formulario principal (menú)
                EventFilter frmDataUpdate = filters.Add(BoEventTypes.et_FORM_DATA_UPDATE);
                frmDataUpdate.AddEx(UISettings.Default.FORM_TYPE_OWOR); // Recbido de Producción

                // Filtro para capturar eventos en el formulario principal (menú)
                EventFilter frmDataLoad = filters.Add(BoEventTypes.et_FORM_LOAD);
                frmDataLoad.AddEx(UISettings.Default.FORM_TYPE_OWOR);
                frmDataLoad.AddEx(UISettings.Default.FORM_TYPE_OIGN);
                frmDataLoad.AddEx(UISettings.Default.FORM_TYPE_OIGE);

                // Establecer el filtro
                SAPMain.SBO_Application.SetFilter(filters);

                SAPMain.SBO_Application.StatusBar.SetText("Filtros configurados correctamente.", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Success);
                logger.Info("Filtros configurados correctamente.");
            }
            catch (Exception ex)
            {
                SAPMain.SBO_Application.StatusBar.SetText($"Error al configurar filtros: {ex.Message}", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Error);
                logger.Info("Error al configurar filtros: " + ex.Message);
            }
        }


        private static void ConfigureLog4Net()
        {
            lock (_lock)
            {
                if (_isLog4NetConfigured)
                {
                    return; // Ya está configurado, no hacer nada
                }

                // Crear un layout para el log
                string ArchivoLog = string.Empty;
                var layout = new PatternLayout
                {
                    ConversionPattern = "%date [%thread] %-5level %logger - %message%newline"
                };
                layout.ActivateOptions();

                // Generar el nombre del archivo de log
                ArchivoLog = "CL_UG_UGE_ASR_" + DateTime.Today.Year.ToString() + DateTime.Today.Month.ToString("00") + DateTime.Today.Day.ToString("00") + " ; " + SAPMain.oCompany.CompanyName + " ; " + SAPMain.oCompany.UserName + ".txt";

                // Crear un appender para archivo
                var appender = new RollingFileAppender
                {
                    File = rutaDocs + "\\Logs\\" + ArchivoLog, // Ruta del archivo de log
                    AppendToFile = true,
                    RollingStyle = RollingFileAppender.RollingMode.Size,
                    MaxFileSize = 10 * 1024 * 1024, // Tamaño máximo de 10 MB
                    MaxSizeRollBackups = 5,
                    Layout = layout,
                    StaticLogFileName = true
                };
                appender.ActivateOptions();

                // Obtener el repositorio del logger y configurarlo
                ILoggerRepository repository = LogManager.GetRepository();
                log4net.Config.BasicConfigurator.Configure(repository, appender);

                _isLog4NetConfigured = true; // Marcar como configurado
            }
        }
    }


}
