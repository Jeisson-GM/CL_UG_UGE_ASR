using CL_UG_UGE_ASR.Resource;
using EstructuraAddOn.Forms;
using log4net;
using Models;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Utilities;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;

namespace CL_UG_UGE_ASR.Controller
{
    public class ControllerOIGE
    {
        private static readonly ILog logger = LogManager.GetLogger(typeof(ControllerOIGE));

        public int ConsultarOP(int docentryRP)
        {
            SAPbobsCOM.ProductionOrders productionOrder = null;
            SAPbobsCOM.Recordset oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            string sql = string.Empty;
            int docEntryOP = 0;

            try
            {
                productionOrder = (SAPbobsCOM.ProductionOrders)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oProductionOrders);//SAPMain.oCompany.GetBusinessObject(BoObjectTypes.oProductionOrders);
                sql = string.Format(Consultas.Default.BaseEntryOIGN, docentryRP);
                //logger.Debug("Consulta BaseEntry: " + sql);
                oRecordset.DoQuery(sql);

                if (oRecordset.RecordCount > 0)
                {
                    oRecordset.MoveFirst();
                    docEntryOP = Convert.ToInt32(oRecordset.Fields.Item(UISettings.Default.RCD_DOC_BASEENTRY).Value.ToString());
                }

                if (!productionOrder.GetByKey(docEntryOP)) throw new Exception("No se encontro la orden de producción: " + SAPMain.oCompany.GetLastErrorDescription());

                return docEntryOP;

            }
            catch (Exception ex)
            {
                logger.Error("ConsultarOP: " + ex.Message);
                throw new Exception("ConsultarOP: " + ex.Message);
            }
            finally
            {
                Utilidades.LiberarCOM(oRecordset);
                Utilidades.LiberarCOM(productionOrder);
            }
        }
        //public string CrearEntradaMercancias(DateTime fechaDoc, string codigoSN, string articulo, double cantidad, string almacen, string almacenCalidad, double costoArt, string cuenta, int numeroDoc)
        public string CrearEntradaMercancias(DateTime fechaDoc, string articulo, double cantidad, string almacen, string almacenCalidad, double costoArt, string cuenta)
        {
            Documents goodsReceipt = null;
            string docEntryDoc = string.Empty;
            string asiento = string.Empty;

            try
            {
                // Crear objeto Entrada de Mercancías
                goodsReceipt = (Documents)SAPMain.oCompany.GetBusinessObject(BoObjectTypes.oInventoryGenEntry);

                // Encabezado
                goodsReceipt.DocDate = fechaDoc;
                goodsReceipt.TaxDate = fechaDoc;
                goodsReceipt.UserFields.Fields.Item(UISettings.Default.UDF_TERCERO_SM).Value = EmisionDoc.Tercero; 
                goodsReceipt.Comments = "Documento creado automáticamente – basado en Orden de Producción N.º " + EmisionDoc.numeroDoc;

                // Línea de ejemplo
                goodsReceipt.Lines.ItemCode = articulo;
                goodsReceipt.Lines.Quantity = cantidad;
                goodsReceipt.Lines.UnitPrice = costoArt;
                goodsReceipt.Lines.WarehouseCode = almacenCalidad;
                goodsReceipt.Lines.AccountCode = cuenta;
                goodsReceipt.Lines.Add(); // Agregar más líneas si es necesario

                // Agregar documento
                int result = goodsReceipt.Add();

                // Validar resultado
                if (result != 0)
                {
                    logger.Error("Error al crear la entrada de mercancía: " + SAPMain.oCompany.GetLastErrorDescription());
                    throw new Exception("Error al crear la entrada de mercancía: " + SAPMain.oCompany.GetLastErrorDescription());
                }

                docEntryDoc = SAPMain.oCompany.GetNewObjectKey();
                logger.Info("Entrada de Mercancía creada correctamente " + docEntryDoc);
                SAPMain.SBO_Application.StatusBar.SetText("Entrada de Mercancía creada correctamente.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                if (!string.IsNullOrEmpty(docEntryDoc))
                {
                    if (goodsReceipt.GetByKey(System.Int32.Parse(docEntryDoc)))
                    {
                        EmisionDoc.monto = goodsReceipt.DocTotal;
                        asiento = goodsReceipt.TransNum.ToString();
                        logger.Info("Asiento contable generado (EM): " + asiento);
                    }

                }
                return docEntryDoc;
            }
            catch (Exception ex)
            {
                logger.Error("CrearEntradaMercancia: " + ex.Message);
                throw new Exception("CrearEntradaMercancia: " + ex.Message);
            }
            finally
            {
                Utilidades.LiberarCOM(goodsReceipt);
            }
        }

        public bool GenerarAjuste(string FormUID)
        {
            SAPbouiCOM.Form oForm = null;
            SAPbobsCOM.Recordset oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            SAPbobsCOM.ProductionOrders oOP = null;

            string query = string.Empty;
            int docEntryOP = 0;
            bool transaccionIniciada = false;

            try
            {
                oForm = SAPMain.SBO_Application.Forms.Item(FormUID);
                int docEntryEP = Convert.ToInt32(oForm.DataSources.DBDataSources.Item(0).GetValue("DocEntry", 0));
                int docNumEP   = Convert.ToInt32(oForm.DataSources.DBDataSources.Item(0).GetValue("DocNum", 0));

                // Verificar que la OIGE pertenece a la serie de calidad
                int serieOIGE = Convert.ToInt32(oForm.DataSources.DBDataSources.Item(0).GetValue("Series", 0));
                SAPbobsCOM.CompanyService oCmpSrv       = null;
                SAPbobsCOM.SeriesService  oSeriesService = null;
                SAPbobsCOM.SeriesParams   oSeriesParams  = null;
                try
                {
                    oCmpSrv        = SAPMain.oCompany.GetCompanyService();
                    oSeriesService = oCmpSrv.GetBusinessService(ServiceTypes.SeriesService);
                    oSeriesParams  = oSeriesService.GetDataInterface(SeriesServiceDataInterfaces.ssdiSeriesParams);
                    oSeriesParams.Series = serieOIGE;
                    SAPbobsCOM.Series oSeries = oSeriesService.GetSeries(oSeriesParams);
                    string docCalidad = ((SAPbobsCOM.Field)oSeries.UserFields
                        .Item(UISettings.Default.UI_CMB_SERIECALIDAD_NNM1)).Value.ToString();
                    if (!docCalidad.Equals("Y"))
                    {
                        logger.Info($"GenerarAjuste: OIGE DocEntry {docEntryEP} no pertenece a la serie de calidad. Se omite.");
                        return true;
                    }
                }
                finally
                {
                    Utilidades.LiberarCOM(oSeriesParams);
                    Utilidades.LiberarCOM(oSeriesService);
                    Utilidades.LiberarCOM(oCmpSrv);
                }

                query = string.Format(Consultas.Default.ConsultarOF, docEntryEP);
                oRecordset.DoQuery(query);
                if (oRecordset.RecordCount > 0)
                {
                    oRecordset.MoveFirst();
                    docEntryOP = Convert.ToInt32(oRecordset.Fields.Item(UISettings.Default.RCD_OP_DOCENTRY).Value.ToString());
                }

                if (docEntryOP == 0)
                    throw new Exception("No se encontró la orden de fabricación asociada a la OIGE DocEntry: " + docEntryEP);

                // --- Verificar flag en la OIGE actual ---
                SAPbobsCOM.Documents oDocOIGE = (SAPbobsCOM.Documents)SAPMain.oCompany
                    .GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInventoryGenExit);
                try
                {
                    if (!oDocOIGE.GetByKey(docEntryEP))
                        throw new Exception("No se encontró la OIGE DocEntry: " + docEntryEP);

                    string flagAsiento = oDocOIGE.UserFields.Fields
                        .Item(UISettings.Default.RCD_DOC_BANDERA_OIGE).Value.ToString();

                    if (flagAsiento.Equals("Y"))
                    {
                        SAPMain.SBO_Application.StatusBar.SetText(
                            "El asiento de reclasificación ya fue generado para esta emisión.",
                            BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);
                        return true;
                    }
                }
                finally { Utilidades.LiberarCOM(oDocOIGE); }

                // --- Repoblar EmisionDoc si es reintento (sigue usando OWOR) ---
                oOP = (SAPbobsCOM.ProductionOrders)SAPMain.oCompany
                          .GetBusinessObject(SAPbobsCOM.BoObjectTypes.oProductionOrders);
                if (oOP.GetByKey(docEntryOP))
                {
                    if (string.IsNullOrEmpty(EmisionDoc.codigoArticulo) || EmisionDoc.fecha == default(DateTime))
                    {
                        EmisionDoc.codigoArticulo = oOP.ItemNo;
                        string fechaDoc = ((SAPbouiCOM.EditText)oForm.Items
                            .Item(UISettings.Default.UI_EDIT_FECHA_OIGN).Specific).Value.ToString();
                        EmisionDoc.fecha = DateTime.ParseExact(fechaDoc, "yyyyMMdd", CultureInfo.InvariantCulture);
                    }

                    if (string.IsNullOrEmpty(EmisionDoc.Tercero))
                        CargarDeterminacionCuentasArticulo(oRecordset, EmisionDoc.codigoArticulo, EmisionDoc.fecha);
                }

                if (SAPMain.oCompany.InTransaction)
                    throw new Exception("[CL_UG_UGE_ASR] - [Ya hay una transacción activa.]");

                SAPMain.oCompany.StartTransaction();
                transaccionIniciada = true;

                string transIdAsiento = Utilidades.CrearAsientoAjuste(docEntryEP, docNumEP, "60", EmisionDoc.codigoArticulo, EmisionDoc.fecha);

                // Actualizar flag U_URG_CldAsiento en la OIGE dentro de la transacción
                Utilidades.ActualizarCamposUsuario(BoObjectTypes.oInventoryGenExit, docEntryEP,
                    new Dictionary<string, string> { { UISettings.Default.RCD_DOC_BANDERA_OIGE, "Y" } });

                var documentos = new List<(ReferencedObjectTypeEnum, int, string)>
                {
                    (ReferencedObjectTypeEnum.rot_JournalEntry, Convert.ToInt32(transIdAsiento), "Asiento de ajuste (Emisión de producción) asociado al flujo de muestreo"),
                };
                Utilidades.ActualizarDocumentosReferenciados(BoObjectTypes.oProductionOrders, docEntryOP, documentos);

                SAPMain.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
                transaccionIniciada = false;

                SAPMain.MensajeExito("Asiento de ajuste creado satisfactoriamente, N.º " + transIdAsiento);
                SAPMain.SBO_Application.OpenForm((SAPbouiCOM.BoFormObjectEnum)30, "", transIdAsiento.ToString());
                return true;
            }
            catch (Exception ex)
            {
                if (transaccionIniciada && SAPMain.oCompany.InTransaction)
                    SAPMain.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);

                logger.Error("GenerarAjuste: " + ex.Message);
                SAPMain.SBO_Application.StatusBar.SetText(
                    "Error al generar asiento: " + ex.Message + ". Corrija el problema y use el botón 'Reintentar Ajuste'.",
                    BoMessageTime.bmt_Long, BoStatusBarMessageType.smt_Error);
                return false;
            }
            finally
            {
                Utilidades.LiberarCOM(oForm);
                Utilidades.LiberarCOM(oRecordset);
                Utilidades.LiberarCOM(oOP);
            }
        }

        private void CargarDeterminacionCuentasArticulo(SAPbobsCOM.Recordset oRecordset, string codigoArticulo, DateTime fecha)
        {
            SAPbobsCOM.Items oItems = null;
            try
            {
                oItems = (SAPbobsCOM.Items)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems);
                if (!oItems.GetByKey(codigoArticulo))
                    throw new Exception("Artículo no encontrado: " + codigoArticulo);

                string query = string.Format(Consultas.Default.AlmacenEM, oItems.ItemsGroupCode);
                oRecordset.DoQuery(query);
                if (oRecordset.RecordCount == 0)
                    throw new Exception("Almacén de muestra no configurado para el grupo del artículo " + codigoArticulo);

                oRecordset.MoveFirst();
                string almacenCalidadEM = oRecordset.Fields.Item(UISettings.Default.RCD_ALM_CODIGO).Value.ToString();

                query = string.Format(Consultas.Default.CntasArticuloIGN1, fecha.ToString("yyyyMMdd"), codigoArticulo, almacenCalidadEM);
                oRecordset.DoQuery(query);
                if (oRecordset.RecordCount == 0)
                    throw new Exception("Sin determinación de cuentas para el artículo " + codigoArticulo);

                EmisionDoc.cntaBalance = oRecordset.Fields.Item(UISettings.Default.RCD_ART_CUENTABALANCE).Value.ToString();
                EmisionDoc.Tercero = oRecordset.Fields.Item(UISettings.Default.RCD_ART_SN).Value.ToString();

                if (string.IsNullOrEmpty(EmisionDoc.Tercero))
                    throw new Exception("El tercero (SN) no está configurado en la determinación de cuentas del artículo " + codigoArticulo);
            }
            finally
            {
                Utilidades.LiberarCOM(oItems);
            }
        }

        public void AgregarComponentesIU(SAPbouiCOM.ItemEvent pVal, string FormUID, out bool BubbleEvent)
        {
            BubbleEvent = false;
            SAPbouiCOM.Button oButReintento = null;
            try
            {
                SAPbouiCOM.Item oItem = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Add(
                    UISettings.Default.UI_BUTTON_REINTENTO_OIGE, SAPbouiCOM.BoFormItemTypes.it_BUTTON);
                oItem.Top = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item(UISettings.Default.UI_BUTTON_OK_OIGN).Top;
                oItem.Left = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item(UISettings.Default.UI_BUTTON_OK_OIGN).Left
                    + SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item(UISettings.Default.UI_BUTTON_OK_OIGN).Width + 5;
                oItem.Width = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item(UISettings.Default.UI_BUTTON_OK_OIGN).Width + 40;
                oItem.Height = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item(UISettings.Default.UI_BUTTON_OK_OIGN).Height;
                oButReintento = (SAPbouiCOM.Button)oItem.Specific;
                oButReintento.Caption = "Reintentar Ajuste";
                BubbleEvent = true;
            }
            catch (Exception ex)
            {
                logger.Error("AgregarComponentesIU OIGE: " + ex.Message);
                BubbleEvent = false;
            }
            finally
            {
                Utilidades.LiberarCOM(oButReintento);
            }
        }


        public System.Data.DataTable ConvertSAPMatrixToDotNetDataTable(SAPbouiCOM.Matrix oMatrix, bool ColumnHeadersByName = false)
        {
            System.Data.DataTable oDataTableToReturn = new System.Data.DataTable();

            if (oMatrix.RowCount <= 0)
            {
                return new System.Data.DataTable();
            }

            try
            {
                string xmlContent = oMatrix.SerializeAsXML(SAPbouiCOM.BoMatrixXmlSelect.mxs_All);
                System.IO.StringReader xmlSR = new System.IO.StringReader(xmlContent);
                var oXDocument = System.Xml.Linq.XDocument.Load(xmlSR);
                var Columns = oXDocument.Element("Matrix").Element("Rows").Element("Row").Element("Columns").Elements("Column");
                var ColumnDetails = oXDocument.Element("Matrix").Element("ColumnsInfo").Elements("ColumnInfo");

                oDataTableToReturn.TableName = "Matrix";

                if (!ColumnHeadersByName)
                {
                    foreach (var Column in Columns)
                    {
                        string columnName = Column.Element("ID").Value;
                        oDataTableToReturn.Columns.Add(columnName);
                    }
                }
                else
                {
                    foreach (var Column in ColumnDetails)
                    {
                        string columnTitle = Column.Element("Title").Value;
                        string columnUniqueID = Column.Element("UniqueID").Value;
                        oDataTableToReturn.Columns.Add(columnTitle + "(" + columnUniqueID + ")");
                    }
                }

                var Rows = oXDocument.Element("Matrix").Element("Rows").Elements("Row");
                var Names = new List<string>();

                foreach (var Row in Rows)
                {
                    var DTRow = oDataTableToReturn.NewRow();
                    var Cells = Row.Element("Columns").Elements("Column");

                    foreach (var Cell in Cells)
                    {
                        //var ColName = Cell.Element("ID").Value;
                        var ColId = Cell.Element("ID").Value;
                        var ColValue = Cell.Element("Value").Value;
                        var ColName = "";

                        foreach (var Column in ColumnDetails)
                        {
                            string columnUniqueID = Column.Element("UniqueID").Value;
                            string columnTitle = Column.Element("Title").Value;

                            if (ColId.Equals(columnUniqueID))
                            {
                                ColName = columnTitle + "(" + columnUniqueID + ")";
                                break;
                            }
                        }

                        System.Data.DataColumnCollection collColumns = oDataTableToReturn.Columns;

                        if (!ColumnHeadersByName)
                        {
                            if (!collColumns.Contains(ColId))
                            {
                                oDataTableToReturn.Columns.Add(ColId);
                            }

                            DTRow[ColId] = ColValue;
                        }
                        else
                        {
                            if (!collColumns.Contains(ColName))
                            {
                                oDataTableToReturn.Columns.Add(ColName);
                            }

                            DTRow[ColName] = ColValue;
                        }
                    }

                    oDataTableToReturn.Rows.Add(DTRow);
                }
            }
            catch (Exception ex)
            {
                //Trace.WriteLineIf(ots.TraceError, ex.Message);
                //Trace.WriteLineIf(ots.TraceError, ex.StackTrace);
                string methodName = "ConvertSAPMatrixToDotNetDataTable";
                string exceptionPath = "[Error at " + methodName + ": " + ex.Message + "]";
                SAPMain.MensajeError(exceptionPath);
                oDataTableToReturn = new System.Data.DataTable();
            }

            //if (oMatrix != null) { System.Runtime.InteropServices.Marshal.ReleaseComObject(oMatrix); }

            return oDataTableToReturn;
        }

    }
}
