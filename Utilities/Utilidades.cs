using CL_UG_UGE_ASR;
using CL_UG_UGE_ASR.Controller;
using CL_UG_UGE_ASR.Resource;
using log4net;
using log4net.Repository.Hierarchy;
using Models;
using SAPbobsCOM;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;

namespace Utilities
{
    public class Utilidades
    {
        private static readonly ILog logger = LogManager.GetLogger(typeof(Utilidades));
        public static string ConvertDoubleToSAPString(double value)
        {
            NumberFormatInfo provider = new NumberFormatInfo();
            provider.NumberDecimalSeparator = ".";
            provider.NumberGroupSeparator = "";  // Sin separador de miles para evitar confusión con SAP
            provider.NumberDecimalDigits = 6;

            string retorno = value.ToString("F", provider);

            return retorno;
        }

        public static double ConvertSAPStringToDouble(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                throw new ArgumentException("El valor no puede ser nulo o vacío.", nameof(value));

            string trimmed = value.Trim();

            // SAP B1 retorna en dos formatos según la fuente del dato:
            // · DBDataSource.GetValue()  → Invariant (punto decimal, ej: ".520000", "35.000000")
            // · Matrix XML / EditText UI → es-CO    (coma decimal, ej: "0,35", "1.350,00")
            // La presencia de coma identifica sin ambigüedad el formato es-CO.
            // Sin coma, se asume Invariant (el punto es el decimal, nunca miles en valores SDK brutos).
            CultureInfo culture = trimmed.Contains(",")
                ? CultureInfo.GetCultureInfo("es-CO")
                : CultureInfo.InvariantCulture;

            return double.Parse(trimmed, NumberStyles.Any, culture);
        }

        public static void LiberarCOM(Object Obj)
        {
            try
            {
                if (Obj != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(Obj);
                    Obj = null;
                }
                GC.Collect();
            }
            catch { }
        }

        public static System.Data.DataTable ConvertSAPMatrixToDotNetDataTable(SAPbouiCOM.Matrix oMatrix, bool ColumnHeadersByName = false)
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

        public static string CrearAsientoAjuste(int docEntryDoc, int numeroDoc, string tipoDoc, string codigoArt, DateTime fechaDoc)
        {
            string transid = string.Empty;
            string query = string.Empty;
            string nombreDoc = string.Empty;
            string contrapartida = string.Empty;
            SAPbobsCOM.JournalEntries oJE = null;
            SAPbobsCOM.Recordset oRecordset = null;
            double montoTotal = 0;
            int iError = 0;



            try
            {
                //instancair documentos
                switch (tipoDoc)
                {
                    case "60":  
                        nombreDoc = "Emisión"; 
                        break;
                    
                    
                    case "202": 
                        nombreDoc = "Orden";   
                        break;
                    
                    default:
                        nombreDoc = "Recibo";  
                        break;
                }


                oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                oJE = (SAPbobsCOM.JournalEntries)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oJournalEntries);

                query = string.Format(Consultas.Default.CuentaAjusteEP, codigoArt);

                oRecordset.DoQuery(query);
                oRecordset.MoveFirst();
                string cntaAjuste = oRecordset.Fields.Item(UISettings.Default.RCD_ART_AJUSTECUENTA).Value;

                //instanciar la creación del asiento contable para efectual el ajuste
                oJE.Reference = EmisionDoc.numeroDoc.ToString();
                //E.TransactionCode = "IMVG";
                oJE.DueDate = fechaDoc;
                oJE.TaxDate = fechaDoc;
                oJE.ReferenceDate = fechaDoc;
                oJE.Memo = "Con base en el documento " + nombreDoc + " de producción N.º " + numeroDoc;

                LiberarCOM(oRecordset);
                oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                query = string.Empty;
                query = string.Format(Consultas.Default.LineasAjusteEP, docEntryDoc, tipoDoc, EmisionDoc.cntaBalance);
                oRecordset.DoQuery(query);
                oRecordset.MoveFirst();
                while (!oRecordset.EoF)
                {
                    //Agregar las lineas
                    oJE.Lines.AccountCode = EmisionDoc.cntaBalance;
                    double monto = Convert.ToDouble(oRecordset.Fields.Item("Monto").Value);
                    montoTotal += monto;
                    if (oRecordset.Fields.Item("Movimiento").Value == "D")
                    {
                        oJE.Lines.Credit = monto; //Movimiento EP
                        contrapartida = "D";
                    }
                    else
                    {
                        oJE.Lines.Debit = monto; //Movimiento EP
                        contrapartida = "C";
                    }
                    oJE.Lines.UserFields.Fields.Item("U_SCL_CodeSN").Value = EmisionDoc.Tercero;
                    oJE.Lines.Add();
                    oRecordset.MoveNext();
                }
                //Generar contrapartida
                oJE.Lines.AccountCode = cntaAjuste;
                if (contrapartida.Equals("D"))
                {
                    oJE.Lines.Debit = montoTotal; //Movimiento EP
                }
                else
                {
                    oJE.Lines.Credit = montoTotal; //Movimiento EP
                }
                oJE.Lines.UserFields.Fields.Item("U_SCL_CodeSN").Value = EmisionDoc.Tercero;
                oJE.Lines.Add();

                iError = oJE.Add();
                if (iError != 0)
                {
                    string errorMessage = SAPMain.oCompany.GetLastErrorDescription();
                    logger.Info("Error al crear asiento: " + errorMessage);
                    throw new Exception("Error en la Operación: " + errorMessage);
                }
                transid = SAPMain.oCompany.GetNewObjectKey();
                logger.Info("Asiento de ajuste creado satisfactoriamente, N.o " + transid);

                return transid;
            }
            catch (Exception ex)
            {
                logger.Error("CrearAsientoAjuste: " + ex.Message);
                throw new Exception("CrearAsientoAjuste: " + ex.Message);
            }
            finally
            {
                LiberarCOM(oJE);
                LiberarCOM(oRecordset);
            }
        }

        public static bool ActualizarCamposUsuario(
            SAPbobsCOM.BoObjectTypes tipoObjeto, int docEntry, Dictionary<string, string> camposUsuario)
        {
            dynamic doc = null;
            try
            {
                doc = SAPMain.oCompany.GetBusinessObject(tipoObjeto);

                if (!doc.GetByKey(docEntry))
                    throw new Exception($"No se encontró el documento DocEntry {docEntry} " +
                                        $"para el tipo de objeto {tipoObjeto}.");

                foreach (var campo in camposUsuario)
                    doc.UserFields.Fields.Item(campo.Key).Value = campo.Value;

                if (doc.Update() != 0)
                {
                    string error = SAPMain.oCompany.GetLastErrorDescription();
                    logger.Error($"ActualizarCamposUsuario: {error}");
                    throw new Exception($"Error al actualizar campos de usuario: {error}");
                }

                logger.Info($"Documento tipo {tipoObjeto}, DocEntry {docEntry} actualizado correctamente.");
                return true;
            }
            catch (Exception ex)
            {
                logger.Error($"ActualizarCamposUsuario: {ex.Message}");
                throw new Exception($"ActualizarCamposUsuario: {ex.Message}");
            }
            finally
            {
                LiberarCOM(doc);
            }
        }

        public static bool ActualizarDocumentosReferenciados(SAPbobsCOM.BoObjectTypes tipoObjeto, int docEntryOrdenProduccion, List<(ReferencedObjectTypeEnum TipoDocumentoReferencia, int DocEntryReferencia, string Observacion)> documentosReferenciados)
        {
            SAPbobsCOM.ProductionOrders documento = (SAPbobsCOM.ProductionOrders)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oProductionOrders);
            //dynamic documento = null;

            try
            {
                switch (tipoObjeto)
                {
                    case BoObjectTypes.oProductionOrders:

                        documento = (SAPbobsCOM.ProductionOrders)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oProductionOrders);
                        break;

                    case BoObjectTypes.oInventoryGenExit:
                        //doc = (SAPbobsCOM.Documents)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInventoryGenExit);
                        break;

                }

                if (!documento.GetByKey(docEntryOrdenProduccion))
                    throw new Exception($"No se encontró la orden de producción con DocEntry {docEntryOrdenProduccion}");

                int valorLinea = 0;
                //bool primeraReferencia = true;
                // Agrega documentos referenciados
                int numReferenciasExistentes = documento.DocumentReferences.Count;
                foreach (var doc in documentosReferenciados)
                {
                    int numRef = documento.DocumentReferences.Count-1;
                    documento.DocumentReferences.SetCurrentLine(numRef);
                    valorLinea = documento.DocumentReferences.ReferencedDocNumber;

                    if (valorLinea != 0)//&& numRef == 0
                    {
                        // Si ya hay referencias, hay que hacer Add() antes de empezar a agregar para no sobrescribir
                        documento.DocumentReferences.Add();
                    }

                    documento.DocumentReferences.ReferencedObjectType = doc.TipoDocumentoReferencia;
                    documento.DocumentReferences.ReferencedDocEntry = Convert.ToInt32(doc.DocEntryReferencia);
                    //documento.DocumentReferences.IssueDate = DateTime.Today;
                    documento.DocumentReferences.Remark = doc.Observacion ?? string.Empty;
                    //// Si no había ninguna referencia, entonces se debe usar Add() después de establecer los valores
                    documento.DocumentReferences.Add();
                    //if (valorLinea == 0 || numRef != 0)
                    //{
                    //    documento.DocumentReferences.Add();
                    //}
                }

                // Actualiza la orden de producción
                if (documento.Update() != 0)
                {
                    string error = SAPMain.oCompany.GetLastErrorDescription();
                    logger.Error($"Error al actualizar documentos referenciados de la orden de producción: {error}");
                    SAPMain.SBO_Application.SetStatusBarMessage($"Error al actualizar documentos referenciados: {error}");
                    throw new Exception($"Error al actualizar documentos referenciados: {error}");
                }

                logger.Info($"Documentos referenciados agregados a la orden de producción DocEntry {docEntryOrdenProduccion}.");
                SAPMain.SBO_Application.StatusBar.SetText($"Documentos referenciados actualizados correctamente.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);

                return true;
            }
            catch (Exception ex)
            {
                logger.Error($"ActualizarDocumentosReferenciadosOrdenProduccion: {ex.Message}");
                throw new Exception($"ActualizarDocumentosReferenciadosOrdenProduccion: {ex.Message}");
            }
            finally
            {
                LiberarCOM(documento);
            }
        }
    }
}
