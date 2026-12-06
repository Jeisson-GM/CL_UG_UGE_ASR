using CL_UG_UGE_ASR.Events.ItemEvent;
using CL_UG_UGE_ASR.Resource;
using log4net;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Collections.Generic;
using System.Globalization;
using Models;
using System.Drawing.Drawing2D;
using Utilities;

namespace CL_UG_UGE_ASR.Controller
{
   public class ControllerOIGN
    {
        private static readonly ILog logger = LogManager.GetLogger(typeof(ControllerOIGN));
        public bool CrearDocumentosUI(string FormUID)
        {
            SAPbobsCOM.CompanyService oCmpSrv = null;
            SAPbobsCOM.SeriesService oSeriesService = null;
            SAPbobsCOM.Items oItems = null;
            SAPbobsCOM.ItemGroups oItemGroups = null;
            SAPbobsCOM.SeriesParams oSeriesParams = null;
            bool BubbleEvent = true;

            SAPbouiCOM.Form oForm = SAPMain.SBO_Application.Forms.Item(FormUID);
            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item(UISettings.Default.UI_MTX_CONTENIDO_OIGN).Specific;
            SAPbobsCOM.Recordset oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            try
            {
                // Obtener el objeto de Series de Numeración
                oCmpSrv = SAPMain.oCompany.GetCompanyService();
                oSeriesService = oCmpSrv.GetBusinessService(ServiceTypes.SeriesService);
                oSeriesParams = oSeriesService.GetDataInterface(SeriesServiceDataInterfaces.ssdiSeriesParams);

                //Validación previas a la creación de documentos
                //DocEntry
                int docEntryRP = Convert.ToInt32(oForm.DataSources.DBDataSources.Item(0).GetValue("DocEntry", 0));
                int docNumRP = Convert.ToInt32(oForm.DataSources.DBDataSources.Item(0).GetValue("DocNum", 0));

                //Serie de numeración 'PCALID' en el recibo de producción
                int serieDoc = Convert.ToInt32(((SAPbouiCOM.ComboBox)oForm.Items.Item(UISettings.Default.UI_CMB_SERIE_OIGN).Specific).Value.ToString());
                
                oSeriesParams.Series = serieDoc;
                SAPbobsCOM.Series oSeries = oSeriesService.GetSeries(oSeriesParams);
                //Consultar el nombre de la serie de numeración
                string nombreSerie = oSeries.Name;
                string docCalidad = ((SAPbobsCOM.Field)oSeries.UserFields.Item(UISettings.Default.UI_CMB_SERIECALIDAD_NNM1)).Value.ToString();
                string docEntryRI = string.Empty;
                string docEntrySM = string.Empty;
                string asientoAjuste = string.Empty;
                string asientoAjusteOWOR = string.Empty;
                int docentryOP;
                int numDocOP = 0;

                //Valida si la numeración corresponde a calidad 'Y'
                if (docCalidad.Equals("Y"))
                {
                    try
                    {
                        //Leer la fecha del recibo de producción para la creación previa de los documentos siguientes
                        string fechaDoc = ((SAPbouiCOM.EditText)oForm.Items.Item(UISettings.Default.UI_EDIT_FECHA_OIGN).Specific).Value.ToString();
                        DateTime fechaContRP = DateTime.ParseExact(fechaDoc, "yyyyMMdd", CultureInfo.InvariantCulture);
                        int numeroDoc = Convert.ToInt32(((SAPbouiCOM.EditText)oForm.Items.Item(UISettings.Default.UI_EDIT_NUMDOC_OIGN).Specific).Value.ToString());
                        //Leer matriz detalle del recibo de producción
                        SAPbouiCOM.DBDataSource oDBDataSource = oForm.DataSources.DBDataSources.Item(UISettings.Default.DBDATASOURCES_IGN1);
                        //SAPbouiCOM.Column oColumn = oMatrix.Columns.Item(UISettings.Default.UI_EDIT_ARTICULO_COL_IGN1);

                        if (oMatrix.RowCount == 0) throw new Exception("La matriz no tiene filas.");

                        // Obtener el valor de la columna en la primera fila (fila 0)
                        string codigoArt = oDBDataSource.GetValue(UISettings.Default.DBDATASOURCES_ARTICULO_COL, 0).ToString();
                        double cantidadArt = Utilidades.ConvertSAPStringToDouble(oDBDataSource.GetValue(UISettings.Default.DBDATASOURCES_CANTIDAD_COL, 0).ToString());
                        string almacenArt = oDBDataSource.GetValue(UISettings.Default.DBDATASOURCES_ALMACEN_COL, 0).ToString();
                        double precioArtRP = Utilidades.ConvertSAPStringToDouble(oDBDataSource.GetValue(UISettings.Default.DBDATASOURCES_PRECIO_COL, 0).ToString());
                        //string cellValue = oColumn.Cells.Item(oMatrix.RowCount-1).Specific.Value.ToString();
                        // Asignar el valor a una variable de tipo string

                        oItems = SAPMain.oCompany.GetBusinessObject(BoObjectTypes.oItems);
                        oItemGroups = SAPMain.oCompany.GetBusinessObject(BoObjectTypes.oItemGroups);
                        if (oItems.GetByKey(codigoArt))
                        {
                            int codGrupo = oItems.ItemsGroupCode;//104
                            if (oItemGroups.GetByKey(codGrupo))
                            {
                                //if (codGrupo == 101 || codGrupo == 102 || codGrupo == 103)
                                //Se modifa la validación para comparar con el nombre del grupo y no con el codigo interno
                                if (oItemGroups.GroupName.ToUpper().Equals("MATERIA PRIMA") || oItemGroups.GroupName.ToUpper().Equals("MATERIAL ENVASE")
                                    || oItemGroups.GroupName.ToUpper().Equals("MATERIAL EMPAQUE"))
                                {
                                    string sql = string.Format(Consultas.Default.CntasArticuloIGN1, fechaContRP.ToString("yyyyMMdd"), codigoArt, almacenArt);
                                    //Consulta la determinación de cuentas para obtener la cuenta de existencias
                                    //logger.Debug("Consulta cntas " + sql);
                                    oRecordset.DoQuery(sql);
                                    if (oRecordset.RecordCount == 0) throw new Exception("No fue posible acceder a la parametrización de cuentas del artículo " + codigoArt);

                                    string cntaExistencias = oRecordset.Fields.Item(UISettings.Default.RCD_ART_CUENTAEXISTENCIAS).Value.ToString();
                                    string cntaBalance = oRecordset.Fields.Item(UISettings.Default.RCD_ART_CUENTABALANCE).Value.ToString();
                                    string grupoArt = oRecordset.Fields.Item(UISettings.Default.RCD_ART_GRUPO).Value.ToString();
                                    string SNSociedad = oRecordset.Fields.Item(UISettings.Default.RCD_ART_SN).Value.ToString();

                                    //Consultar series de callidad (Salida de Mercancia y RevalioRevalorizacionInvzación de Inventario)
                                    sql = string.Empty;
                                    sql = string.Format(Consultas.Default.SeriesCalidad, grupoArt);
                                    //logger.Debug("Consulta series de calidad " + sql);
                                    oRecordset.DoQuery(sql);

                                    if (oRecordset.RecordCount < 2) throw new Exception("No se han determinado las series de calidad para los documentos 'Salida de Mercancía' y/o 'RevaloRevalorizacionInvzación de Inventario'");

                                    oRecordset.MoveFirst();
                                    int serieSM = Convert.ToInt32(oRecordset.Fields.Item(UISettings.Default.RCD_ALM_SERIE).Value.ToString());
                                    string almacenSM = oRecordset.Fields.Item(UISettings.Default.RCD_ALM_CODIGO).Value.ToString();

                                    oRecordset.MoveNext();

                                    int serieRI = Convert.ToInt32(oRecordset.Fields.Item(UISettings.Default.RCD_ALM_SERIE).Value.ToString());
                                    string almacenRI = oRecordset.Fields.Item(UISettings.Default.RCD_ALM_CODIGO).Value.ToString();

                                    //Obtener almacén de costo promedio (CP)
                                    sql = string.Format(Consultas.Default.AlmacenEM, codGrupo);
                                    oRecordset.DoQuery(sql);
                                    if (oRecordset.RecordCount == 0) throw new Exception("No se ha determinado el almacén CP para el grupo " + codGrupo);
                                    string almacenCP = oRecordset.Fields.Item(UISettings.Default.RCD_ALM_CODIGO_CP).Value.ToString();

                                    //conusltar lotes
                                    List<Models.Lote> lotes = new List<Models.Lote>();
                                    sql = string.Empty;
                                    sql = string.Format(Consultas.Default.ConsultarLotesRP, docEntryRP, codigoArt);
                                    //logger.Debug("Consulta lotes: " + sql);
                                    oRecordset.DoQuery(sql);


                                    if (oRecordset.RecordCount > 0)
                                    {
                                        oRecordset.MoveFirst();
                                        while (!oRecordset.EoF)
                                        {
                                            double cantLote = Convert.ToDouble(oRecordset.Fields.Item(UISettings.Default.RCD_RP_LOTES_CANT).Value);
                                            logger.Info("LOTES - articulo: " + oRecordset.Fields.Item(UISettings.Default.RCD_RP_LOTES_ART).Value.ToString() + "\nLote: " + oRecordset.Fields.Item(UISettings.Default.RCD_RP_LOTES_COD).Value.ToString() + "\nCantidad : " + cantLote);
                                            Lote lte = new Lote
                                            {
                                                codigoArt = oRecordset.Fields.Item(UISettings.Default.RCD_RP_LOTES_ART).Value.ToString(),
                                                codigo = oRecordset.Fields.Item(UISettings.Default.RCD_RP_LOTES_COD).Value.ToString(),
                                                cantidad = cantLote
                                            };

                                            lotes.Add(lte);
                                            oRecordset.MoveNext();
                                        }
                                    }

                                    if (SAPMain.oCompany.InTransaction)
                                    {
                                        throw new Exception("[CL_UG_UGE_ASR] - [Ya hay una transacción activa.]");
                                    }
                                    else
                                    {
                                        try
                                        {
                                            SAPMain.oCompany.StartTransaction();

                                        }
                                        catch (Exception ex)
                                        {
                                            //Business.escribirLog("[MovimientoTecerceros - 001] - [No se pudo iniciar una nueva transacción: " + ex.Message + "]");
                                            throw new Exception("[CL_UG_UGE_ASR - 001] - [No se pudo iniciar una nueva transacción.]");
                                        }
                                    }

                                    try
                                    {
                                        //Consultar Orden de Producción
                                        docentryOP = ConsultarOP(docEntryRP);

                                        //Verificar si el proceso de calidad ya fue ejecutado (reintento previo exitoso)
                                        SAPbobsCOM.ProductionOrders oPOCheck = (SAPbobsCOM.ProductionOrders)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oProductionOrders);
                                        try
                                        {
                                            if (oPOCheck.GetByKey(docentryOP))
                                            {
                                                // Leer DocumentNumber aquí aprovechando el objeto ya cargado
                                                // para usarlo en el asiento de ajuste de la OWOR más adelante
                                                numDocOP = oPOCheck.DocumentNumber;
                                                try
                                                {
                                                    string flagCalidad = oPOCheck.UserFields.Fields.Item(UISettings.Default.RCD_DOC_BANDERA_OIGN).Value.ToString();
                                                    if (flagCalidad.Equals("Y"))
                                                    {
                                                        if (SAPMain.oCompany.InTransaction)
                                                            SAPMain.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                                                        SAPMain.SBO_Application.StatusBar.SetText("El proceso de calidad ya fue ejecutado para este documento.", BoMessageTime.bmt_Short, BoStatusBarMessageType.smt_Warning);
                                                        return BubbleEvent;
                                                    }
                                                }
                                                catch { /* UDF aún no existe en OWOR, continuar */ }
                                            }
                                        }
                                        finally { LiberarCOM(oPOCheck); }

                                        //Consultar Cantidad Articulo OP
                                        double cantidadArtOP = ConsultarCantidadArtOP(docentryOP, codigoArt);
                                        //Crear Salida de Mercacia
                                        //transIdSM = CrearSalidaMercancia(serieSM, fechaContRP, SNSociedad, lotes, codigoArt, cantidadArt, almacenSM, cntaExistencias, numeroDoc);
                                        docEntrySM = CrearSalidaMercancia(serieSM, fechaContRP, SNSociedad, lotes, codigoArt, cantidadArtOP, almacenSM, cntaExistencias, numeroDoc);
                                        //Cerrar Orden de Producción
                                        bool cerrarDoc = CerrarOP(docentryOP, fechaContRP);
                                        //Consultar DocTotal Emisión de Producción (OIGE) asociada a la orden de fabricación
                                        double docTotalEP = ConsultarDocTotalEP(docentryOP);
                                        //Crear Revalorización
                                        docEntryRI = CrearRevIventario(serieRI, fechaContRP, SNSociedad, codigoArt, almacenRI, cntaExistencias, numeroDoc, almacenCP, cantidadArt, docTotalEP, cantidadArtOP);
                                        //Poblar EmisionDoc con los datos del OIGN para CrearAsientoAjuste
                                        EmisionDoc.cntaBalance = cntaBalance;
                                        EmisionDoc.Tercero = SNSociedad;
                                        EmisionDoc.numeroDoc = numeroDoc;
                                        //crear asiento de ajuste
                                        asientoAjuste = Utilidades.CrearAsientoAjuste(docEntryRP, docNumRP, "59", codigoArt, fechaContRP);
                                        //Crear asiento de reclasificación basado en el cierre de la Orden de Fabricación
                                        asientoAjusteOWOR = Utilidades.CrearAsientoAjuste(docentryOP, numDocOP, "202", codigoArt, fechaContRP);

                                        if (string.IsNullOrEmpty(docEntrySM) || string.IsNullOrEmpty(docEntryRI) || string.IsNullOrEmpty(docentryOP.ToString()) || string.IsNullOrEmpty(asientoAjuste) || string.IsNullOrEmpty(asientoAjusteOWOR) || !cerrarDoc) throw new Exception("No se han creado los documentos 'Salida de Mercancía' y/o 'RevaloRevalorizacionInvzación de Inventario'");

                                        if (SAPMain.oCompany.InTransaction)
                                        {
                                            //Actualizar flag U_URG_CldSalida en OWOR dentro de la transacción
                                            Utilidades.ActualizarCamposUsuario(BoObjectTypes.oProductionOrders, docentryOP,
                                                new Dictionary<string, string> { { UISettings.Default.RCD_DOC_BANDERA_OIGN, "Y" } });

                                            var documentos = new List<(ReferencedObjectTypeEnum, int, string)>
                                    {
                                        (ReferencedObjectTypeEnum.rot_GoodsIssue,          Convert.ToInt32(docEntrySM),        "Salida de mercancía asociada al flujo de calidad"),
                                        (ReferencedObjectTypeEnum.rot_MaterialRevaluation, Convert.ToInt32(docEntryRI),        "Revalorización de Inventario asociada al flujo de calidad"),
                                        (ReferencedObjectTypeEnum.rot_JournalEntry,        Convert.ToInt32(asientoAjuste),     "Asiento de ajuste (Recibo de producción) asociado al flujo de calidad"),
                                        (ReferencedObjectTypeEnum.rot_JournalEntry,        Convert.ToInt32(asientoAjusteOWOR), "Asiento de ajuste (Orden de fabricación) asociado al flujo de calidad"),
                                    };

                                            Utilidades.ActualizarDocumentosReferenciados(BoObjectTypes.oProductionOrders, docentryOP, documentos);
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        if (SAPMain.oCompany.InTransaction)
                                        {
                                            SAPMain.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                                            SAPMain.SBO_Application.StatusBar.SetText("Error en la Operación ", BoMessageTime.bmt_Medium, BoStatusBarMessageType.smt_Error);
                                        }
                                        throw new Exception("Error en la Operación: " + ex.Message);
                                        //return false;
                                    }

                                    try
                                    {
                                        if (SAPMain.oCompany.InTransaction)
                                        {
                                            SAPMain.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit);
                                            SAPMain.SBO_Application.StatusBar.SetText("Operación Finalizada ", BoMessageTime.bmt_Medium, BoStatusBarMessageType.smt_Success);

                                            SAPMain.SBO_Application.OpenForm((SAPbouiCOM.BoFormObjectEnum)30, "", asientoAjuste.ToString());
                                            //actualizar OP

                                            //Abre el documento creado en SAP B1
                                            //if (!string.IsNullOrEmpty(transIdRI))SAPMain.SBO_Application.OpenForm((SAPbouiCOM.BoFormObjectEnum)162, "", transIdRI);
                                            //if(!string.IsNullOrEmpty(transIdSM))SAPMain.SBO_Application.OpenForm((SAPbouiCOM.BoFormObjectEnum)60, "", transIdSM);
                                        }
                                        else
                                        {
                                            throw new Exception("No se ha iniciado una transacción");
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        if (SAPMain.oCompany.InTransaction)
                                        {
                                            SAPMain.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack);
                                            SAPMain.SBO_Application.StatusBar.SetText("Error en la Operación ", BoMessageTime.bmt_Medium, BoStatusBarMessageType.smt_Error);
                                        }
                                        throw new Exception("[CL_UG_UGE_AR] - [Error al confirmar la transacción: " + ex.Message + "]");
                                    }
                                }
                            }
                        }

                    }
                    catch (Exception ex)
                    {
                        BubbleEvent = false;
                        logger.Error("CL_UG_UGE_ASR: " + ex.Message);
                        SAPMain.SBO_Application.SetStatusBarMessage(ex.Message, BoMessageTime.bmt_Medium,true);
                        return BubbleEvent;
                    }
                }
                return BubbleEvent;
            }
            catch (Exception ex)
            {
                BubbleEvent = false;
                logger.Error("CL_UG_UGE_ASR: " + ex.Message);
                SAPMain.SBO_Application.SetStatusBarMessage(ex.Message, BoMessageTime.bmt_Medium, true);
                return BubbleEvent;
            }
            finally
            {
                LiberarCOM(oCmpSrv);
                LiberarCOM(oSeriesService);
                LiberarCOM(oSeriesParams);
                LiberarCOM(oItems);
                LiberarCOM(oItemGroups);
                LiberarCOM(oForm);
                LiberarCOM(oRecordset);
            }
        }

        public string CrearSalidaMercancia(int serie, DateTime fechaDoc, string codigoSN, List<Lote> lots, string articulo, double cantidad, string almacen, string cuenta, int numeroDoc)
        {
            //string asiento = string.Empty;

            Documents salidaDeMercancia = null;
            string docEntryDoc = string.Empty;

            if (string.IsNullOrEmpty(articulo) || cantidad <= 0 || string.IsNullOrEmpty(almacen) || string.IsNullOrEmpty(cuenta) || lots == null)
            {
                throw new Exception("Los parámetros articulo, cantidad, almacen, cuenta o lote no pueden ser nulos o inválidos.");
            }

            try
            {
                salidaDeMercancia = (Documents)SAPMain.oCompany.GetBusinessObject(BoObjectTypes.oInventoryGenExit);
                if (salidaDeMercancia == null)
                {
                    throw new Exception("No se pudo crear el objeto de salida de mercancía.");
                }

                salidaDeMercancia.Series = serie; // Series del documento
                salidaDeMercancia.DocDate = fechaDoc; // Fecha del documento
                salidaDeMercancia.DocDueDate = fechaDoc; // Fecha de vencimiento
                salidaDeMercancia.TaxDate = fechaDoc; // Fecha de impuestos
                salidaDeMercancia.UserFields.Fields.Item(UISettings.Default.UDF_TERCERO_SM).Value = codigoSN;
                salidaDeMercancia.Comments = "Documento automático por proceso de calidad, basado en el recibo de producción N.º " + numeroDoc; // Comentarios

                // Agregar una línea detalle
                salidaDeMercancia.Lines.ItemCode = articulo; // Código del artículo
                salidaDeMercancia.Lines.Quantity = cantidad; // Cantidad a sacar
                salidaDeMercancia.Lines.AccountCode = cuenta; // cuenta contable
                salidaDeMercancia.Lines.WarehouseCode = almacen; // Almacén de destino (puede ser el mismo)

                if (lots.Count > 0)
                {
                    foreach (var lote in lots)
                    {
                        if (articulo.Equals(lote.codigoArt))
                        {
                            // Especificar el número de lote
                            salidaDeMercancia.Lines.BatchNumbers.BatchNumber = lote.codigo; // Número de lote
                            salidaDeMercancia.Lines.BatchNumbers.Quantity = cantidad; // Cantidad obtenida de la entrada OP
                            //salidaDeMercancia.Lines.BatchNumbers.Quantity = lote.cantidad; // Cantidad asociada al lot                            
                        }
                    }
                }

                // Guardar la transacción
                int result = salidaDeMercancia.Add();
                if (result != 0)
                {
                    int errorCode = SAPMain.oCompany.GetLastErrorCode();
                    string errorDesc = SAPMain.oCompany.GetLastErrorDescription();
                    logger.Error($"Error al crear la salida de mercancía. Código SAP: {errorCode} - Descripción: {errorDesc}");
                    throw new Exception($"Error al crear la salida de mercancía. Código SAP: {errorCode} - {errorDesc}");
                }

                docEntryDoc = SAPMain.oCompany.GetNewObjectKey();

                if (!string.IsNullOrEmpty(docEntryDoc))
                {
                    if (salidaDeMercancia.GetByKey(System.Int32.Parse(docEntryDoc)))
                    {
                        logger.Info("Salida de mercancía creada correctamente " + docEntryDoc);
                        SAPMain.SBO_Application.StatusBar.SetText("Salida de mercancía creada correctamente.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                        //asiento = salidaDeMercancia.TransNum.ToString();
                        //logger.Info("Asiento contable generado (SM): " + asiento);
                    }

                }

                return docEntryDoc;
            }
            catch (Exception ex)
            {
                logger.Error("CrearSalidaMercancia: " + ex.ToString());
                //SAPMain.SBO_Application.SetStatusBarMessage("CrearSalidaMercancia: " + ex.Message);
                throw new Exception("CrearSalidaMercancia: " + ex.Message, ex);
            }
            finally
            {
                LiberarCOM(salidaDeMercancia);
            }
        }

        public string CrearRevIventario(int serie, DateTime fechaDoc, string codigoSN, string articulo, string almacen, string cuenta, int numeroDoc, string almacenCP, double cantidadRP, double docTotalEP, double cantidadOP)
        {
            SAPbobsCOM.MaterialRevaluation oRevalorizacionInv = null;
            SAPbobsCOM.Recordset oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            string docEntryDoc = string.Empty;
            string sql = string.Empty;

            try
            {
                //Obtener AvgPrice del almacén CP
                sql = string.Format(Consultas.Default.CntasArticuloIGN1, fechaDoc.ToString("yyyyMMdd"), articulo, almacenCP);
                oRecordset.DoQuery(sql);
                if (oRecordset.RecordCount == 0) throw new Exception("No fue posible acceder a la parametrización de cuentas del artículo para el almacén CP " + almacenCP);

                double avgPriceCP = Convert.ToDouble(oRecordset.Fields.Item(UISettings.Default.RCD_ART_COSTOPROMEDIO).Value);
                logger.Debug("AvgPrice CP: " + avgPriceCP + " | Cantidad: " + cantidadRP + " | Total EP: " + docTotalEP);

                double nuevoCosto = ((avgPriceCP * cantidadRP) + docTotalEP) / cantidadOP;
                logger.Debug("Nuevo Costo: " + nuevoCosto);

                oRevalorizacionInv = (SAPbobsCOM.MaterialRevaluation)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oMaterialRevaluation);

                oRevalorizacionInv.Series = serie; //Serie del documento
                oRevalorizacionInv.RevalType = "P";//Revalización por cambio de precio
                oRevalorizacionInv.DocDate = fechaDoc; //fecha de contabilización
                oRevalorizacionInv.TaxDate = fechaDoc; //fecha de documento
                oRevalorizacionInv.UserFields.Fields.Item(UISettings.Default.UDF_TERCERO_RI).Value = codigoSN;//Codigo del SN
                oRevalorizacionInv.Comments = "Documento automático por proceso de calidad, basado en el recibo de producción N.º "  + numeroDoc;//Comentario del documento

                oRevalorizacionInv.Lines.ItemCode = articulo;
                oRevalorizacionInv.Lines.WarehouseCode = almacen;
                oRevalorizacionInv.Lines.Price = nuevoCosto;//itm.costoNuevo;
                oRevalorizacionInv.Lines.RevaluationDecrementAccount = cuenta;
                oRevalorizacionInv.Lines.RevaluationIncrementAccount = cuenta;

                int result = oRevalorizacionInv.Add();
                if (result != 0)
                {
                    logger.Error("Error al crear la revalorización de inventario: " + SAPMain.oCompany.GetLastErrorDescription());
                    throw new Exception("Error al crear la revalorización de inventario: " + SAPMain.oCompany.GetLastErrorDescription());
                }
                else
                {
                    docEntryDoc = SAPMain.oCompany.GetNewObjectKey();
                    //Abrir el formulario de la revalorización creada en SAP B1
                    if (!string.IsNullOrEmpty(docEntryDoc)) 
                    {
                        if (oRevalorizacionInv.GetByKey(System.Int32.Parse(docEntryDoc)))
                        {
                            logger.Info("Revalorización de inventario creada correctamente." + docEntryDoc);
                            SAPMain.SBO_Application.StatusBar.SetText("Revalorización de inventario creada correctamente.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                            //asiento = oRevalorizacionInv.TransNum.ToString();
                            //logger.Info("Asiento contable generado (RI): " + asiento);
                        }

                    }

                    
                }
                return docEntryDoc;
            }
            catch (Exception ex)
            {
                logger.Error("CrearRevInventario: " + ex.Message);
                //SAPMain.SBO_Application.SetStatusBarMessage("CrearRevIventario: " + ex.Message);
                throw new Exception("CrearRevInventario: " + ex.Message);
            }
            finally
            {
                LiberarCOM(oRevalorizacionInv);
                LiberarCOM(oRecordset);
            }
        }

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
            catch(Exception ex)
            {
                logger.Error("ConsultarOP: " + ex.Message);
                throw new Exception("ConsultarOP: " + ex.Message);
            }
            finally
            {
                LiberarCOM(oRecordset);
                LiberarCOM(productionOrder);
            }
        }

        private double ConsultarCantidadArtOP(int docentryOP, string articulo)
        {
            SAPbobsCOM.ProductionOrders productionOrder = null;
            double cantidad = 0;

            try
            {
                productionOrder = (SAPbobsCOM.ProductionOrders)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oProductionOrders);//SAPMain.oCompany.GetBusinessObject(BoObjectTypes.oProductionOrders);
                
                if (!productionOrder.GetByKey(docentryOP)) throw new Exception("No se encontro la orden de producción: " + SAPMain.oCompany.GetLastErrorDescription());

                if (productionOrder.ItemNo.Equals(articulo))
                {
                    cantidad = productionOrder.PlannedQuantity;
                }
                return cantidad;

            }
            catch (Exception ex)
            {
                logger.Error("ConsultarCantidadArtOP: " + ex.Message);
                throw new Exception("ConsultarCantidadArtOP: " + ex.Message);
            }
            finally
            {                 
                LiberarCOM(productionOrder);
            }
        }
        /// <summary>
        /// Consulta el DocTotal de la Emisión de Producción (OIGE) asociada a la orden de fabricación indicada.
        /// </summary>
        private double ConsultarDocTotalEP(int docentryOP)
        {
            SAPbobsCOM.Recordset oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            try
            {
                string sql = string.Format(Consultas.Default.DocTotalOIGE, docentryOP);
                oRecordset.DoQuery(sql);

                double total = oRecordset.RecordCount > 0 && oRecordset.Fields.Item(UISettings.Default.RCD_OIGE_DOCTOTAL).Value != null
                    ? Convert.ToDouble(oRecordset.Fields.Item(UISettings.Default.RCD_OIGE_DOCTOTAL).Value)
                    : 0;

                if (total == 0) throw new Exception("No se encontró la emisión de producción (OIGE) para la orden de fabricación DocEntry: " + docentryOP);

                return total;
            }
            catch (Exception ex)
            {
                logger.Error("ConsultarDocTotalEP: " + ex.Message);
                throw new Exception("ConsultarDocTotalEP: " + ex.Message);
            }
            finally
            {
                LiberarCOM(oRecordset);
            }
        }

        public bool CerrarOP(int docentryOP, DateTime fechaCierre)
        {
            SAPbobsCOM.ProductionOrders productionOrder = null;

            try
            {
                productionOrder = (SAPbobsCOM.ProductionOrders)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oProductionOrders);//SAPMain.oCompany.GetBusinessObject(BoObjectTypes.oProductionOrders);

                if (!productionOrder.GetByKey(docentryOP)) throw new Exception("No se encontro la orden de producción: " + SAPMain.oCompany.GetLastErrorDescription());
                //Cerrar la OP
                productionOrder.ProductionOrderStatus = BoProductionOrderStatusEnum.boposClosed;
                productionOrder.ClosingDate = fechaCierre;

                int result = productionOrder.Update();
                if (result != 0)
                {
                    logger.Error("Error al cerrar la Orden de Producción: " + SAPMain.oCompany.GetLastErrorDescription());
                    throw new Exception("Error al cerrar la Orden de Producción: " + SAPMain.oCompany.GetLastErrorDescription());
                }
                logger.Info("Se ha cerrado la orden de producción!");
                return true;
            }
            catch (Exception ex)
            {
                logger.Error("CerrarOP: " + ex.Message);
                throw new Exception("CerrarOP: " + ex.Message);
            }
            finally
            {                 
                LiberarCOM(productionOrder);
            }
        }
        

        public void AgregarComponentesIU(SAPbouiCOM.ItemEvent pVal, string FormUID, out bool BubbleEvent)
        {
            BubbleEvent = false;
            SAPbouiCOM.Button oButReintento = null;
            try
            {
                SAPbouiCOM.Item oItem = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Add(
                    UISettings.Default.UI_BUTTON_REINTENTO_OIGN, SAPbouiCOM.BoFormItemTypes.it_BUTTON);
                oItem.Top = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item(UISettings.Default.UI_BUTTON_OK_OIGN).Top;
                oItem.Left = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item(UISettings.Default.UI_BUTTON_OK_OIGN).Left
                    + SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item(UISettings.Default.UI_BUTTON_OK_OIGN).Width + 5;
                oItem.Width = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item(UISettings.Default.UI_BUTTON_OK_OIGN).Width + 40;
                oItem.Height = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item(UISettings.Default.UI_BUTTON_OK_OIGN).Height;
                oButReintento = (SAPbouiCOM.Button)oItem.Specific;
                oButReintento.Caption = "Reintentar Calidad";
                BubbleEvent = true;
            }
            catch (Exception ex)
            {
                logger.Error("AgregarComponentesIU OIGN: " + ex.Message);
                BubbleEvent = false;
            }
            finally
            {
                LiberarCOM(oButReintento);
            }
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
    }
}
