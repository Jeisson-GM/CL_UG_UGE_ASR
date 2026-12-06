using CL_UG_UGE_ASR.Resource;
using EstructuraAddOn.Forms;
using log4net;
using Models;
using SAPbobsCOM;
using SAPbouiCOM;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Utilities;

namespace CL_UG_UGE_ASR.Controller
{
    public class ControllerOWOR
    {
        private static readonly ILog logger = LogManager.GetLogger(typeof(ControllerOWOR));

        public bool EjecutarFlujoMuestreo(string FormUID)
        {
            bool BubbleEvent = true;
            string estado = string.Empty;
            string estadoBD = string.Empty;
            string bandera = string.Empty;
            string banderaBD = string.Empty;
            string query = string.Empty;

            SAPbouiCOM.Form oForm = SAPMain.SBO_Application.Forms.Item(FormUID);
            SAPbobsCOM.Recordset oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            try
            {
                //Obtiene el DocEntr y del documento OF
                int docentryOF = Convert.ToInt32(oForm.DataSources.DBDataSources.Item("OWOR").GetValue("DocEntry", 0)); 

                //Obtiene el estado de la orden de fabricacion del formulario
                estado = ((SAPbouiCOM.ComboBox)oForm.Items.Item(UISettings.Default.UI_CMB_ESTADO_OWOR).Specific).Value.ToString();

                query = string.Format(Consultas.Default.ObtenerEstadoOF, docentryOF);
                oRecordset.DoQuery(query);
                if (oRecordset.RecordCount > 0)
                {
                    estadoBD = oRecordset.Fields.Item(UISettings.Default.RCD_DOC_ESTADO_OWOR).Value.ToString();
                    banderaBD = oRecordset.Fields.Item(UISettings.Default.UI_CMB_BANDERAMUESTREO_OWOR).Value.ToString();
                    //Verifica que el documento se actualice a estado Liberado
                    //Que el valor cambie en ese mismo combobox 'Estado'
                    //Valida que la bandera este en estado 'N', es decir que no se ha ejecuado el proceso de muestreo
                    if (estado.Equals("R") && estado.Equals(estadoBD) && banderaBD.Equals("N"))
                    {
                        //Crea la entrada de mercancia
                        BubbleEvent = CrearDocumentosMuestreo(oForm, docentryOF);
                    }
                    else
                    {
                        return BubbleEvent; 
                    }


                }

                return BubbleEvent;
            }catch(Exception ex)
            {
                BubbleEvent = false;

                return BubbleEvent;

            }

        }
        private bool CrearDocumentosMuestreo(SAPbouiCOM.Form  ofrm, int docentryOP)
        {
            bool BubbleEvent = true;
            ProductionOrders prodOrder = null;
            SAPbobsCOM.Items oItems = null;
            string sql = string.Empty;
            string articuloMuestra = string.Empty;
            string articuloPadre = string.Empty;


            SAPbouiCOM.Form oForm = ofrm;
            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item(UISettings.Default.UI_MTX_CONTENIDO_OWOR).Specific;
            SAPbobsCOM.Recordset oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            try
            {

                //DBDataSource oDBDataSource = oForm.DataSources.DBDataSources.Item("IGE1");
                ////int docentryOP = Convert.ToInt32(oMatrix.GetCellSpecific("92", 1).Value.ToString());
                //int docentryOP = Convert.ToInt32(oDBDataSource.GetValue("BaseEntry", 0));
                //Obtiene el numero de documento de la orden de fabricación del detalle de la emisión                

                string docEntryEM = string.Empty;
                string transIdSM = string.Empty;
                //string codigoArt = string.Empty;
                double cantidadArt = 0;
                string almacenArt = string.Empty;

                // Crear el objeto Orden de Producción
                prodOrder = (ProductionOrders)SAPMain.oCompany.GetBusinessObject(BoObjectTypes.oProductionOrders);

                if (!prodOrder.GetByKey(docentryOP)) throw new Exception("No existe la orden de producción referenciada");
                articuloPadre = prodOrder.ItemNo;
                EmisionDoc.codigoArticulo = articuloPadre;
                bool encontrado = false;

                oItems = SAPMain.oCompany.GetBusinessObject(BoObjectTypes.oItems);
                if (!oItems.GetByKey(articuloPadre)) throw new Exception("Articulo padre no encontrado");
                articuloMuestra = oItems.UserFields.Fields.Item(UISettings.Default.RCD_UDF_ART_MUESTRA_COD).Value.ToString();

                if (string.IsNullOrEmpty(articuloMuestra)) return true;
                //throw new Exception("No se ha seleccionado el articulo de muestra correspondiente a la orden");
                //validar si el articulo de muestra se encuentra en lalista
                System.Data.DataTable oMatrixDT = Utilidades.ConvertSAPMatrixToDotNetDataTable(oMatrix);
                foreach (System.Data.DataRow row in oMatrixDT.Rows)
                {
                    string articuloLineas = row[UISettings.Default.UI_MATRIX_ART_CODIGO_WOR1].ToString();
                    if (articuloLineas.Equals(articuloMuestra))
                    {
                       //codigoArt = articuloLineas;//1
                        string rawVal = row[UISettings.Default.UI_MATRIX_ART_CANTIDADREQ_WOR1].ToString();
                        logger.Info($"[DEBUG] Valor crudo XML cantidad artículo muestra [{articuloLineas}]: [{rawVal}]");
                        cantidadArt = Utilidades.ConvertSAPStringToDouble(rawVal);
                        logger.Info($"[DEBUG] cantidadArt convertida: {cantidadArt}");
                        //cantidadArt = Utilidades.ConvertSAPStringToDouble(row[UISettings.Default.UI_MATRIX_ART_CANTIDAD].ToString());
                        almacenArt = row[UISettings.Default.UI_MATRIX_ART_ALMACEN_WOR1].ToString();
                        encontrado = true;
                        break;
                    }
                }

                //Valida si el articulo de muestra correcto se enceuntra relacionado en la Emisión de Producción (EP)
                if (encontrado)
                {
                    try
                    {
                        //Leer la fecha del recibo de producción para la creación previa de los documentos siguientes
                        string fechaDoc = ((SAPbouiCOM.EditText)oForm.Items.Item(UISettings.Default.UI_EDIT_FECHAOF_OWOR).Specific).Value.ToString();
                        DateTime fechaContOF = DateTime.ParseExact(fechaDoc, "yyyyMMdd", CultureInfo.InvariantCulture);
                        EmisionDoc.fecha = DateTime.ParseExact(fechaDoc, "yyyyMMdd", CultureInfo.InvariantCulture);
                        //int numeroDoc = Convert.ToInt32(((SAPbouiCOM.EditText)oForm.Items.Item(UISettings.Default.UI_EDIT_NUMDOC_OIGN).Specific).Value.ToString());
                        EmisionDoc.numeroDoc = Convert.ToInt32(((SAPbouiCOM.EditText)oForm.Items.Item(UISettings.Default.UI_EDIT_NUMDOC_OWOR).Specific).Value.ToString());
                        //SAPbouiCOM.Column oColumn = oMatrix.Columns.Item(UISettings.Default.UI_EDIT_ARTICULO_COL_IGN1);

                        //validar el grupo de articulos al que pertecene el articulo padre de la Orden de Fabricación
                        int codGrupo = oItems.ItemsGroupCode;//104

                        //Consultar Almacen 
                        sql = string.Format(Consultas.Default.AlmacenEM, codGrupo);
                        //logger.Debug("Consulta series de calidad " + sql);
                        oRecordset.DoQuery(sql);

                        if (oRecordset.RecordCount == 0) throw new Exception("No se han determinado los almacenes para el proceso de muestra 'Entrada de Mercancía'");

                        oRecordset.MoveFirst();
                        string almacenCalidadEM = oRecordset.Fields.Item(UISettings.Default.RCD_ALM_CODIGO).Value.ToString();
                        string almacenCostoPromedio = oRecordset.Fields.Item(UISettings.Default.RCD_ALM_CODIGO_CP).Value.ToString();

                        sql = string.Empty;
                        sql = string.Format(Consultas.Default.CntasArticuloIGN1, fechaContOF.ToString("yyyyMMdd"), articuloPadre, almacenCostoPromedio);
                        //Consulta la determinación de cuentas para obtener la cuenta de existencias
                        //logger.Debug("Consulta cntas " + sql);
                        oRecordset.DoQuery(sql);
                        if (oRecordset.RecordCount == 0) throw new Exception("No fue posible acceder a la parametrización de cuentas del artículo " + articuloPadre);

                        string cntaExistencias = oRecordset.Fields.Item(UISettings.Default.RCD_ART_CUENTAEXISTENCIAS).Value.ToString();
                        EmisionDoc.cntaBalance = oRecordset.Fields.Item(UISettings.Default.RCD_ART_CUENTABALANCE).Value.ToString();
                        //string SNSociedad = oRecordset.Fields.Item(UISettings.Default.RCD_ART_SN).Value.ToString();
                        EmisionDoc.Tercero = oRecordset.Fields.Item(UISettings.Default.RCD_ART_SN).Value.ToString();
                        string costoRaw = oRecordset.Fields.Item(UISettings.Default.RCD_ART_COSTOPROMEDIO).Value?.ToString();
                        double costoArt = Utilidades.ConvertSAPStringToDouble(costoRaw ?? "0");

                        if (costoArt <= 0)
                        {
                            logger.Warn($"[MUESTREO] Artículo de muestra {articuloMuestra} no tiene costo asignado en el almacén {almacenCalidadEM}. No se creará la Entrada de Mercancía.");
                            SAPMain.SBO_Application.StatusBar.SetText(
                                "No existe costo para el artículo de muestra " + articuloMuestra + " en el almacén " + almacenCalidadEM + ". No es posible crear la Entrada de Mercancía.",
                                SAPbouiCOM.BoMessageTime.bmt_Medium,
                                SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                            return true;
                        }

                        docEntryEM = CrearEntradaMercancias(fechaContOF, articuloMuestra, cantidadArt, almacenCalidadEM, costoArt, cntaExistencias);
                        //docEntrySM = CrearEntradaMercancias(fechaContEP, SNSociedad, articuloMuestra, cantidadArt, almacenArt, almacenCalidadEM, costoArt, cntaExistencias, numeroDoc);

                        if (string.IsNullOrEmpty(docEntryEM)) throw new Exception("No se creo el documnto Entrada de Mercancia " + articuloPadre);

                        var campos = new Dictionary<string, string>
                        {
                            { UISettings.Default.RCD_DOC_BANDERA_OWOR, "Y" },
                        };
                        Utilidades.ActualizarCamposUsuario(BoObjectTypes.oProductionOrders, docentryOP, campos);

                        var documentos = new List<(ReferencedObjectTypeEnum, int, string)>
                        {
                            (ReferencedObjectTypeEnum.rot_GoodsReceipt, Convert.ToInt32(docEntryEM), "Entrada de mercancía asociada al flujo de muestreo"),
                        };
                        Utilidades.ActualizarDocumentosReferenciados(BoObjectTypes.oProductionOrders, docentryOP, documentos);
                        SAPMain.SBO_Application.OpenForm((SAPbouiCOM.BoFormObjectEnum)59, "", docEntryEM.ToString());

                    }
                    catch (Exception ex)
                    {
                        BubbleEvent = false;
                        logger.Error("CL_UG_UGE_ASR: " + ex.Message);
                        SAPMain.SBO_Application.SetStatusBarMessage(ex.Message, BoMessageTime.bmt_Medium, true);
                        return BubbleEvent;
                    }
                }
                return BubbleEvent;
            }
            catch (Exception ex)
            {
                SAPMain.MensajeError(ex.Message);
                logger.Error("CL_UG_UGE_ASR: " + ex.Message);
                BubbleEvent = false;
                return BubbleEvent;
            }
            finally
            {
                Utilidades.LiberarCOM(oForm);
                Utilidades.LiberarCOM(oItems);
                Utilidades.LiberarCOM(oMatrix);
                Utilidades.LiberarCOM(oRecordset);
                Utilidades.LiberarCOM(prodOrder);
            }
        }

        public bool EjecutarValidacionMuestreo(string FormUID)
        {
            bool BubbleEvent = true;
            ProductionOrders prodOrder = null;
            SAPbobsCOM.Items oItems = null;
            string sql = string.Empty;

            SAPbouiCOM.Form oForm = SAPMain.SBO_Application.Forms.Item(FormUID);
            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item(UISettings.Default.UI_MTX_CONTENIDO_OWOR).Specific;
            SAPbobsCOM.Recordset oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            try
            {

                // 1. Crear el ChooseFromList
                SAPbouiCOM.ChooseFromListCreationParams oCFLParams = (SAPbouiCOM.ChooseFromListCreationParams)SAPMain.SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_ChooseFromListCreationParams);
                oCFLParams.MultiSelection = false;
                oCFLParams.ObjectType = "2";//"2"; // Por ejemplo, "2" para Business Partners
                oCFLParams.UniqueID = "CFL_BP";

                SAPbouiCOM.ChooseFromList oCFL = oForm.ChooseFromLists.Add(oCFLParams);

                // 2. Vincular el CFL al campo estándar
                SAPbouiCOM.Column oColumn = oMatrix.Columns.Item("U_URG_Lote");
                oColumn.ChooseFromListUID = "CFL_BP";
                oColumn.ChooseFromListAlias = "CardCode"; // Columna que se usará para el resultado

                return BubbleEvent;
            }
            catch (Exception ex)
            {
                SAPMain.MensajeError(ex.Message);
                logger.Error("CL_UG_UGE_ASR: " + ex.Message);
                BubbleEvent = false;
                return BubbleEvent;
            }
            finally
            {
                Utilidades.LiberarCOM(oForm);
                Utilidades.LiberarCOM(oItems);
                Utilidades.LiberarCOM(oMatrix);
                Utilidades.LiberarCOM(oRecordset);
                Utilidades.LiberarCOM(prodOrder);
            }
        }


        /// <summary>
        /// Añadir el boton 'Calcular Cantidad' en el formulario Orden de Producción
        /// </summary>
        /// <param name="pVal">Tipo de evento</param>
        /// <param name="formUID">Identificador del formulario</param>
        public void AgregarComponentesIU(ItemEvent pVal, string FormUID, out bool BubbleEvent)
        {
            BubbleEvent = false;
            SAPbouiCOM.Button oButCalculo = null;

            SAPbouiCOM.Form oForm = SAPMain.SBO_Application.Forms.Item(FormUID);
            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item(UISettings.Default.UI_MTX_CONTENIDO_OWOR).Specific;

            try
            {

                SAPbouiCOM.Item oItem = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Add(UISettings.Default.UI_BUTTON_CALCULOPUREZA_OWOR, BoFormItemTypes.it_BUTTON);
                oItem.Top = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item("2").Top;
                oItem.Left = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item("2").Left + SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item("2").Width + 5;
                oItem.Width = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item("2").Width + 40;
                oItem.Height = SAPMain.SBO_Application.Forms.Item(pVal.FormUID).Items.Item("2").Height;
                oButCalculo = (SAPbouiCOM.Button)oItem.Specific;
                oItem.Visible = true;
                oButCalculo.Caption = "Calculo Pureza";//"Generar AUT/IMPO";

                BubbleEvent = true;
            }
            catch (Exception ex)
            {
                SAPMain.MensajeError(ex.Message);
                logger.Error("CL_UG_UGE_ASR: " + ex.Message);
                BubbleEvent = false;
            }
            finally
            {
                Utilidades.LiberarCOM(oButCalculo);
            }
        }

        public string CrearEntradaMercancias(DateTime fechaDoc, string articulo, double cantidad,  string almacenCalidad, double costoArt, string cuenta)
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
                goodsReceipt.Comments = "Documento creado automáticamente – basado en Emisión de Producción N.º " + EmisionDoc.numeroDoc;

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

        /// <summary>
        /// Añadir el boton 'Calcular Cantidad' en el formulario Orden de Producción
        /// </summary>
        /// <param name="pVal">Tipo de evento</param>
        /// <param name="formUID">Identificador del formulario</param>
        public void CalcularPurezaOrdenDeFabricacion(ItemEvent pVal, string FormUID, out bool BubbleEvent)
        {
            BubbleEvent = false;
            SAPbobsCOM.Items oItems = null;
            SAPbouiCOM.Form oForm = null;
            SAPbouiCOM.Matrix oMatrix = null;
            string automatico = string.Empty;

            SAPbobsCOM.Recordset oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            try
            {
                oItems = (SAPbobsCOM.Items)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems);
                oForm = SAPMain.SBO_Application.Forms.Item(FormUID);
                oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item(UISettings.Default.UI_MTX_CONTENIDO_OWOR).Specific;

                // Ejecutar solo cuando el formulario esté en modo Agregar o Actualizar
                if (oForm.Mode != BoFormMode.fm_ADD_MODE && oForm.Mode != BoFormMode.fm_UPDATE_MODE)return;

                oForm.Freeze(true);

                // Capturar RowCount inicial antes del loop para evitar procesar filas agregadas dinámicamente
                int rowCountInicial = oMatrix.RowCount;
                int filasProcesadas = 0;
                int filasConError = 0;

                logger.Info($"Iniciando cálculo de pureza. Total filas a procesar: {rowCountInicial}");

                // Trabajar directamente con la matriz en lugar de snapshot de DataTable
                // Esto evita problemas de desincronización cuando se agregan líneas durante el proceso
                for (int i = 1; i <= rowCountInicial; i++)
                {
                    try
                    {
                        string articuloLineas = ((SAPbouiCOM.EditText)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_CODIGO_WOR1)
                            .Cells.Item(i).Specific).Value;

                        if (string.IsNullOrEmpty(articuloLineas)) continue;

                        if (oItems.GetByKey(articuloLineas))
                        {
                            int codGrupo = oItems.ItemsGroupCode;

                            if (codGrupo == 101)
                            {
                                string query = string.Format(Consultas.Default.EsConversanteOActivo, articuloLineas);
                                oRecordset.DoQuery(query);

                                if (oRecordset.RecordCount == 0) continue;

                                string lote = ((SAPbouiCOM.EditText)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_LOTE_WOR1)
                                    .Cells.Item(i).Specific).Value;

                                SAPbouiCOM.ComboBox oComboBox = ((SAPbouiCOM.ComboBox)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_CMBAUTOMATICO_WOR1)
                                    .Cells.Item(i).Specific);

                                if (oComboBox.Selected != null && !string.IsNullOrEmpty(oComboBox.Selected.Value))
                                {
                                    automatico = oComboBox.Selected.Value;
                                }
                                else
                                {
                                    continue;
                                }

                                if (!string.IsNullOrEmpty(lote) && automatico == "N")
                                {
                                    string cantidadReqStr = ((SAPbouiCOM.EditText)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_CANTIDADREQ_WOR1)
                                        .Cells.Item(i).Specific).Value;

                                    // Validar que la cantidad no esté vacía
                                    if (string.IsNullOrWhiteSpace(cantidadReqStr))
                                    {
                                        logger.Warn($"Fila {i}: Cantidad requerida vacía para artículo {articuloLineas}, omitiendo procesamiento");
                                        continue;
                                    }

                                    double cntrequerida = Utilidades.ConvertSAPStringToDouble(cantidadReqStr);

                                    string almacenArt = ((SAPbouiCOM.EditText)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_ALMACEN_WOR1)
                                        .Cells.Item(i).Specific).Value;

                                    // Procesar la línea actual y agregar líneas adicionales si es necesario
                                    // rowId ahora es 'i' (índice real actual de la matriz)
                                    ProcesarLineaConPureza(oMatrix, articuloLineas, almacenArt, (decimal)cntrequerida, lote, i);

                                    filasProcesadas++;
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        filasConError++;
                        logger.Error($"Error procesando fila {i}: {ex.Message}");
                        // Continuar con la siguiente fila
                    }
                }

                logger.Info($"Cálculo de pureza finalizado. Filas procesadas: {filasProcesadas}, Errores: {filasConError}, Total inicial: {rowCountInicial}");

                oForm.Freeze(false);
                oMatrix.AutoResizeColumns();
                oForm.Update();

                SAPMain.MensajeExito($"Operación finalizada correctamente. Procesadas: {filasProcesadas}, Errores: {filasConError}");
            }
            catch (Exception ex)
            {
                if (oForm != null)
                {
                    try { oForm.Freeze(false); } catch { }
                }
                SAPMain.MensajeError(ex.Message);
                logger.Error("CalcularPurezaOrdenDeFabricacion: " + ex.Message);
            }
            finally
            {
                Utilidades.LiberarCOM(oItems);
                Utilidades.LiberarCOM(oMatrix);
                Utilidades.LiberarCOM(oForm);
                Utilidades.LiberarCOM(oRecordset);
            }
        }

        /// <summary>
        /// Procesa una línea con cálculo de pureza y agrega líneas adicionales recursivamente si hay cantidad pendiente
        /// </summary>
        private void ProcesarLineaConPureza(SAPbouiCOM.Matrix oMatrix, string articulo, string almacen,
            decimal cantidadRequerida, string lote, int rowId)
        {
            HashSet<string> lotesUsados = new HashSet<string>();
            SAPbobsCOM.Recordset oRecordset = null;

            try
            {
                decimal cantidadPendiente = 0;
                int filaActual = rowId;

                // Agregar el lote inicial a la lista de usados
                lotesUsados.Add(lote);

                // Procesar el primer lote
                DatosLote datosLote = ObtenerDatosLote(articulo, almacen, lote);

                if (datosLote == null)
                {
                    throw new Exception($"No se encontró información del lote {lote} para el artículo {articulo} en el almacén {almacen}");
                }

                cantidadPendiente = ActualizarLineaConPureza(oMatrix, filaActual, datosLote, cantidadRequerida);

                // Si queda cantidad pendiente, buscar lotes adicionales
                int intentos = 0;
                int maxIntentos = 10; // Límite de seguridad para evitar bucles infinitos

                while (cantidadPendiente > 0 && intentos < maxIntentos) // 0.01 como umbral de tolerancia
                {
                    intentos++;

                    // Buscar el siguiente lote disponible (excluyendo los ya usados)
                    string siguienteLote = BuscarSiguienteLoteDisponible(articulo, almacen, lotesUsados, oRecordset);

                    if (string.IsNullOrEmpty(siguienteLote))
                    {
                        // No hay más lotes disponibles
                        logger.Warn($"No hay más lotes disponibles para cubrir {cantidadPendiente} del artículo {articulo}");
                        break;
                    }

                    lotesUsados.Add(siguienteLote);

                    // Determinar en qué fila escribir buscando la última fila válida
                    // Búsqueda inversa para manejar matrices desincronizadas
                    int ultimaFilaValida = 0;
                    bool filaVaciaEncontrada = false;

                    // Buscar hacia atrás desde RowCount para encontrar la última fila con datos
                    for (int i = oMatrix.RowCount; i >= 1; i--)
                    {
                        try
                        {
                            string itemCodeTest = ((SAPbouiCOM.EditText)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_CODIGO_WOR1)
                                .Cells.Item(i).Specific).Value;

                            if (!string.IsNullOrEmpty(itemCodeTest))
                            {
                                // Encontramos la última fila con datos
                                ultimaFilaValida = i;
                                break;
                            }
                            else
                            {
                                // Fila vacía encontrada, podríamos usarla
                                filaVaciaEncontrada = true;
                                ultimaFilaValida = i;
                                break;
                            }
                        }
                        catch
                        {
                            // Si falla al acceder a esta fila, continuar hacia atrás
                            continue;
                        }
                    }

                    // Determinar fila actual
                    if (filaVaciaEncontrada)
                    {
                        // Usar la fila vacía encontrada
                        filaActual = ultimaFilaValida;
                        logger.Debug($"Usando fila vacía existente: {filaActual}");
                    }
                    else
                    {
                        // No hay fila vacía, agregar una nueva después de la última válida
                        try
                        {
                            oMatrix.AddRow();
                            filaActual = ultimaFilaValida + 1;
                            logger.Debug($"Nueva fila agregada: {filaActual}");
                        }
                        catch (Exception ex)
                        {
                            // Si AddRow falla, escribir directamente en la siguiente fila
                            filaActual = ultimaFilaValida + 1;
                            logger.Warn($"AddRow falló: {ex.Message}. Intentando escribir directamente en fila {filaActual}");
                        }
                    }

                    // Llenar datos básicos de la nueva fila
                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_CODIGO_WOR1)
                        .Cells.Item(filaActual).Specific).Value = articulo;
                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_CANTIDADREQ_WOR1)
                        .Cells.Item(filaActual).Specific).Value = Utilidades.ConvertDoubleToSAPString((double)cantidadPendiente);


                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_ALMACEN_WOR1)
                        .Cells.Item(filaActual).Specific).Value = almacen;
                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_LOTE_WOR1)
                        .Cells.Item(filaActual).Specific).Value = siguienteLote;

                    // Obtener datos del nuevo lote y actualizar
                    datosLote = ObtenerDatosLote(articulo, almacen, siguienteLote);

                    if (datosLote != null)
                    {
                        cantidadPendiente = ActualizarLineaConPureza(oMatrix, filaActual, datosLote, cantidadPendiente);
                    }
                    else
                    {
                        logger.Warn($"No se pudo obtener datos del lote {siguienteLote}");
                        break;
                    }
                }

                if (intentos >= maxIntentos)
                {
                    logger.Warn($"Se alcanzó el límite de intentos ({maxIntentos}) al procesar el artículo {articulo}");
                }
            }
            catch (Exception ex)
            {
                logger.Error($"ProcesarLineaConPureza: {ex.Message}");
                throw;
            }
            finally
            {
                Utilidades.LiberarCOM(oRecordset);
            }
        }

        /// <summary>
        /// Obtiene los datos de un lote específico
        /// </summary>
        private DatosLote ObtenerDatosLote(string articulo, string almacen, string lote)
        {
            SAPbobsCOM.Recordset oRecordset = null;

            try
            {
                oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                string query = string.Format(Consultas.Default.ObtenerLotesVencimiento_Lote, articulo, almacen, lote);
                oRecordset.DoQuery(query);

                if (oRecordset.RecordCount > 0)
                {
                    return new DatosLote
                    {
                        Lote = lote,
                        CantidadDisponible = Convert.ToDecimal(oRecordset.Fields.Item(UISettings.Default.RCD_LOTE_CNTDISPONIBLE).Value),
                        Pureza = Convert.ToDecimal(oRecordset.Fields.Item(UISettings.Default.RCD_LOTE_PRCNTPUREZA).Value)
                    };
                }

                return null;
            }
            finally
            {
                Utilidades.LiberarCOM(oRecordset);
            }
        }

        /// <summary>
        /// Busca el siguiente lote disponible excluyendo los ya usados
        /// </summary>
        private string BuscarSiguienteLoteDisponible(string articulo, string almacen, HashSet<string> lotesUsados,
            SAPbobsCOM.Recordset oRecordset)
        {
            if (oRecordset == null)
            {
                oRecordset = (SAPbobsCOM.Recordset)SAPMain.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            }

            try
            {
                // Construir la lista de lotes excluidos correctamente
                string lotesExcluidos = string.Join(",", lotesUsados.Select(l => $"'{l}'"));

                string query = string.Format(Consultas.Default.ObtenerLotesVencimiento, articulo, almacen, lotesExcluidos);
                oRecordset.DoQuery(query);

                if (oRecordset.RecordCount > 0)
                {
                    return oRecordset.Fields.Item(UISettings.Default.RCD_LOTE_CODIGO).Value.ToString();
                }

                return null;
            }
            catch (Exception ex)
            {
                logger.Error($"BuscarSiguienteLoteDisponible: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Actualiza una línea de la matriz con los cálculos de pureza y retorna la cantidad pendiente
        /// </summary>
        private decimal ActualizarLineaConPureza(SAPbouiCOM.Matrix oMatrix, int rowId, DatosLote datos, decimal cantidadRequerida)
        {
            try
            {
                // Leer el valor original de la columna 14 (Cantidad Requerida)
                string cantidadTeoricaOriginalStr = ((SAPbouiCOM.EditText)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_CANTIDADREQ_WOR1)
                    .Cells.Item(rowId).Specific).Value;

                decimal cntLotePureza = Math.Round((datos.CantidadDisponible * (datos.Pureza / 100)), 2);
                decimal cntCalculada = Math.Round(
                    cantidadRequerida <= cntLotePureza
                        ? ((cantidadRequerida * 100) / datos.Pureza)
                        : ((cntLotePureza * 100) / datos.Pureza),
                    6);
                decimal cntPendiente = Math.Round(
                    cantidadRequerida > cntLotePureza
                        ? (cantidadRequerida - cntLotePureza)
                        : 0,
                    4);
                decimal cntDisponible = Math.Round(
                    cantidadRequerida <= cntLotePureza
                        ? (datos.CantidadDisponible - cntCalculada)
                        : 0,
                    4);

                // Guardar cantidad teórica original sin modificar el formato (UDF)
                oMatrix.SetCellWithoutValidation(rowId, UISettings.Default.UI_MATRIX_ART_CNTTEORICA_WOR1, cantidadTeoricaOriginalStr);

                // Actualizar campos de usuario (UDF) con SetCellWithoutValidation
                oMatrix.SetCellWithoutValidation(rowId,UISettings.Default.UI_MATRIX_ART_PUREZA_WOR1,datos.Pureza.ToString());
                oMatrix.SetCellWithoutValidation(rowId,UISettings.Default.UI_MATRIX_ART_CNTLOTE_WOR1,Utilidades.ConvertDoubleToSAPString((double)datos.CantidadDisponible));
                oMatrix.SetCellWithoutValidation(rowId,UISettings.Default.UI_MATRIX_ART_CNTLOTEPUREZA_WOR1, cntLotePureza.ToString());
                oMatrix.SetCellWithoutValidation(rowId,UISettings.Default.UI_MATRIX_ART_CNTCALCULADA_WOR1, Utilidades.ConvertDoubleToSAPString((double)cntCalculada));
                oMatrix.SetCellWithoutValidation(rowId,UISettings.Default.UI_MATRIX_ART_CNTPENDIENTE_WOR1, Utilidades.ConvertDoubleToSAPString((double)cntPendiente));

                // Actualizar columna 14 (campo estándar SAP) usando método tradicional .Value
                ((SAPbouiCOM.EditText)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_CANTIDADREQ_WOR1)
                    .Cells.Item(rowId).Specific).Value = Utilidades.ConvertDoubleToSAPString((double)cntCalculada);

                ((SAPbouiCOM.ComboBox)oMatrix.Columns.Item(UISettings.Default.UI_MATRIX_ART_CMBAUTOMATICO_WOR1)
                    .Cells.Item(rowId).Specific).Select("Y", SAPbouiCOM.BoSearchKey.psk_ByValue);

                return cntPendiente;
            }
            catch (Exception ex)
            {
                logger.Error($"ActualizarLineaConPureza fila {rowId}: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Clase auxiliar para almacenar datos del lote
        /// </summary>
        private class DatosLote
        {
            public string Lote { get; set; }
            public decimal CantidadDisponible { get; set; }
            public decimal Pureza { get; set; }
        }

    }
}
