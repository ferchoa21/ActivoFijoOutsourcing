using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data.Odbc;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data;
using System.IO;
using System.Reflection;
using System.Security.Authentication;
using SAPbobsCOM;
using SAPbouiCOM;
using static System.Windows.Forms.AxHost;
using System.Diagnostics.Contracts;
using System.Collections;
using System.Security.Cryptography;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;

namespace ActivoFijoOutsourcing
{
    internal class Program
    {
        #region Parametros

        static OdbcConnection sap_company_odbc = null;

        const string configurationSection = "appSettings";

        //const string tipoDocAnulador_NC = "NC";
        //const string tipoDocAnulador_FP = "FP";

        const string vAssetClass = "35";
        const string vAssetGroup = "OUT001";
        const int vLocation = 1;
        const string vAttrProv = "SIGLO21";
        static string vExternalDataBaseName = "";//"SIGLO21EXTDES";

        const string ErrorFileName = "ErrorAFOutsourcing";
        const string ErrorFolderName = "Error";

        static string Driver;
        static string Servidor;
        static string ServidorOdbc;
        static string BaseDatos;
        static string UsuarioBD;
        static string ContrasenaBD;

        static string EmailRemitente;
        static string ContrasenaRemitente;
        static string HostRemitente;
        static int PuertoRemitente;
        static string Ssl;

        static string NombreRemitente;
        static string Asunto;
        static string RutaImagen;
        #region DIAPI

        static SAPbouiCOM.Application SBO_Application;
        static SAPbobsCOM.Company oCompany = null;

        static string Server = "";
        static string SLDServer = "";
        static string CompanyDB = "";
        static string UserName = "";
        static string Password = "";

        static int DIAPI_error_connect;
        static string DIAPI_mensaje_error;
        #endregion

        #endregion


        #region inicializacionParametros
        static bool Parametros()
        {
            try
            {
                ToggleConfigEncryption(true, configurationSection);

                Driver = ConfigurationManager.AppSettings["Driver"].ToString();
                Servidor = ConfigurationManager.AppSettings["Servidor"].ToString();
                ServidorOdbc = ConfigurationManager.AppSettings["ServidorOdbc"].ToString();
                BaseDatos = ConfigurationManager.AppSettings["BaseDatos"].ToString();
                UsuarioBD = ConfigurationManager.AppSettings["UsuarioBD"].ToString();
                ContrasenaBD = ConfigurationManager.AppSettings["ContrasenaBD"].ToString();

                EmailRemitente = ConfigurationManager.AppSettings["EmailRemitente"].ToString();
                ContrasenaRemitente = ConfigurationManager.AppSettings["ContrasenaRemitente"].ToString();
                HostRemitente = ConfigurationManager.AppSettings["HostRemitente"].ToString();
                PuertoRemitente = int.Parse(ConfigurationManager.AppSettings["PuertoRemitente"].ToString());
                Ssl = ConfigurationManager.AppSettings["Ssl"].ToString(); /* Se agrega parametro 7 marzo 2022*/

                NombreRemitente = ConfigurationManager.AppSettings["NombreRemitente"].ToString();
                Asunto = ConfigurationManager.AppSettings["Asunto"].ToString();
                RutaImagen = ConfigurationManager.AppSettings["RutaImagen"].ToString();

                UserName = ConfigurationManager.AppSettings["UsuarioSAP"].ToString();
                Password = ConfigurationManager.AppSettings["ContrasenaSAP"].ToString();
                SLDServer = ConfigurationManager.AppSettings["SLDServer"].ToString();

                vExternalDataBaseName = ConfigurationManager.AppSettings["BdExterna"].ToString();

                ToggleConfigEncryption(false, configurationSection);

                return true;
            }
            catch (Exception ex)
            {
                Log.grabarLog(ErrorFolderName, ErrorFileName, "Parametros", ex.Message, ex.StackTrace);
                return false;
            }
        }
        #endregion
        static void Main(string[] args)
        {
            Console.WriteLine("SIGLO 21 - Activo Fijo Outsourcing v3.0.0");
            Console.WriteLine("");

            Console.WriteLine("Leyendo parámetros ...");
            Console.WriteLine("");
            string sPath = "";
            try
            {
                string user = System.Security.Principal.WindowsIdentity.GetCurrent().Name;
                //sPath = System.Windows.Forms.Application.StartupPath;
                //string directory = System.IO.Directory.GetParent(System.IO.Directory.GetParent(sPath).ToString()).ToString();

                if (Parametros())
                {
                    Console.WriteLine("Conectado a la base de datos...");
                    Console.WriteLine("");

                    sap_company_odbc = ConectarSAPODBC();


                    if (sap_company_odbc != null)
                    {

                        //string query = "SELECT t0.* ";
                        ////query += " FROM \"SG_VW_OBTAIN_ITEMS_CONTRACT_FIXED_ASSETS\" as t0 "; SG_VW_RETRIEVE_ITEMS_CONTRACT_TO_CREATE_FIXED_ASSETS
                        //query += " FROM \"SG_VW_RETRIEVE_ITEMS_CONTRACT_OUTSOURCING\" as t0 "; 
                        //query += " where t0.ITEMTYPE != 'LM' and t0.FIXED_ASSET_CREATED = 'N' and t0.PROCESAR_AF = 'Y' and t0.IS_MANUAL = 'N' and t0.HAS_NC = 'N' and STATUS NOT IN('EL','IN','FN') ";
                        ////query += " and t0.NUM_CONTRATO in(157, 205) "; //214
                        ////query += " ";
                        ///
                        string query = " SELECT t1.ID as ID_CONTRACT,t1.NUM_CONTRATO,t0.DOCENTRY_INVOICE_SAP,t0.DOCNUM_INVOICE_SAP,t0.ITEM_MODEL as MODELO ";
                        query += ",t0.ITEM_BRAND_ID as MARCA_COD,t0.ITEM_BRAND_NAME as MARCA_NOM,t0.ITEM_TYPE_ID as TIPO_COD,t0.ITEM_TYPE_NAME TIPO_NOM ";
                        query += ",t0.ITEM_CLASS_ID as CLASE_COD,t0.ITEM_CLASS_NAME as CLASE_NOM,t0.ITEM_CODE,t0.ITEM_NAME,t0.SERIAL_DELIVERED";
                        query += ",case when ifnull(t0.\"CODE_FIXED_ASSET\", '-') = '-' then 'N' else 'Y' end as FIXED_ASSET_CREATED ";
                        query += ",t1.CUSTOMER_ID,t1.CUSTOMER_NAME,t1.FINAL_CUSTOMER_NAME,t1.FINAL_CUSTOMER_ADDRESS,t1.FINAL_CUSTOMER_CONTACTNAME ";
                        query += ",t1.TERM_MONTH,t1.START_DATE,t1.FINAL_DATE,t1.CONTRACT_VALUE,t1.CONTRACT_TOTAL,t1.PAYMENT_MONTHLY ";
                        query += ", ifnull(t1.CLASS_AF_CODE,0) as CLASS_AF_ID";
                        query += ", t2.PRICE as LINETOTAL";
                        query += ", t3.\"DocDate\" as DOC_DATE";
                        query += ", t0.ID as ID_TB ";
                        query += "from " + vExternalDataBaseName + ".SG_OSC_CONTRACT_FIXED_ASSETS as t0 ";
                        query += " inner join " + vExternalDataBaseName + ".SG_OSC_CONTRACT as t1 on t0.ID_CONTRACT=t1.ID ";
                        query += " inner join " + vExternalDataBaseName + ".SG_OSC_CONTRACT_ITEMS as t2 on t0.ITEM_CODE= t2.ITEM_CODE and t0.ID_CONTRACT=t2.ID_CONTRACT and t0.ID_TB_ITEM_CONTRACT=t2.ID";
                        query += " inner join OINV as t3 on t0.DOCENTRY_INVOICE_SAP=t3.\"DocEntry\" ";
                        query += " where t0.DELIVERED_TO_CUSTOMER = 'Y' ";
                        query += " and ifnull(t1.PROCESAR_AF, 'N') = 'Y' ";
                        query += " and ifnull(t1.IS_MANUAL, 'N') = 'N' ";
                        query += " and t1.STATUS NOT IN('EL','IN','FN') ";
                        query += " and (case when ifnull(t0.\"CODE_FIXED_ASSET\", '-') = '-' then 'N' else 'Y' end) = 'N'";
                        //query += " and t1.NUM_CONTRATO = 391 ";

                        System.Data.DataTable dt_facturas = null;
                        dt_facturas = LlenarDataTable(query, sap_company_odbc);
                        
                        try
                        {
                            sap_company_odbc.Close();
                        }
                        catch (Exception ex)
                        {
                            Log.grabarLog(ErrorFolderName, ErrorFileName, "sap_company_odbc.Close()", ex.Message, ex.StackTrace);
                        }

                        if (dt_facturas != null)
                        {
                            int sizedt = dt_facturas.Rows.Count;

                            Console.WriteLine("Total AF a crear: " + sizedt);

                            //Console.WriteLine(directory);

                            if (sizedt > 0)
                            {
                                #region instanciar conexion DIAPI
                                oCompany = new SAPbobsCOM.Company();
                                bool exitoconexion = ConectarDIAPI();
                                if (exitoconexion)
                                {
                                    Console.WriteLine("Conexion a DIAPI EXITOSA...");
                                    //CreateFixedAsset(dt_facturas, oCompany);
                                    CreateFixedAsset_v20(dt_facturas, oCompany);
                                }
                                #endregion

                            }
                            else
                            {
                                Console.Write("No hay articulos para crear activo fijo");
                                Log.grabarLog(ErrorFolderName, ErrorFileName, "Main", "No hay articulos para crear activo fijo", "");
                            }
                        }
                        else
                        {
                            Console.Write("dt_facturas is null");
                            Log.grabarLog(ErrorFolderName, ErrorFileName, "Main", "dt_facturas is null", "");
                        }
                    }
                    else
                    {
                        Console.WriteLine("No se pudo establecer la conexión ODBC. Revise la carpeta Logs para más detalle");
                    }
                }
                else
                {
                    Console.WriteLine("Faltan parámetros. Revise el log para más detalles.");
                    Console.WriteLine("");
                }

                
                Console.WriteLine("");
                Console.WriteLine("Finalizando proceso...");

                //Console.ReadKey();
                System.Threading.Thread.Sleep(4000);
            }
            catch (Exception ex)
            {
                Log.grabarLog(ErrorFolderName, ErrorFileName, "Main", sPath + " -- " + ex.Message, ex.StackTrace);
            }
        }

        static bool ToggleConfigEncryption(bool encriptar, string configurationSection)
        {
            try
            {
                // Obtener el archivo de configurarción
                Configuration config = ConfigurationManager.OpenExeConfiguration(Assembly.GetExecutingAssembly().Location);

                // Obtener la sección a usar
                ConfigurationSection section = config.GetSection(configurationSection);

                if (!encriptar)
                    // Quitar encriptación
                    section.SectionInformation.UnprotectSection();
                else
                    // Encriptar la sección
                    section.SectionInformation.ProtectSection("DataProtectionConfigurationProvider");

                // Save the current configuration.
                config.Save();

                return true;
            }
            catch (Exception ex)
            {
                Log.grabarLog(ErrorFolderName, ErrorFileName, "ToggleConfigEncryption", ex.Message, ex.StackTrace);
                return false;
            }
        }

        #region conexion ODBC
        static OdbcConnection ConectarSAPODBC()
        {
            OdbcConnection sap_company_odbc = null;
            string cadena_con_odbc;

            try
            {
                cadena_con_odbc = "Driver={" + Driver + "};ServerNode=" + ServidorOdbc + ";CurrentSchema=" + BaseDatos + ";UID=" + UsuarioBD + ";Pwd=" + ContrasenaBD + "";
                sap_company_odbc = new OdbcConnection(cadena_con_odbc);

                if (sap_company_odbc.State == System.Data.ConnectionState.Closed)
                {
                    sap_company_odbc.Open();
                }

                return sap_company_odbc;
            }
            catch (Exception ex)
            {
                Log.grabarLog(ErrorFolderName, ErrorFileName, "ConectarSAPODBC()", ex.Message, ex.StackTrace);
                Console.WriteLine(ex.Message);
                return null;
            }

        }
        #endregion

        #region conexionDIAPI
        /// <summary>
        /// Desconecta una conexión activa con la base de datos.
        /// </summary>
        static void DesconectarDIAPI()
        {
            if (oCompany != null)
                if (oCompany.Connected)
                    oCompany.Disconnect();
        }

        /// <summary>
        /// Se conecta a la base de datos de la empresa SAP Business One.
        /// </summary>
        /// <returns>Si hubo éxito en la conexión</returns>
        static bool ConectarDIAPI()
        {
            try
            {
                if (oCompany != null)
                {
                    oCompany.Server = "NDB@" + Servidor;
                    oCompany.SLDServer = SLDServer;
                    oCompany.CompanyDB = BaseDatos;
                    oCompany.language = BoSuppLangs.ln_Spanish_La;
                    oCompany.DbServerType = BoDataServerTypes.dst_HANADB;
                    oCompany.UserName = UserName;
                    oCompany.Password = Password;

                    int error_con = oCompany.Connect();

                    if (error_con != 0)
                    {
                        //Console.WriteLine("aqui entra");
                        oCompany.GetLastError(out DIAPI_error_connect, out DIAPI_mensaje_error);
                        return false;
                    }
                    else
                    {

                        return true;
                    }
                }
                else
                {
                    //Console.WriteLine("aqui entra2");
                    return false;
                }
            }
            catch (Exception ex)
            {
                Log.grabarLog(ErrorFolderName, ErrorFileName, "ConectarDIAPI()", ex.Message, ex.StackTrace);
                return false;
            }

        }
        #endregion

        #region llenarUnDataTable
        static System.Data.DataTable LlenarDataTable(string query, OdbcConnection con)
        {
            System.Data.DataTable ds = new System.Data.DataTable();

            try
            {
                using (OdbcCommand cmd = new OdbcCommand(query, con))
                using (OdbcDataAdapter adapter = new OdbcDataAdapter(cmd))
                {
                    adapter.Fill(ds);
                }

                return ds;
            }
            catch (Exception ex)
            {
                Log.grabarLog(ErrorFolderName, ErrorFileName, "LlenarDataTable(string query, OdbcConnection con)", ex.Message, ex.StackTrace);
                return null;
            }
        }
        #endregion

        #region metodo anulacionFacturas
        static void CreateFixedAsset_v20(System.Data.DataTable facturas, SAPbobsCOM.Company oCompany)
        {            

            //RETRIEVE PARAMS
            string sqlParam = "select  ";
            sqlParam += " (select \"U_ValorAlfa\" from \"@SIGLO21_OPAR\" where \"Code\"= 'OUT_AF_CC1') as CC1 ";
            sqlParam += " ,(select \"U_ValorAlfa\" from \"@SIGLO21_OPAR\" where \"Code\"= 'OUT_AF_CC2') as CC2 ";
            sqlParam += " from dummy ";

            SAPbobsCOM.Recordset fRS_PARAM = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            fRS_PARAM.DoQuery(sqlParam);
            string CC1 = fRS_PARAM.Fields.Item("CC1").Value.ToString();
            string CC2 = fRS_PARAM.Fields.Item("CC2").Value.ToString();

            foreach (DataRow rowItem in facturas.Rows)
            {
                try
                {
                    SaveFixedAssets(rowItem, CC1, CC2);
                    /*ID = Convert.ToInt32(rowItem["ID"].ToString().Trim());
                    DocEntry = rowItem["DOCENTRY"].ToString().Trim();
                    Int32 numdocAnulador = Convert.ToInt32(rowItem["NUM_DOC_ANULADOR"].ToString().Trim());
                    Int32 numReconciliacion = Convert.ToInt32(rowItem["NUM_RECONCILIACION"].ToString().Trim());
                    string tipoDocAnulador = rowItem["TIPODOC_ANULAR"].ToString().Trim();

                    string CREAR_DOCANULADOR = rowItem["CREAR_DOCANULADOR"].ToString().Trim();
                    string CREAR_RECONCILIACION = rowItem["CREAR_RECONCILIACION"].ToString().Trim();
                    string HAS_DELIVERY = rowItem["HASDELIVERY"].ToString().Trim();*/
                    /*if (rowItem["GESTIONA_SERIE"].ToString() == "N")
                    {
                        CrearAFArticulosSinSerie(rowItem, CC1, CC2);
                    }
                    else
                    {
                        CrearAFArticulosConSerie(rowItem, CC1, CC2);
                    }*/


                }
                catch (Exception e)
                {
                    Log.grabarLog(ErrorFolderName, ErrorFileName, "CreateFixedAsset", "Error en creación de activos fijos:  " + e.Message, e.StackTrace);
                }
            }

            //return cadenaFact;
        }

        static bool SaveFixedAssets(DataRow rowItem, string CC1, string CC2)
        {
            string DOCENTRY_INVOICE_SAP = rowItem["DOCENTRY_INVOICE_SAP"].ToString();
            string ITEM_CODE = rowItem["ITEM_CODE"].ToString();
            //string LineNum = rowItem["LineNum"].ToString();
            bool ThereIsError = false;

            int id_tb_item = int.Parse(rowItem["ID_TB"].ToString()); 
            /*if (rowItem["ID_TBITEM"].ToString().Length > 0)
            {
                id_tb_item = int.Parse(rowItem["ID_TBITEM"].ToString());
            }*/

            string contract_number = rowItem["ID_CONTRACT"].ToString();
            string NUM_CONTRATO = rowItem["NUM_CONTRATO"].ToString();
            string CLASS_AF_ID = rowItem["CLASS_AF_ID"].ToString();
            if (NUM_CONTRATO == "" || NUM_CONTRATO == "0")
            {
                Log.grabarLog(ErrorFolderName, ErrorFileName, "Guardar AF", "No se pudo crear activo fijo ", "No hay numero de contrato");
                return false;
            }
            if (CLASS_AF_ID == "" || CLASS_AF_ID == "0")
            {
                Log.grabarLog(ErrorFolderName, ErrorFileName, "Guardar AF", "No se pudo crear activo fijo. Contrato " + NUM_CONTRATO, "No hay id de clase de AF");
                //ThereIsError = true;
                return false;
            }

            string TIPO_COD = rowItem["TIPO_COD"].ToString();
            string TIPO_NOM = rowItem["TIPO_NOM"].ToString();

            string CLASE_COD = rowItem["CLASE_COD"].ToString();
            string CLASE_NOM = rowItem["CLASE_NOM"].ToString();

            string itemname = TIPO_NOM + " " + CLASE_NOM + " " + rowItem["CUSTOMER_NAME"].ToString();
            //string ITEM_CODE = rowItem["ITEM_CODE"].ToString();
            string frgnameitem = rowItem["ITEM_NAME"].ToString();
            //atributos
            string canal = rowItem["CUSTOMER_NAME"].ToString();
            string FINAL_CUSTOMER_NAME = rowItem["FINAL_CUSTOMER_NAME"].ToString();
            string FINAL_CUSTOMER_ADDRESS = rowItem["FINAL_CUSTOMER_ADDRESS"].ToString();
            //string DOCENTRY_INVOICE_SAP = rowItem["DOCENTRY_INVOICE_SAP"].ToString();
            string DOCNUM_INVOICE_SAP = rowItem["DOCNUM_INVOICE_SAP"].ToString();
            string MODELO = rowItem["MODELO"].ToString();
            string DOC_DATE = rowItem["DOC_DATE"].ToString();

            string MARCA_COD = rowItem["MARCA_COD"].ToString();
            string MARCA_NOM = rowItem["MARCA_NOM"].ToString();
            string LINETOTAL = rowItem["LINETOTAL"].ToString();

            //--------------ini: creacion del activo fijo y capitalizacion -------------
            bool lets_create_af = true;
            int SequenceItem = 0;

            SAPbobsCOM.Items oItem = (SAPbobsCOM.Items)oCompany.GetBusinessObject(BoObjectTypes.oItems);

            //RETRIEVE SEQUENCE
            string sqlCta = "select ifnull(max(SEQUENCE),0)+1 as NEXTSEQUENCE ";
            sqlCta = sqlCta + " from " + vExternalDataBaseName + ".SG_OSC_CONTRACT_FIXED_ASSETS ";
            sqlCta = sqlCta + " where \"ID_CONTRACT\" = " + contract_number.ToString();
            SAPbobsCOM.Recordset fRS_SEQ = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            fRS_SEQ.DoQuery(sqlCta);
            SequenceItem = int.Parse(fRS_SEQ.Fields.Item("NEXTSEQUENCE").Value.ToString());

            if (SequenceItem <= 0)
            {
                Log.grabarLog(ErrorFolderName, ErrorFileName, "Grabar series", "No se pudo crear activo fijo. Contrato " + NUM_CONTRATO, "No hay siguiente numeracion para codigo de AF");
                //ThereIsError = true;
                return false;
            }

            //string code_fixed_assets = "OUT-" + contract_number + "-" + SequenceItem.ToString().PadLeft(3, '0');
            string code_fixed_assets = "OUT-" + NUM_CONTRATO + "-" + SequenceItem.ToString().PadLeft(3, '0');
            if (code_fixed_assets.Length > 50)
            {
                //code_fixed_assets = code_fixed_assets.Substring(0, 50);
                Log.grabarLog(ErrorFolderName, ErrorFileName, "CreateFixedAsset.add", "No se pudo crear activo fijo. Contrato " + NUM_CONTRATO + ", articulo: " + ITEM_CODE + " " + frgnameitem, "El codigo de AF " + code_fixed_assets + " es mayor a 50 caracteres");
                //ThereIsError = true;
                return false;
                //break;
            }

            string serie = rowItem["SERIAL_DELIVERED"].ToString();
            //int FixedAssetCreated = 0;
         

            //verifico si el af ya esta creado
            string sqlVerifyAFExists = "select count(*) as COUNT_ITEM ";
            sqlVerifyAFExists += " from OITM ";
            sqlVerifyAFExists += " WHERE \"ItemCode\" = '" + code_fixed_assets + "' ";
            sqlVerifyAFExists += " and \"ItemType\" = 'F' ";
            SAPbobsCOM.Recordset FRS_VERIFYEXIST_AF = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            FRS_VERIFYEXIST_AF.DoQuery(sqlVerifyAFExists);
            int COUNT_ITEM = int.Parse(FRS_VERIFYEXIST_AF.Fields.Item("COUNT_ITEM").Value.ToString());

            if (COUNT_ITEM > 0)
            {
                
                //verificar si ya existe la capitalizacion                    
                string sqlVerifyCapitalExists = "select count(*) as COUNT_EXIST ";
                sqlVerifyCapitalExists += " from ACQ1 ";
                sqlVerifyCapitalExists += " WHERE \"ItemCode\" = '" + code_fixed_assets + "' ";

                SAPbobsCOM.Recordset FRS_VERIFYEXIST_CAP = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                FRS_VERIFYEXIST_CAP.DoQuery(sqlVerifyCapitalExists);
                int COUNT_EXIST_CAP = int.Parse(FRS_VERIFYEXIST_CAP.Fields.Item("COUNT_EXIST").Value.ToString());
                //string thereIsCap = "N";
                if (COUNT_EXIST_CAP == 0)
                {
                    string comment = "CAPITALIZACION " + code_fixed_assets;
                    if (comment.Length > 254)
                    {
                        comment = comment.Substring(0, 254);
                    }

                    CreateAssetDocumentCapitalization(code_fixed_assets, double.Parse(LINETOTAL), comment, oCompany, contract_number, SequenceItem, DOCENTRY_INVOICE_SAP, NUM_CONTRATO);
                    //FixedAssetCreated++;


                }
                

                lets_create_af = false;

                /*
                select* from ITM7 where "ItemCode" = 'OUT-142-075'; --tabla de depreciacion
                SELECT* FROM ACQ1 WHERE "ItemCode" = 'OUT-142-075'; --tabla de capitalizacion detalle
                SELECT* FROM OACQ WHERE "DocEntry" = 17803; --tabla de capitalizacion cabecera
                select* from ojdt where "TransId" = 2368638; --tabla de diario de capitalizacion
                select* from jdt1 where "TransId" = 2368638; --tabla de detalle de diario de capitalizacion
             */
            }

            if (lets_create_af)
            {
                if (itemname.Length > 100)
                {
                    itemname = itemname.Substring(0, 100);
                }
                if (frgnameitem.Length > 100)
                {
                    frgnameitem = frgnameitem.Substring(0, 100);
                }
                string codsri = code_fixed_assets;
                if (codsri.Length > 25)
                {
                    codsri = codsri.Substring(0, 25);
                }

                if (serie.Length > 32)
                {
                    serie = serie.Substring(0, 32);
                }

                oItem.ItemCode = code_fixed_assets;
                oItem.ItemName = itemname;
                oItem.ForeignName = frgnameitem;
                oItem.ItemType = ItemTypeEnum.itFixedAssets;
                oItem.ItemClass = ItemClassEnum.itcMaterial;
                oItem.PurchaseItem = BoYesNoEnum.tYES;
                oItem.SalesItem = BoYesNoEnum.tNO;
                oItem.InventoryItem = BoYesNoEnum.tNO;
                oItem.ItemsGroupCode = 1292;
                oItem.WTLiable = BoYesNoEnum.tYES;
                oItem.VatLiable = BoYesNoEnum.tYES;
                oItem.Valid = BoYesNoEnum.tYES;
                oItem.Frozen = BoYesNoEnum.tNO;
                oItem.SalesItemsPerUnit = 1;
                oItem.SalesQtyPerPackUnit = 1;
                oItem.PurchaseItemsPerUnit = 1;
                oItem.PurchaseQtyPerPackUnit = 1;
                oItem.GLMethod = BoGLMethods.glm_WH;
                //oItem.CapitalizationDate = "";

                oItem.AssetSerialNumber = serie;
                oItem.AssetClass = CLASS_AF_ID; //vAssetClass;
                oItem.AssetGroup = vAssetGroup;

                oItem.Location = vLocation;
                oItem.UserFields.Fields.Item("U_CodSRI").Value = codsri;


                if (canal.Length > 100)
                {
                    canal = canal.Substring(0, 100);
                }
                if (FINAL_CUSTOMER_NAME.Length > 100)
                {
                    FINAL_CUSTOMER_NAME = FINAL_CUSTOMER_NAME.Substring(0, 100);
                }
                if (FINAL_CUSTOMER_ADDRESS.Length > 100)
                {
                    FINAL_CUSTOMER_ADDRESS = FINAL_CUSTOMER_ADDRESS.Substring(0, 100);
                }

                if (MODELO.Length > 100)
                {
                    MODELO = MODELO.Substring(0, 100);
                }
                if (MARCA_NOM.Length > 100)
                {
                    MARCA_NOM = MARCA_NOM.Substring(0, 100);
                }
                oItem.AttributeGroups.Attribute1 = frgnameitem;
                oItem.AttributeGroups.Attribute2 = canal;
                oItem.AttributeGroups.Attribute3 = FINAL_CUSTOMER_ADDRESS;
                oItem.AttributeGroups.Attribute4 = FINAL_CUSTOMER_NAME;
                oItem.AttributeGroups.Attribute5 = vAttrProv;
                oItem.AttributeGroups.Attribute6 = DOCNUM_INVOICE_SAP;
                oItem.AttributeGroups.Attribute7 = MARCA_NOM;
                oItem.AttributeGroups.Attribute8 = MODELO;
                oItem.AttributeGroups.Attribute9 = serie;
                if (LINETOTAL != "")
                {
                    oItem.AttributeGroups.Attribute55 = double.Parse(LINETOTAL);
                }
                oItem.AttributeGroups.Attribute43 = DateTime.Parse(DOC_DATE);

                oItem.DistributionRules.ValidFrom = DateTime.Now;
                oItem.DistributionRules.DistributionRule = CC1;
                oItem.DistributionRules.DistributionRule2 = CC2;


                int created = oItem.Add();
                string desError = oCompany.GetLastErrorDescription();
                //SequenceItem = SequenceItem + 1;

                if (created != 0)
                {
                    //cadenaFact.Add(IDoc, erro);
                    Log.grabarLog(ErrorFolderName, ErrorFileName, "CreateFixedAsset.add", "No se pudo crear activo fijo. Contrato " + NUM_CONTRATO + ", articulo: " + ITEM_CODE + " " + frgnameitem, desError);
                    ThereIsError = true;
                    //break;
                }
                else
                {
                    try
                    {
                        Console.WriteLine("Contrato N°" + NUM_CONTRATO + " articulo: " + ITEM_CODE + " " + frgnameitem + ", se creó activo fijo " + code_fixed_assets.ToString());
                        //AQUI ACTUALIZO LA TABLA DE ACTIVO FIJO DE INTRANET

                        /*bool retCreatedItem = RegisterFixedAssetsInOutsourcing(contract_number, code_fixed_assets, DOCENTRY_INVOICE_SAP, DOCNUM_INVOICE_SAP, MODELO, MARCA_COD, MARCA_NOM, TIPO_COD, TIPO_NOM, CLASE_COD, CLASE_NOM
                                , ITEM_CODE, frgnameitem, serie, id_tb_item, SequenceItem, "N");*/
                        string sqlUpdRec = "update " + vExternalDataBaseName + ".SG_OSC_CONTRACT_FIXED_ASSETS set \"CODE_FIXED_ASSET\" = '" + code_fixed_assets + "' ";
                        sqlUpdRec += " , SEQUENCE = " + SequenceItem.ToString();
                        sqlUpdRec += " where \"ID\" = " + id_tb_item.ToString();
                        sqlUpdRec += " and \"ID_CONTRACT\" = " + contract_number.ToString();

                        SAPbobsCOM.Recordset fRS_CTAS = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        fRS_CTAS.DoQuery(sqlUpdRec);

                        string comment = "CAPITALIZACION " + code_fixed_assets;
                        if (comment.Length > 254)
                        {
                            comment = comment.Substring(0, 254);
                        }

                        CreateAssetDocumentCapitalization(code_fixed_assets, double.Parse(LINETOTAL), comment, oCompany
                            , contract_number, SequenceItem, DOCENTRY_INVOICE_SAP, NUM_CONTRATO);
                    }
                    catch (Exception e)
                    {
                        //IsError = "Y";
                        ThereIsError = true;
                        Log.grabarLog(ErrorFolderName, ErrorFileName, "CreateFixedAsset", "Error en CreateAssetDocument:  " + e.Message, e.StackTrace);
                    }

                }
            }




            return ThereIsError;

        }

        static void CreateFixedAsset(System.Data.DataTable facturas, SAPbobsCOM.Company oCompany)
        {

            //Dictionary<int, string> cadenaFact = new Dictionary<int, string>();
            //string error = "N";
            //string NoFact = "";
            //int ID;
            //int SequenceItem = 0;
            //int numDocAnuladorCreado = 0;
            //int numReconciliacionCreada = 0;
            //int objTypeDocAnulador = 0;
            //string DocEntry = "";

            //RETRIEVE PARAMS
            string sqlParam = "select  ";
            sqlParam += " (select \"U_ValorAlfa\" from \"@SIGLO21_OPAR\" where \"Code\"= 'OUT_AF_CC1') as CC1 ";
            sqlParam += " ,(select \"U_ValorAlfa\" from \"@SIGLO21_OPAR\" where \"Code\"= 'OUT_AF_CC2') as CC2 ";
            sqlParam += " from dummy ";

            SAPbobsCOM.Recordset fRS_PARAM = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            fRS_PARAM.DoQuery(sqlParam);
            string CC1 = fRS_PARAM.Fields.Item("CC1").Value.ToString();
            string CC2 = fRS_PARAM.Fields.Item("CC2").Value.ToString();

            foreach (DataRow rowItem in facturas.Rows)
            {
                try
                {
                    /*ID = Convert.ToInt32(rowItem["ID"].ToString().Trim());
                    DocEntry = rowItem["DOCENTRY"].ToString().Trim();
                    Int32 numdocAnulador = Convert.ToInt32(rowItem["NUM_DOC_ANULADOR"].ToString().Trim());
                    Int32 numReconciliacion = Convert.ToInt32(rowItem["NUM_RECONCILIACION"].ToString().Trim());
                    string tipoDocAnulador = rowItem["TIPODOC_ANULAR"].ToString().Trim();

                    string CREAR_DOCANULADOR = rowItem["CREAR_DOCANULADOR"].ToString().Trim();
                    string CREAR_RECONCILIACION = rowItem["CREAR_RECONCILIACION"].ToString().Trim();
                    string HAS_DELIVERY = rowItem["HASDELIVERY"].ToString().Trim();*/
                    if (rowItem["GESTIONA_SERIE"].ToString() == "N")
                    {
                      CrearAFArticulosSinSerie(rowItem, CC1, CC2);
                    }
                    else{
                      CrearAFArticulosConSerie(rowItem, CC1, CC2);
                    }


                }
                catch (Exception e)
                {
                    Log.grabarLog(ErrorFolderName, ErrorFileName, "CreateFixedAsset", "Error en creación de activos fijos:  " + e.Message, e.StackTrace);
                }
            }

            //return cadenaFact;
        }
        static bool CrearAFArticulosConSerie(DataRow rowItem, string CC1, string CC2) {
            string DOCENTRY_INVOICE_SAP = rowItem["DOCENTRY_INVOICE_SAP"].ToString();
            string ITEM_CODE = rowItem["ITEM_CODE"].ToString();
            string LineNum = rowItem["LineNum"].ToString();
            bool ThereIsError = false;

            int id_tb_item = 0;
            if (rowItem["ID_TBITEM"].ToString().Length > 0)
            {
                id_tb_item = int.Parse(rowItem["ID_TBITEM"].ToString());
            }

            string contract_number = rowItem["ID_CONTRACT"].ToString();
            string NUM_CONTRATO = rowItem["NUM_CONTRATO"].ToString();
            string CLASS_AF_ID = rowItem["CLASS_AF_ID"].ToString();
            if (NUM_CONTRATO == "" || NUM_CONTRATO == "0")
            {
                Log.grabarLog(ErrorFolderName, ErrorFileName, "CrearAFArticulosConSerie", "No se pudo crear activo fijo ", "No hay numero de contrato");
                return false;
            }
            if (CLASS_AF_ID == "" || CLASS_AF_ID == "0")
            {
                Log.grabarLog(ErrorFolderName, ErrorFileName, "CrearAFArticulosConSerie", "No se pudo crear activo fijo. Contrato " + NUM_CONTRATO, "No hay id de clase de AF");
                //ThereIsError = true;
                return false;
            }

            string TIPO_COD = rowItem["TIPO_COD"].ToString();
            string TIPO_NOM = rowItem["TIPO_NOM"].ToString();

            string CLASE_COD = rowItem["CLASE_COD"].ToString();
            string CLASE_NOM = rowItem["CLASE_NOM"].ToString();

            string itemname = TIPO_NOM + " " + CLASE_NOM + " " + rowItem["CUSTOMER_NAME"].ToString();
            //string ITEM_CODE = rowItem["ITEM_CODE"].ToString();
            string frgnameitem = rowItem["ITEM_NAME"].ToString();
            //atributos
            string canal = rowItem["CUSTOMER_NAME"].ToString();
            string FINAL_CUSTOMER_NAME = rowItem["FINAL_CUSTOMER_NAME"].ToString();
            string FINAL_CUSTOMER_ADDRESS = rowItem["FINAL_CUSTOMER_ADDRESS"].ToString();
            //string DOCENTRY_INVOICE_SAP = rowItem["DOCENTRY_INVOICE_SAP"].ToString();
            string DOCNUM_INVOICE_SAP = rowItem["DOCNUM_INVOICE_SAP"].ToString();
            string MODELO = rowItem["MODELO"].ToString();
            string DOC_DATE = rowItem["DOC_DATE"].ToString();

            string MARCA_COD = rowItem["MARCA_COD"].ToString();
            string MARCA_NOM = rowItem["MARCA_NOM"].ToString();
            string LINETOTAL = rowItem["LINETOTAL"].ToString();

            //obtengo las series del articulo
            string query_ar = "SELECT t0.* ";
            query_ar += " FROM \"SG_VW_OBTAIN_SERIES_DELIVERY\" as t0 ";
            query_ar += " WHERE t0.DOCENTRY_INVOICE_SAP = " + DOCENTRY_INVOICE_SAP;
            query_ar += " and t0.ITEM_CODE = '" + ITEM_CODE + "'";
            query_ar += " and t0.BASE_LINE = " + LineNum;
            query_ar += " and t0.SERIENUM not in(select a.SERIAL_DELIVERED from " + vExternalDataBaseName + ".SG_OSC_CONTRACT_FIXED_ASSETS as a "; //excluir series ya registradas
            query_ar += " where a.DOCENTRY_INVOICE_SAP = T0.DOCENTRY_INVOICE_SAP AND a.ITEM_CODE = t0.ITEM_CODE and a.ID_TB_ITEM_CONTRACT=" + id_tb_item.ToString();
            query_ar += " )";

            System.Data.DataTable dt_articulos_series = null;
            dt_articulos_series = LlenarDataTable(query_ar, sap_company_odbc);
            //int indSerie = 0;
            int FixedAssetCreated = 0;
            int TotalFixedAsset = 0;
            if (dt_articulos_series != null)
            {
                TotalFixedAsset = dt_articulos_series.Rows.Count;
                foreach (DataRow rowSerie in dt_articulos_series.Rows)
                {
                    bool lets_create_af = true;
                    int SequenceItem = 0;
                    //--------------ini: creacion del activo fijo y capitalizacion -------------
                    SAPbobsCOM.Items oItem = (SAPbobsCOM.Items)oCompany.GetBusinessObject(BoObjectTypes.oItems);

                    //RETRIEVE SEQUENCE
                    string sqlCta = "select ifnull(max(SEQUENCE),0)+1 as NEXTSEQUENCE ";
                    sqlCta = sqlCta + " from " + vExternalDataBaseName + ".SG_OSC_CONTRACT_FIXED_ASSETS ";
                    sqlCta = sqlCta + " where \"ID_CONTRACT\" = " + contract_number.ToString();
                    SAPbobsCOM.Recordset fRS_SEQ = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    fRS_SEQ.DoQuery(sqlCta);
                    SequenceItem = int.Parse(fRS_SEQ.Fields.Item("NEXTSEQUENCE").Value.ToString());

                    if (SequenceItem <= 0)
                    {
                        Log.grabarLog(ErrorFolderName, ErrorFileName, "CrearAFArticulosSinSerie", "No se pudo crear activo fijo. Contrato " + NUM_CONTRATO, "No hay siguiente numeracion para codigo de AF");
                        ThereIsError = true;
                        break;
                    }

                    //string code_fixed_assets = "OUT-" + contract_number + "-" + SequenceItem.ToString().PadLeft(3, '0');
                    string code_fixed_assets = "OUT-" + NUM_CONTRATO + "-" + SequenceItem.ToString().PadLeft(3, '0');
                    if (code_fixed_assets.Length > 50)
                    {
                        //code_fixed_assets = code_fixed_assets.Substring(0, 50);
                        Log.grabarLog(ErrorFolderName, ErrorFileName, "CreateFixedAsset.add", "No se pudo crear activo fijo. Contrato " + NUM_CONTRATO + ", articulo: " + ITEM_CODE + " " + frgnameitem, "El codigo de AF " + code_fixed_assets + " es mayor a 50 caracteres");
                        ThereIsError = true;
                        break;
                    }

                    string serie = rowSerie["SERIENUM"].ToString();

                    //verifico si el af ya esta creado
                    string sqlVerifyAFExists = "select count(*) as COUNT_ITEM ";
                    sqlVerifyAFExists += " from OITM ";
                    sqlVerifyAFExists += " WHERE \"ItemCode\" = '" + code_fixed_assets + "' ";
                    sqlVerifyAFExists += " and \"ItemType\" = 'F' ";
                    SAPbobsCOM.Recordset FRS_VERIFYEXIST_AF = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    FRS_VERIFYEXIST_AF.DoQuery(sqlVerifyAFExists);
                    int COUNT_ITEM = int.Parse(FRS_VERIFYEXIST_AF.Fields.Item("COUNT_ITEM").Value.ToString());
                    if (COUNT_ITEM > 0)
                    {
                        // verifico si el af ya esta creado en tablas del contrato
                        string sqlVerifyAFExistsOut = "select count(*) as COUNT_ITEM ";
                        sqlVerifyAFExistsOut += " from " + vExternalDataBaseName + ".SG_OSC_CONTRACT_FIXED_ASSETS ";
                        sqlVerifyAFExistsOut += " WHERE \"ID_CONTRACT\" = '" + contract_number.ToString() + "' ";
                        sqlVerifyAFExistsOut += " and \"CODE_FIXED_ASSET\" = '" + code_fixed_assets + "' ";
                        SAPbobsCOM.Recordset FRS_VERIFYEXIST_AF_OUT = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        FRS_VERIFYEXIST_AF_OUT.DoQuery(sqlVerifyAFExistsOut);
                        int COUNT_AF = int.Parse(FRS_VERIFYEXIST_AF_OUT.Fields.Item("COUNT_ITEM").Value.ToString());

                        //verificar si ya existe la capitalizacion                    
                        string sqlVerifyCapitalExists = "select count(*) as COUNT_EXIST ";
                        sqlVerifyCapitalExists += " from ACQ1 ";
                        sqlVerifyCapitalExists += " WHERE \"ItemCode\" = '" + code_fixed_assets + "' ";

                        SAPbobsCOM.Recordset FRS_VERIFYEXIST_CAP = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        FRS_VERIFYEXIST_CAP.DoQuery(sqlVerifyCapitalExists);
                        int COUNT_EXIST_CAP = int.Parse(FRS_VERIFYEXIST_CAP.Fields.Item("COUNT_EXIST").Value.ToString());
                        //string thereIsCap = "N";
                        if (COUNT_EXIST_CAP == 0)
                        {
                            bool retCreatedItem = true;
                            if (COUNT_AF == 0)
                            {
                                retCreatedItem = RegisterFixedAssetsInOutsourcing(contract_number, code_fixed_assets, DOCENTRY_INVOICE_SAP, DOCNUM_INVOICE_SAP, MODELO, MARCA_COD, MARCA_NOM, TIPO_COD, TIPO_NOM, CLASE_COD, CLASE_NOM
                                    , ITEM_CODE, frgnameitem, serie, id_tb_item, SequenceItem, "N");
                                
                            }
                            if (retCreatedItem)
                            {
                                string comment = "CAPITALIZACION " + code_fixed_assets;
                                if (comment.Length > 254)
                                {
                                    comment = comment.Substring(0, 254);
                                }

                                CreateAssetDocumentCapitalization(code_fixed_assets, double.Parse(LINETOTAL), comment, oCompany, contract_number, SequenceItem, DOCENTRY_INVOICE_SAP, NUM_CONTRATO);
                                FixedAssetCreated++;
                            }


                        }
                        else {
                            if (COUNT_AF == 0) {
                                bool retCreatedItem = RegisterFixedAssetsInOutsourcing(contract_number, code_fixed_assets, DOCENTRY_INVOICE_SAP, DOCNUM_INVOICE_SAP, MODELO, MARCA_COD, MARCA_NOM, TIPO_COD, TIPO_NOM, CLASE_COD, CLASE_NOM
                                , ITEM_CODE, frgnameitem, serie, id_tb_item, SequenceItem, "Y");

                                if(retCreatedItem)
                                    FixedAssetCreated++;
                            }
                            
                        }

                        lets_create_af = false;

                        /*
                        select* from ITM7 where "ItemCode" = 'OUT-142-075'; --tabla de depreciacion
                        SELECT* FROM ACQ1 WHERE "ItemCode" = 'OUT-142-075'; --tabla de capitalizacion detalle
                        SELECT* FROM OACQ WHERE "DocEntry" = 17803; --tabla de capitalizacion cabecera
                        select* from ojdt where "TransId" = 2368638; --tabla de diario de capitalizacion
                        select* from jdt1 where "TransId" = 2368638; --tabla de detalle de diario de capitalizacion
                     */
                    }



                    if (lets_create_af)
                    {
                        if (itemname.Length > 100)
                        {
                            itemname = itemname.Substring(0, 100);
                        }
                        if (frgnameitem.Length > 100)
                        {
                            frgnameitem = frgnameitem.Substring(0, 100);
                        }
                        string codsri = code_fixed_assets;
                        if (codsri.Length > 25)
                        {
                            codsri = codsri.Substring(0, 25);
                        }

                        if (serie.Length > 32)
                        {
                            serie = serie.Substring(0, 32);
                        }

                        oItem.ItemCode = code_fixed_assets;
                        oItem.ItemName = itemname;
                        oItem.ForeignName = frgnameitem;
                        oItem.ItemType = ItemTypeEnum.itFixedAssets;
                        oItem.ItemClass = ItemClassEnum.itcMaterial;
                        oItem.PurchaseItem = BoYesNoEnum.tYES;
                        oItem.SalesItem = BoYesNoEnum.tNO;
                        oItem.InventoryItem = BoYesNoEnum.tNO;
                        oItem.ItemsGroupCode = 1292;
                        oItem.WTLiable = BoYesNoEnum.tYES;
                        oItem.VatLiable = BoYesNoEnum.tYES;
                        oItem.Valid = BoYesNoEnum.tYES;
                        oItem.Frozen = BoYesNoEnum.tNO;
                        oItem.SalesItemsPerUnit = 1;
                        oItem.SalesQtyPerPackUnit = 1;
                        oItem.PurchaseItemsPerUnit = 1;
                        oItem.PurchaseQtyPerPackUnit = 1;
                        oItem.GLMethod = BoGLMethods.glm_WH;
                        //oItem.CapitalizationDate = "";

                        oItem.AssetSerialNumber = serie;
                        oItem.AssetClass = CLASS_AF_ID; //vAssetClass;
                        oItem.AssetGroup = vAssetGroup;

                        oItem.Location = vLocation;
                        oItem.UserFields.Fields.Item("U_CodSRI").Value = codsri;


                        if (canal.Length > 100)
                        {
                            canal = canal.Substring(0, 100);
                        }
                        if (FINAL_CUSTOMER_NAME.Length > 100)
                        {
                            FINAL_CUSTOMER_NAME = FINAL_CUSTOMER_NAME.Substring(0, 100);
                        }
                        if (FINAL_CUSTOMER_ADDRESS.Length > 100)
                        {
                            FINAL_CUSTOMER_ADDRESS = FINAL_CUSTOMER_ADDRESS.Substring(0, 100);
                        }

                        if (MODELO.Length > 100)
                        {
                            MODELO = MODELO.Substring(0, 100);
                        }
                        if (MARCA_NOM.Length > 100)
                        {
                            MARCA_NOM = MARCA_NOM.Substring(0, 100);
                        }
                        oItem.AttributeGroups.Attribute1 = frgnameitem;
                        oItem.AttributeGroups.Attribute2 = canal;
                        oItem.AttributeGroups.Attribute3 = FINAL_CUSTOMER_ADDRESS;
                        oItem.AttributeGroups.Attribute4 = FINAL_CUSTOMER_NAME;
                        oItem.AttributeGroups.Attribute5 = vAttrProv;
                        oItem.AttributeGroups.Attribute6 = DOCNUM_INVOICE_SAP;
                        oItem.AttributeGroups.Attribute7 = MARCA_NOM;
                        oItem.AttributeGroups.Attribute8 = MODELO;
                        oItem.AttributeGroups.Attribute9 = serie;
                        if (LINETOTAL != "")
                        {
                            oItem.AttributeGroups.Attribute55 = double.Parse(LINETOTAL);
                        }
                        oItem.AttributeGroups.Attribute43 = DateTime.Parse(DOC_DATE);

                        oItem.DistributionRules.ValidFrom = DateTime.Now;
                        oItem.DistributionRules.DistributionRule = CC1;
                        oItem.DistributionRules.DistributionRule2 = CC2;


                        int created = oItem.Add();
                        string desError = oCompany.GetLastErrorDescription();
                        //SequenceItem = SequenceItem + 1;

                        if (created != 0)
                        {
                            //cadenaFact.Add(IDoc, erro);
                            Log.grabarLog(ErrorFolderName, ErrorFileName, "CreateFixedAsset.add", "No se pudo crear activo fijo. Contrato " + NUM_CONTRATO + ", articulo: " + ITEM_CODE + " " + frgnameitem, desError);
                            ThereIsError = true;
                            break;
                        }
                        else
                        {
                            
                            Console.WriteLine("Contrato N°" + NUM_CONTRATO + " articulo: " + ITEM_CODE + " " + frgnameitem + ", se creó activo fijo " + code_fixed_assets.ToString());
                            
                            bool retCreatedItem = RegisterFixedAssetsInOutsourcing(contract_number, code_fixed_assets, DOCENTRY_INVOICE_SAP, DOCNUM_INVOICE_SAP, MODELO, MARCA_COD, MARCA_NOM, TIPO_COD, TIPO_NOM, CLASE_COD, CLASE_NOM
                                    , ITEM_CODE, frgnameitem, serie, id_tb_item, SequenceItem, "N");
                            
                            if (retCreatedItem) {
                                try
                                {
                                    string comment = "CAPITALIZACION " + code_fixed_assets;
                                    if (comment.Length > 254)
                                    {
                                        comment = comment.Substring(0, 254);
                                    }

                                    CreateAssetDocumentCapitalization(code_fixed_assets, double.Parse(LINETOTAL), comment, oCompany
                                        , contract_number, SequenceItem, DOCENTRY_INVOICE_SAP, NUM_CONTRATO);
                                }
                                catch (Exception e)
                                {
                                    //IsError = "Y";
                                    ThereIsError = true;
                                    Log.grabarLog(ErrorFolderName, ErrorFileName, "CreateFixedAsset", "Error en CreateAssetDocument:  " + e.Message, e.StackTrace);
                                }
                                if (ThereIsError)
                                {
                                    break;
                                }

                                FixedAssetCreated++;

                            }
                            
                        }
                    }



                    //--------------fin---------------------------------------------------------
                }
                if (TotalFixedAsset == FixedAssetCreated) {
                    try
                    {
                        string sqlUpdRec = "update " + vExternalDataBaseName + ".SG_OSC_CONTRACT_ITEMS set \"FIXED_ASSET_CREATED\" = 'Y' ";
                        sqlUpdRec = sqlUpdRec + " where \"ID\" = " + id_tb_item.ToString();
                        sqlUpdRec = sqlUpdRec + " and \"ID_CONTRACT\" = " + contract_number.ToString();

                        SAPbobsCOM.Recordset fRS_CTAS = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        fRS_CTAS.DoQuery(sqlUpdRec);
                    }
                    catch (Exception e)
                    {
                        //IsError = "Y";
                        //ThereIsError = true;
                        Log.grabarLog(ErrorFolderName, ErrorFileName, "CreateFixedAsset", "Update-SG_OSC_CONTRACT_ITEMS, field FIXED_ASSET_CREATED, Contrato N°" + contract_number + " id tabla " + id_tb_item.ToString() + ": " + e.Message, e.StackTrace);
                    }
                }
            }
            else {
                ThereIsError = true;
            }
            

            return ThereIsError;

        }

        static bool CrearAFArticulosSinSerie(DataRow rowItem, string CC1, string CC2) {
            bool ThereIsError = false;
            try
            {
                double QUANTITY = double.Parse(rowItem["QUANTITY"].ToString());
                int SequenceItem = 0;
                int FixedAssetCreated = 0;
                

                int id_tb_item = 0;
                if (rowItem["ID_TBITEM"].ToString().Length > 0)
                {
                    id_tb_item = int.Parse(rowItem["ID_TBITEM"].ToString());
                }
                string contract_number = rowItem["ID_CONTRACT"].ToString();
                string NUM_CONTRATO = rowItem["NUM_CONTRATO"].ToString();
                string ITEM_CODE = rowItem["ITEM_CODE"].ToString();
                string DOCENTRY_INVOICE_SAP = rowItem["DOCENTRY_INVOICE_SAP"].ToString();

                //obtengo la cantidad de af que ya se crearon para un articulo -- para controlar si se cae el proceso por algun motivo y cuando se vuelva a ejecutar solamente cree la cantidad de AF que faltan para un producto
                string sqlItemCreated = "select count(*) as COUNT_ITEM ";
                sqlItemCreated += " from " + vExternalDataBaseName + ".SG_OSC_CONTRACT_FIXED_ASSETS ";
                sqlItemCreated += " WHERE \"ID_CONTRACT\" = '" + contract_number.ToString() + "' ";
                sqlItemCreated += " and \"ID_TB_ITEM_CONTRACT\" = '" + id_tb_item.ToString() + "' ";
                sqlItemCreated += " and \"ITEM_CODE\" = '" + ITEM_CODE + "' ";
                sqlItemCreated += " and \"DOCENTRY_INVOICE_SAP\" = '" + DOCENTRY_INVOICE_SAP.ToString() + "' ";
                SAPbobsCOM.Recordset FRS_COUNT_ITEMCREATED = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                FRS_COUNT_ITEMCREATED.DoQuery(sqlItemCreated);
                double COUNT_AF_CREATED = int.Parse(FRS_COUNT_ITEMCREATED.Fields.Item("COUNT_ITEM").Value.ToString());

                QUANTITY = QUANTITY - COUNT_AF_CREATED;
                double TotalFixedAsset = QUANTITY;

                for (int i = 0; i < QUANTITY; i++) {
                    bool lets_create_af = true;
                    SAPbobsCOM.Items oItem = (SAPbobsCOM.Items)oCompany.GetBusinessObject(BoObjectTypes.oItems);                   

                    
                    string CLASS_AF_ID = rowItem["CLASS_AF_ID"].ToString();
                    if (NUM_CONTRATO == "" || NUM_CONTRATO == "0") {
                        Log.grabarLog(ErrorFolderName, ErrorFileName, "CrearAFArticulosSinSerie.add", "No se pudo crear activo fijo " , "No hay numero de contrato");
                        ThereIsError = true;
                        break;
                    }
                    if (CLASS_AF_ID == "" || CLASS_AF_ID == "0")
                    {
                        Log.grabarLog(ErrorFolderName, ErrorFileName, "CrearAFArticulosSinSerie.add", "No se pudo crear activo fijo. Contrato " + NUM_CONTRATO, "No hay id de clase de AF");
                        ThereIsError = true;
                        break;
                    }

                    //RETRIEVE SEQUENCE
                    string sqlCta = "select ifnull(max(SEQUENCE),0)+1 as NEXTSEQUENCE ";
                    sqlCta = sqlCta + " from " + vExternalDataBaseName + ".SG_OSC_CONTRACT_FIXED_ASSETS ";
                    sqlCta = sqlCta + " where \"ID_CONTRACT\" = " + contract_number.ToString();
                    SAPbobsCOM.Recordset fRS_SEQ = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    fRS_SEQ.DoQuery(sqlCta);
                    SequenceItem = int.Parse(fRS_SEQ.Fields.Item("NEXTSEQUENCE").Value.ToString());

                    if (SequenceItem <= 0)
                    {
                        ThereIsError = true;
                        Log.grabarLog(ErrorFolderName, ErrorFileName, "CrearAFArticulosSinSerie.add", "No se pudo crear activo fijo. Contrato " + NUM_CONTRATO, "No hay siguiente numeracion para codigo de AF");
                        break;
                    }

                    string code_fixed_assets = "OUT-" + NUM_CONTRATO + "-" + SequenceItem.ToString().PadLeft(3, '0');

                    string TIPO_COD = rowItem["TIPO_COD"].ToString();
                    string TIPO_NOM = rowItem["TIPO_NOM"].ToString();

                    string CLASE_COD = rowItem["CLASE_COD"].ToString();
                    string CLASE_NOM = rowItem["CLASE_NOM"].ToString();

                    string itemname = TIPO_NOM + " " + CLASE_NOM + " " + rowItem["CUSTOMER_NAME"].ToString();
                    
                    string frgnameitem = rowItem["ITEM_NAME"].ToString();
                    string serie = "N/A"; //rowItem["SERIENUM"].ToString();
                    //atributos
                    string canal = rowItem["CUSTOMER_NAME"].ToString();
                    string FINAL_CUSTOMER_NAME = rowItem["FINAL_CUSTOMER_NAME"].ToString();
                    string FINAL_CUSTOMER_ADDRESS = rowItem["FINAL_CUSTOMER_ADDRESS"].ToString();
                    
                    string DOCNUM_INVOICE_SAP = rowItem["DOCNUM_INVOICE_SAP"].ToString();
                    string MODELO = rowItem["MODELO"].ToString();
                    string DOC_DATE = rowItem["DOC_DATE"].ToString();

                    string MARCA_COD = rowItem["MARCA_COD"].ToString();
                    string MARCA_NOM = rowItem["MARCA_NOM"].ToString();
                    string LINETOTAL = rowItem["LINETOTAL"].ToString();

                    if (code_fixed_assets.Length > 50)
                    {
                        //code_fixed_assets = code_fixed_assets.Substring(0, 50);
                        Log.grabarLog(ErrorFolderName, ErrorFileName, "CreateFixedAsset.add", "No se pudo crear activo fijo. Contrato " + NUM_CONTRATO + ", articulo: " + ITEM_CODE + " " + frgnameitem, "El codigo de AF " + code_fixed_assets + " es mayor a 50 caracteres");
                        ThereIsError = true;
                        break;
                    }


                    if (itemname.Length > 100)
                    {
                        itemname = itemname.Substring(0, 100);
                    }
                    if (frgnameitem.Length > 100)
                    {
                        frgnameitem = frgnameitem.Substring(0, 100);
                    }
                    string codsri = code_fixed_assets;
                    if (codsri.Length > 25)
                    {
                        codsri = codsri.Substring(0, 25);
                    }

                    if (serie.Length > 32)
                    {
                        serie = serie.Substring(0, 32);
                    }

                    //verifico si el af ya esta creado
                    string sqlVerifyAFExists = "select count(*) as COUNT_ITEM ";
                    sqlVerifyAFExists += " from OITM ";
                    sqlVerifyAFExists += " WHERE \"ItemCode\" = '" + code_fixed_assets + "' ";
                    sqlVerifyAFExists += " and \"ItemType\" = 'F' ";
                    SAPbobsCOM.Recordset FRS_VERIFYEXIST_AF = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    FRS_VERIFYEXIST_AF.DoQuery(sqlVerifyAFExists);
                    int COUNT_ITEM = int.Parse(FRS_VERIFYEXIST_AF.Fields.Item("COUNT_ITEM").Value.ToString());
                    if (COUNT_ITEM > 0)
                    {
                        // verifico si el af ya esta creado en tablas del contrato
                        string sqlVerifyAFExistsOut = "select count(*) as COUNT_ITEM ";
                        sqlVerifyAFExistsOut += " from " + vExternalDataBaseName + ".SG_OSC_CONTRACT_FIXED_ASSETS ";
                        sqlVerifyAFExistsOut += " WHERE \"ID_CONTRACT\" = '" + contract_number.ToString() + "' ";
                        sqlVerifyAFExistsOut += " and \"CODE_FIXED_ASSET\" = '" + code_fixed_assets + "' ";
                        SAPbobsCOM.Recordset FRS_VERIFYEXIST_AF_OUT = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        FRS_VERIFYEXIST_AF_OUT.DoQuery(sqlVerifyAFExistsOut);
                        int COUNT_AF = int.Parse(FRS_VERIFYEXIST_AF_OUT.Fields.Item("COUNT_ITEM").Value.ToString());

                        //verificar si ya existe la capitalizacion                    
                        string sqlVerifyCapitalExists = "select count(*) as COUNT_EXIST ";
                        sqlVerifyCapitalExists += " from ACQ1 ";
                        sqlVerifyCapitalExists += " WHERE \"ItemCode\" = '" + code_fixed_assets + "' ";

                        SAPbobsCOM.Recordset FRS_VERIFYEXIST_CAP = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        FRS_VERIFYEXIST_CAP.DoQuery(sqlVerifyCapitalExists);
                        int COUNT_EXIST_CAP = int.Parse(FRS_VERIFYEXIST_CAP.Fields.Item("COUNT_EXIST").Value.ToString());
                        if (COUNT_EXIST_CAP == 0)
                        {
                            bool retCreatedItem = true;
                            if (COUNT_AF == 0)
                            {
                                retCreatedItem = RegisterFixedAssetsInOutsourcing(contract_number, code_fixed_assets, DOCENTRY_INVOICE_SAP, DOCNUM_INVOICE_SAP, MODELO, MARCA_COD, MARCA_NOM, TIPO_COD, TIPO_NOM, CLASE_COD, CLASE_NOM
                                    , ITEM_CODE, frgnameitem, serie, id_tb_item, SequenceItem, "N");

                            }
                            if (retCreatedItem) {
                                string comment = "CAPITALIZACION " + code_fixed_assets;
                                if (comment.Length > 254)
                                {
                                    comment = comment.Substring(0, 254);
                                }

                                CreateAssetDocumentCapitalization(code_fixed_assets, double.Parse(LINETOTAL), comment, oCompany
                                    , contract_number, SequenceItem, DOCENTRY_INVOICE_SAP, NUM_CONTRATO);
                                FixedAssetCreated++;
                            }
                            
                        }
                        else
                        {
                            if (COUNT_AF == 0)
                            {
                                bool retCreatedItem = RegisterFixedAssetsInOutsourcing(contract_number, code_fixed_assets, DOCENTRY_INVOICE_SAP, DOCNUM_INVOICE_SAP, MODELO, MARCA_COD, MARCA_NOM, TIPO_COD, TIPO_NOM, CLASE_COD, CLASE_NOM
                                , ITEM_CODE, frgnameitem, serie, id_tb_item, SequenceItem, "Y");

                                if (retCreatedItem)
                                    FixedAssetCreated++;
                            }

                        }
                        lets_create_af = false;

                        /*
                        select* from ITM7 where "ItemCode" = 'OUT-142-075'; --tabla de depreciacion
                        SELECT* FROM ACQ1 WHERE "ItemCode" = 'OUT-142-075'; --tabla de capitalizacion detalle
                        SELECT* FROM OACQ WHERE "DocEntry" = 17803; --tabla de capitalizacion cabecera
                        select* from ojdt where "TransId" = 2368638; --tabla de diario de capitalizacion
                        select* from jdt1 where "TransId" = 2368638; --tabla de detalle de diario de capitalizacion
                     */
                    }
                    if (lets_create_af) {
                        oItem.ItemCode = code_fixed_assets;
                        oItem.ItemName = itemname;
                        oItem.ForeignName = frgnameitem;
                        oItem.ItemType = ItemTypeEnum.itFixedAssets;
                        oItem.ItemClass = ItemClassEnum.itcMaterial;
                        oItem.PurchaseItem = BoYesNoEnum.tYES;
                        oItem.SalesItem = BoYesNoEnum.tNO;
                        oItem.InventoryItem = BoYesNoEnum.tNO;
                        oItem.ItemsGroupCode = 1292;
                        oItem.WTLiable = BoYesNoEnum.tYES;
                        oItem.VatLiable = BoYesNoEnum.tYES;
                        oItem.Valid = BoYesNoEnum.tYES;
                        oItem.Frozen = BoYesNoEnum.tNO;
                        oItem.SalesItemsPerUnit = 1;
                        oItem.SalesQtyPerPackUnit = 1;
                        oItem.PurchaseItemsPerUnit = 1;
                        oItem.PurchaseQtyPerPackUnit = 1;
                        oItem.GLMethod = BoGLMethods.glm_WH;
                        //oItem.CapitalizationDate = "";

                        oItem.AssetSerialNumber = serie;
                        oItem.AssetClass = CLASS_AF_ID; //vAssetClass;
                        oItem.AssetGroup = vAssetGroup;

                        oItem.Location = vLocation;
                        oItem.UserFields.Fields.Item("U_CodSRI").Value = codsri;

                        if (canal.Length > 100)
                        {
                            canal = canal.Substring(0, 100);
                        }
                        if (FINAL_CUSTOMER_NAME.Length > 100)
                        {
                            FINAL_CUSTOMER_NAME = FINAL_CUSTOMER_NAME.Substring(0, 100);
                        }
                        if (FINAL_CUSTOMER_ADDRESS.Length > 100)
                        {
                            FINAL_CUSTOMER_ADDRESS = FINAL_CUSTOMER_ADDRESS.Substring(0, 100);
                        }

                        if (MODELO.Length > 100)
                        {
                            MODELO = MODELO.Substring(0, 100);
                        }
                        if (MARCA_NOM.Length > 100)
                        {
                            MARCA_NOM = MARCA_NOM.Substring(0, 100);
                        }
                        oItem.AttributeGroups.Attribute1 = frgnameitem;
                        oItem.AttributeGroups.Attribute2 = canal;
                        oItem.AttributeGroups.Attribute3 = FINAL_CUSTOMER_ADDRESS;
                        oItem.AttributeGroups.Attribute4 = FINAL_CUSTOMER_NAME;
                        oItem.AttributeGroups.Attribute5 = vAttrProv;
                        oItem.AttributeGroups.Attribute6 = DOCNUM_INVOICE_SAP;
                        oItem.AttributeGroups.Attribute7 = MARCA_NOM;
                        oItem.AttributeGroups.Attribute8 = MODELO;
                        oItem.AttributeGroups.Attribute9 = serie;
                        if (LINETOTAL != "")
                        {
                            oItem.AttributeGroups.Attribute55 = double.Parse(LINETOTAL);
                        }
                        oItem.AttributeGroups.Attribute43 = DateTime.Parse(DOC_DATE);

                        oItem.DistributionRules.ValidFrom = DateTime.Now;
                        oItem.DistributionRules.DistributionRule = CC1;
                        oItem.DistributionRules.DistributionRule2 = CC2;


                        int created = oItem.Add();
                        string desError = oCompany.GetLastErrorDescription();
                        //SequenceItem = SequenceItem + 1;

                        if (created != 0)
                        {
                            //cadenaFact.Add(IDoc, erro);
                            ThereIsError = true;
                            Log.grabarLog(ErrorFolderName, ErrorFileName, "CrearAFArticulosSinSerie.add", "No se pudo crear activo fijo. Contrato " + NUM_CONTRATO + ", articulo: " + ITEM_CODE + " " + frgnameitem, desError);
                            break;
                        }
                        else
                        {
                            //string DocEntryNc = oCompany.GetNewObjectKey();
                            //numDocAnuladorCreado = Convert.ToInt32(DocEntryNc);
                            Console.WriteLine("Contrato N°" + NUM_CONTRATO + " articulo: " + ITEM_CODE + " " + frgnameitem + ", se creó activo fijo " + code_fixed_assets.ToString());
                            //string IsError = "N";
                            bool retCreatedItem = RegisterFixedAssetsInOutsourcing(contract_number, code_fixed_assets, DOCENTRY_INVOICE_SAP, DOCNUM_INVOICE_SAP, MODELO, MARCA_COD, MARCA_NOM, TIPO_COD, TIPO_NOM, CLASE_COD, CLASE_NOM
                                    , ITEM_CODE, frgnameitem, serie, id_tb_item, SequenceItem, "N");


                            /*if (IsError == "Y")
                            {
                                break;
                            }*/
                            /*sqlUpdRec = "";
                            try
                            {
                                //query += " ";
                                sqlUpdRec = "insert into " + vExternalDataBaseName + ".SG_OSC_CONTRACT_FIXED_ASSETS (";
                                sqlUpdRec += "ID_CONTRACT, DOCENTRY_INVOICE_SAP, DOCNUM_INVOICE_SAP, ITEM_MODEL, ITEM_BRAND_ID, ITEM_BRAND_NAME";
                                sqlUpdRec += ", ITEM_TYPE_ID, ITEM_TYPE_NAME, ITEM_CLASS_ID, ITEM_CLASS_NAME";
                                sqlUpdRec += ", ITEM_CODE, ITEM_NAME, SERIAL_DELIVERED";
                                sqlUpdRec += ", ID_TB_ITEM_CONTRACT, CODE_FIXED_ASSET, SEQUENCE ";
                                sqlUpdRec += ")";
                                sqlUpdRec += "values(";
                                sqlUpdRec += contract_number.ToString() + ",";
                                sqlUpdRec += DOCENTRY_INVOICE_SAP + ",";
                                sqlUpdRec += DOCNUM_INVOICE_SAP + ",";
                                sqlUpdRec += "'" + MODELO + "',";
                                sqlUpdRec += "'" + MARCA_COD + "',";
                                sqlUpdRec += "'" + MARCA_NOM + "',";
                                sqlUpdRec += "'" + TIPO_COD + "',";
                                sqlUpdRec += "'" + TIPO_NOM + "',";
                                sqlUpdRec += "'" + CLASE_COD + "',";
                                sqlUpdRec += "'" + CLASE_NOM + "',";
                                sqlUpdRec += "'" + ITEM_CODE + "',";
                                sqlUpdRec += "'" + frgnameitem + "',";
                                sqlUpdRec += "'" + serie + "',";
                                sqlUpdRec += id_tb_item.ToString() + ",";
                                sqlUpdRec += "'" + code_fixed_assets + "',";
                                sqlUpdRec += SequenceItem.ToString();
                                sqlUpdRec += ")";
                                //sqlUpdRec += " where \"ID\" = " + id_tb_item.ToString();
                                //sqlUpdRec += " and \"ID_CONTRACT\" = " + contract_number.ToString();

                                SAPbobsCOM.Recordset fRS_CTAS = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                                fRS_CTAS.DoQuery(sqlUpdRec);
                            }
                            catch (Exception e)
                            {
                                //IsError = "Y";
                                Log.grabarLog(ErrorFolderName, ErrorFileName, "CrearAFArticulosSinSerie", "Insert-SG_OSC_CONTRACT_FIXED_ASSETS, Contrato N°" + NUM_CONTRATO + " " + e.Message + " " + sqlUpdRec, e.StackTrace);
                            }*/
                            /*if (IsError == "Y")
                            {
                                break;
                            }*/
                            if (retCreatedItem)
                            {


                                try
                                {
                                    string comment = "CAPITALIZACION " + code_fixed_assets;
                                    if (comment.Length > 254)
                                    {
                                        comment = comment.Substring(0, 254);
                                    }

                                    CreateAssetDocumentCapitalization(code_fixed_assets, double.Parse(LINETOTAL), comment, oCompany
                                        , contract_number, SequenceItem, DOCENTRY_INVOICE_SAP, NUM_CONTRATO);
                                }
                                catch (Exception e)
                                {
                                    //IsError = "Y";
                                    ThereIsError = true;
                                    Log.grabarLog(ErrorFolderName, ErrorFileName, "CrearAFArticulosSinSerie", "Error en CreateAssetDocument:  " + e.Message, e.StackTrace);
                                }
                                if (ThereIsError)
                                {
                                    break;
                                }
                                FixedAssetCreated++;
                            }

                        }
                    }
                    
                }
                if (TotalFixedAsset == FixedAssetCreated) {
                    string sqlUpdRec = "";
                    try
                    {
                        sqlUpdRec = "update " + vExternalDataBaseName + ".SG_OSC_CONTRACT_ITEMS set \"FIXED_ASSET_CREATED\" = 'Y' ";
                        sqlUpdRec = sqlUpdRec + " where \"ID\" = " + id_tb_item.ToString();
                        sqlUpdRec = sqlUpdRec + " and \"ID_CONTRACT\" = " + contract_number.ToString();

                        SAPbobsCOM.Recordset fRS_CTAS = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        fRS_CTAS.DoQuery(sqlUpdRec);
                    }
                    catch (Exception e)
                    {
                        //IsError = "Y";
                        //ThereIsError = true;
                        Log.grabarLog(ErrorFolderName, ErrorFileName, "CrearAFArticulosSinSerie", "Update-SG_OSC_CONTRACT_ITEMS, field FIXED_ASSET_CREATED, Contrato N°" + NUM_CONTRATO + " id tabla " + id_tb_item.ToString() + ": " + e.Message + " " + sqlUpdRec, e.StackTrace);
                    }
                }
            }
            catch (Exception e)
            {
                ThereIsError = true;
                Log.grabarLog(ErrorFolderName, ErrorFileName, "CrearAFArticulosSinSerie", "Error en creación de activos fijos:  " + e.Message, e.StackTrace);
            }
            return ThereIsError;
        }

        static bool RegisterFixedAssetsInOutsourcing(string contract_number, string code_fixed_assets, string DOCENTRY_INVOICE_SAP, string DOCNUM_INVOICE_SAP, string MODELO, string MARCA_COD,
            string MARCA_NOM, string TIPO_COD, string TIPO_NOM, string CLASE_COD, string CLASE_NOM, string ITEM_CODE, string frgnameitem, string serie, int id_tb_item, int SequenceItem, string capcreated) {
            bool valret = true;
            //proceder a registrarlo
            string sqlCreateAFOut = "";
            try
            {
                //query += " ";
                sqlCreateAFOut = "insert into " + vExternalDataBaseName + ".SG_OSC_CONTRACT_FIXED_ASSETS (";
                sqlCreateAFOut += "ID_CONTRACT, DOCENTRY_INVOICE_SAP, DOCNUM_INVOICE_SAP, ITEM_MODEL, ITEM_BRAND_ID, ITEM_BRAND_NAME";
                sqlCreateAFOut += ", ITEM_TYPE_ID, ITEM_TYPE_NAME, ITEM_CLASS_ID, ITEM_CLASS_NAME";
                sqlCreateAFOut += ", ITEM_CODE, ITEM_NAME, SERIAL_DELIVERED";
                sqlCreateAFOut += ", ID_TB_ITEM_CONTRACT, CODE_FIXED_ASSET, SEQUENCE, CAPITALIZATION_CREATED ";
                sqlCreateAFOut += ")";
                sqlCreateAFOut += "values(";
                sqlCreateAFOut += contract_number.ToString() + ",";
                sqlCreateAFOut += DOCENTRY_INVOICE_SAP + ",";
                sqlCreateAFOut += DOCNUM_INVOICE_SAP + ",";
                sqlCreateAFOut += "'" + MODELO + "',";
                sqlCreateAFOut += "'" + MARCA_COD + "',";
                sqlCreateAFOut += "'" + MARCA_NOM + "',";
                sqlCreateAFOut += "'" + TIPO_COD + "',";
                sqlCreateAFOut += "'" + TIPO_NOM + "',";
                sqlCreateAFOut += "'" + CLASE_COD + "',";
                sqlCreateAFOut += "'" + CLASE_NOM + "',";
                sqlCreateAFOut += "'" + ITEM_CODE + "',";
                sqlCreateAFOut += "'" + frgnameitem + "',";
                sqlCreateAFOut += "'" + serie.Replace("'", "''") + "',";
                sqlCreateAFOut += id_tb_item.ToString() + ",";
                sqlCreateAFOut += "'" + code_fixed_assets + "',";
                sqlCreateAFOut += SequenceItem.ToString() + ",";                
                sqlCreateAFOut += "'" + capcreated + "'";
                sqlCreateAFOut += ")";
                //sqlUpdRec += " where \"ID\" = " + id_tb_item.ToString();
                //sqlUpdRec += " and \"ID_CONTRACT\" = " + contract_number.ToString();

                SAPbobsCOM.Recordset fRS_CTAS = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                fRS_CTAS.DoQuery(sqlCreateAFOut);
            }
            catch (Exception e)
            {
                //IsError = "Y";
                valret = false;
                Log.grabarLog(ErrorFolderName, ErrorFileName, "RegisterFixedAssetsInOutsourcing", "CREATE FIXED ASSETS, ID Contrato " + contract_number.ToString() + " " + e.Message, e.StackTrace);
            }
            return valret;
        }
        #endregion

        static void CreateAssetDocumentCapitalization(String FixedAssetCode,Double totalLine, String comment, SAPbobsCOM.Company oCompany
            , string contract_number, int sequence, string docentry_invoice, string NUM_CONTRATO) {
            SAPbobsCOM.CompanyService oService = default(SAPbobsCOM.CompanyService);

            oService = oCompany.GetCompanyService();

            SAPbobsCOM.AssetDocumentService AssetService = (SAPbobsCOM.AssetDocumentService)oService.GetBusinessService(SAPbobsCOM.ServiceTypes.AssetCapitalizationService);

            SAPbobsCOM.AssetDocument AssetDocument = (SAPbobsCOM.AssetDocument)AssetService.GetDataInterface(SAPbobsCOM.AssetDocumentServiceDataInterfaces.adsAssetDocument);

            SAPbobsCOM.AssetDocumentAreaJournal journalEn = AssetDocument.AssetDocumentAreaJournalCollection.Add();

            SAPbobsCOM.AssetDocumentLine line = null;// (SAPbobsCOM.AssetDocumentLine)AssetDocument.AssetDocumentLineCollection.Add();

            AssetDocument.AssetValueDate = DateTime.Now;
            AssetDocument.PostingDate = DateTime.Now;
            AssetDocument.DocumentDate = DateTime.Now;
            AssetDocument.Reference = comment;
            AssetDocument.Remarks = comment;            

            journalEn.DepreciationArea = "*";
            journalEn.JournalRemarks = comment;

           
            line = (SAPbobsCOM.AssetDocumentLine)AssetDocument.AssetDocumentLineCollection.Add();
            line.AssetNumber = FixedAssetCode;
            //StockPrice = double.Parse(oRs.Fields.Item("StockPrice").Value.ToString());
            //Price = double.Parse(oRs.Fields.Item("Price").Value.ToString());
            line.TotalLC = totalLine;
            line.Remarks = comment;

            //AssetService.Add(AssetDocument);
            int i = (AssetService.Add(AssetDocument)).Code;

            if (i > 0) {
                SAPbobsCOM.Items oItem = (SAPbobsCOM.Items)oCompany.GetBusinessObject(BoObjectTypes.oItems);
                if (oItem.GetByKey(FixedAssetCode)) {
                    
                    //updating start date of depreciation in the fixed assets
                    var firstDayOfMonth = new DateTime(DateTime.Now.Year, DateTime.Now.Month, 1);                    
                    oItem.DepreciationParameters.DepreciationStartDate = firstDayOfMonth;
                    //oItem.DepreciationParameters.DepreciationType = "OUT";
                    int updated = oItem.Update();
                    string desError = oCompany.GetLastErrorDescription();
                    if (updated != 0) {
                        //SBO_Application.MessageBox("Updated"); 
                        Log.grabarLog(ErrorFolderName, ErrorFileName, "CreateAssetDocumentCapitalization ", "oItem.Update(). AF: " + FixedAssetCode, desError);
                    } 
                }
                string sqlUpdRec = "";
                try
                {
                    sqlUpdRec = "update " + vExternalDataBaseName + ".SG_OSC_CONTRACT_FIXED_ASSETS set \"CAPITALIZATION_CREATED\" = 'Y' ";
                    sqlUpdRec += " where \"ID_CONTRACT\" = " + contract_number;
                    sqlUpdRec += " and \"DOCENTRY_INVOICE_SAP\" = " + docentry_invoice;
                    sqlUpdRec += " and \"CODE_FIXED_ASSET\" = '" + FixedAssetCode + "'";                    
                    sqlUpdRec += " and \"SEQUENCE\" = " + sequence.ToString();

                    SAPbobsCOM.Recordset fRS_CTAS = (SAPbobsCOM.Recordset)oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    fRS_CTAS.DoQuery(sqlUpdRec);
                }
                catch (Exception e)
                {                 
                    Log.grabarLog(ErrorFolderName, ErrorFileName, "CreateAssetDocumentCapitalization", "Update-SG_OSC_CONTRACT_FIXED_ASSETS, field CAPITALIZATION_CREATED, Contrato N°" + NUM_CONTRATO + ": " + e.Message + " " + sqlUpdRec, e.StackTrace);
                }

            }
        }

    }
}
