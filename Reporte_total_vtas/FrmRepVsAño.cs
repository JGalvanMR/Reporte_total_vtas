using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using Excel = Microsoft.Office.Interop.Excel;

namespace Reporte_total_vtas
{
    public partial class FrmRepVsAño : Form
    {
        SqlConnection thisConnection = new SqlConnection(Utilerias.Class1.ConnectionString);
        public DataTable Actual = new DataTable();
        public DataTable Anterior = new DataTable();
        public DataTable Info = new DataTable();
        public DataTable InfoGral = new DataTable();
        public DataTable Tmp = new DataTable();
        public DataTable Clientes = new DataTable();
        public DataTable Productos = new DataTable();
        public DataTable NotasCyC = new DataTable();
        public DataTable PDT = new DataTable();
        public DateTime FecIni, FecFin;
        public String Let1 = "", Let2 = "", Let3 = "", CliIni = "", CliFin = "", TipoRep = "";
        public Int16 Opc = 1;
        public Boolean ConCyC;

        public FrmRepVsAño()
        {
            InitializeComponent();
            string ruta = @"C:\SisGabWeb\fondo_formularios.jpg";
            this.BackgroundImage = System.Drawing.Bitmap.FromFile(ruta);
        }

        private void FrmRepVsAño_Load(object sender, EventArgs e)
        {
            lbletrero1.Text = Let1;
            lbletrero2.Text = (Let2.Trim().Length == 0) ? TipoRep : Let2 ;
            lbletrero3.Text = Let3;
            CreaTabla();
            if (TipoRep == "CLIENTE")
            {
                GeneraInfo();
                if (ConCyC) // debe deescontar las notas de credito
                {
                    InfoNotasCyC(1);
                    InfoNotasCyC(2);
                }
                TimeSpan Dias = FecFin - FecIni;
                if (Dias.Days > 365 && CliIni == "0000000000" && CliFin == "ZZZZZZZZZZ")
                {
                    dataGridView1.DataSource = InfoGral;
                    ExcelDirecto();
                    this.Close();
                }
                Procesa();
                DataView vw = Info.DefaultView;
                vw.Sort = "Moneda,CveCli,CvePro,Nombre";
                Info = vw.ToTable();
                DgDatos.DataSource = Info;
                Formato();
                Tmp = Info.Copy();
            }
            else
            {
                GeneraInfoTotal();
                if (ConCyC) // debe deescontar las notas de credito
                {
                    InfoNotasCyCTotal(1);
                    InfoNotasCyCTotal(2);
                }
                ProcesaTotal();
                DataView vw = Info.DefaultView;
                vw.Sort = "Moneda,CveCli,CvePro,Nombre";
                Info = vw.ToTable();
                DgDatos.DataSource = Info;
                Formato();
                Tmp = Info.Copy();
            }
        }

        private void GeneraInfo()
        {
            thisConnection.Open();
            string anio = "'" + FecIni.Year.ToString() + "' as anio, ";
            string cadena = "SELECT a.cnte_clave, D.cnte_nombre, a.um_clave as Moneda, b.prod_clave, C.prod_nombre, " + anio + " SUM(b.fcn_num_unidades) as Cajas, isnull(iif(a.um_clave = 'PESOS',SUM(b.fcn_num_unidades * b.fcn_precio_mn)+ SUM(b.fcn_num_unidades * b.fcn_precio_mn) * (a.fcn_impuesto / 100), SUM(b.fcn_num_unidades * b.fcn_precio_usd)),0) AS Importe " + //, isnull(SUM(b.fcn_num_unidades * b.fcn_precio_usd),0) AS ImpExp  " +
                           "FROM tb_mstr_facturas_nal A , tb_det_facturas B, tb_cat_producto C, tb_cat_cliente D " +
                           "WHERE a.fcn_fecha BETWEEN '" + FecIni.ToShortDateString() + "' AND '" + FecFin.ToShortDateString() + "' AND a.fcn_estatus != 'C' AND a.fcn_folio = b.fcn_folio AND a.fcn_lugar = b.fcn_tipo " +
                           "AND b.prod_clave = c.prod_clave AND A.cnte_clave = d.cnte_clave and (a.cnte_clave <= '" + CliFin + "' and a.cnte_clave >= '" + CliIni + "') " +
                           "GROUP BY a.um_clave, a.cnte_clave, D.cnte_nombre, c.prod_nombre, b.prod_clave,a.fcn_impuesto " +
                           "ORDER BY a.um_clave, c.prod_nombre, b.prod_clave ";
            SqlDataAdapter da = new SqlDataAdapter(cadena, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            DataSet ds = new DataSet();
            da.Fill(ds, "Info");
            Actual = ds.Tables["Info"];
            cadena = "SELECT a.cnte_clave, D.cnte_nombre, a.um_clave as Moneda, b.prod_clave, C.prod_nombre, " + anio + " SUM(b.pdn_num_unidades) as Cajas, isnull(iif(a.um_clave = 'PESOS',SUM(b.pdn_num_unidades * b.pdn_precio_mn) +SUM(b.pdn_num_unidades * b.pdn_precio_mn) * (a.pdn_iva / 100) , SUM(b.pdn_num_unidades * b.pdn_precio_usd)),0) AS Importe " + //, isnull(SUM(b.fcn_num_unidades * b.fcn_precio_usd),0) AS ImpExp  " +
                           "FROM tb_mstr_PEDIDOS_NAL A , tb_det_pedidos B, tb_cat_producto C, tb_cat_cliente D " +
                           "WHERE a.PDN_fecha BETWEEN '" + FecIni.ToShortDateString() + "' AND '" + FecFin.ToShortDateString() + "' AND (a.PDN_estatus = ' ' or a.PDN_estatus = 'T') AND a.pdn_folio = b.pdn_folio AND a.pdn_tipo = 'NAL' " +
                           "AND b.prod_clave = c.prod_clave AND A.cnte_clave = d.cnte_clave and (a.cnte_clave <= '" + CliFin + "' and a.cnte_clave >= '" + CliIni + "') " +
                           "GROUP BY a.um_clave, a.cnte_clave, D.cnte_nombre, c.prod_nombre, b.prod_clave,a.pdn_iva " +
                           "ORDER BY a.um_clave, c.prod_nombre, b.prod_clave ";
            da = new SqlDataAdapter(cadena, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            ds = new DataSet();
            da.Fill(ds, "InfoP");
            DataTable ActualP = ds.Tables["InfoP"];
            //Actual.Merge(ActualP);
            //Actual.DefaultView.Sort = "moneda, cnte_clave, prod_clave";
            //Actual = Actual.DefaultView.ToTable(true);
            foreach (DataRow row in ActualP.Rows)
            {
                string mMon = row["Moneda"].ToString();
                string mCli = row["cnte_clave"].ToString();
                string mPro = row["prod_clave"].ToString();
                Boolean Existe = false;
                foreach (DataRow Row in Actual.Select("Moneda = '" + mMon + "' and cnte_clave = '" + mCli + "' and Prod_clave = '" + mPro + "'"))
                {
                    Row["Cajas"] = Convert.ToInt32(Row["Cajas"]) + Convert.ToInt32(row["Cajas"]);
                    Row["Importe"] = Convert.ToDecimal(Row["Importe"]) + Convert.ToDecimal(row["Importe"]);
                    Existe = true;
                }
                if (!Existe)
                    Actual.Rows.Add(mCli, row["cnte_nombre"].ToString(),mMon,  mPro, row["prod_nombre"].ToString(), anio, row["Cajas"].ToString(), row["Importe"].ToString());
            }
            LlenaConocimientos();
            foreach (DataRow row in PDT.Rows)
            {
                string mMon = row["UM_CLAVE"].ToString();
                string mCli = row["cnte_clave"].ToString();
                string mPro = row["prod_clave"].ToString();
                Boolean Existe = false;
                foreach (DataRow Row in Actual.Select("Moneda = '" + mMon + "' and cnte_clave = '" + mCli + "' and Prod_clave = '" + mPro + "'"))
                {
                    Row["Cajas"] = Convert.ToInt32(Row["Cajas"]) + Convert.ToInt32(row["pdn_num_unidades"]);
                    Row["Importe"] = Convert.ToDecimal(Row["Importe"]) + (Convert.ToInt32(row["pdn_num_unidades"]) * Convert.ToDecimal(row["pdn_precio_mn"]));
                    Existe = true;
                }
                if (!Existe)
                    Actual.Rows.Add(mCli, row["cnte_nombre"].ToString(), mMon, mPro, row["prod_nombre"].ToString(), anio, row["pdn_num_unidades"].ToString(), row["pdn_precio_mn"].ToString());
            }
            Actual.DefaultView.Sort = "moneda, cnte_clave, prod_nombre";
            Actual = Actual.DefaultView.ToTable(true);
            anio = "'" + FecIni.AddYears(-1).Year.ToString() + "' as anio, ";
            cadena = "SELECT a.cnte_clave, D.cnte_nombre, a.um_clave as Moneda , b.prod_clave, C.prod_nombre, " + anio + " SUM(b.fcn_num_unidades) as Cajas, isnull(iif(a.um_clave = 'PESOS',SUM(b.fcn_num_unidades * b.fcn_precio_mn), SUM(b.fcn_num_unidades * b.fcn_precio_usd)),0) AS Importe " + //isnull(SUM(b.fcn_num_unidades * b.fcn_precio_mn),0) AS ImpNal, isnull(SUM(b.fcn_num_unidades * b.fcn_precio_usd),0) AS ImpExp " +
                           "FROM tb_mstr_facturas_nal A , tb_det_facturas B, tb_cat_producto C, tb_cat_cliente D " +
                           "WHERE a.fcn_fecha BETWEEN '" + FecIni.AddYears(-1).ToShortDateString() + "' AND '" + FecFin.AddYears(-1).ToShortDateString() + "' AND a.fcn_estatus != 'C' AND a.fcn_folio = b.fcn_folio AND a.fcn_lugar = b.fcn_tipo " +
                           "AND b.prod_clave = c.prod_clave AND A.cnte_clave = d.cnte_clave and (a.cnte_clave <= '" + CliFin + "' and a.cnte_clave >= '" + CliIni + "') " +
                           "GROUP BY a.um_clave, a.cnte_clave, D.cnte_nombre, c.prod_nombre, b.prod_clave " +
                           "ORDER BY a.um_clave, a.cnte_clave, b.prod_clave ";
            da = new SqlDataAdapter(cadena, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            ds = new DataSet();
            da.Fill(ds, "Info");
            Anterior = ds.Tables["Info"];
            InfoGral = Actual.Copy();
            InfoGral.Merge(Anterior);
            cadena = "SELECT cnte_clave, cnte_nombre  FROM tb_cat_cliente Order by cnte_clave";
            da = new SqlDataAdapter(cadena, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            ds = new DataSet();
            da.Fill(ds, "Cliente");
            Clientes = ds.Tables["Cliente"];
            cadena = "SELECT a.prod_clave, a.prod_nombre, a.lin_clave, b.lin_nombre FROM tb_cat_producto a, tb_cat_linea b " +
                     "WHERE a.lin_clave = b.lin_clave AND a.prod_tipo LIKE 'PT%' " +
                     "ORDER BY A.lin_clave, a.prod_nombre ";
            da = new SqlDataAdapter(cadena, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            da.Fill(ds, "Prod");
            Productos = ds.Tables["Prod"];
            thisConnection.Close();
        }

        private void Procesa()
        {
            Info.Rows.Clear();
            DataView vw = Actual.DefaultView;
            vw.Sort = "moneda, cnte_clave, prod_clave"; 
            Actual = vw.ToTable();
            string mcli = "", nomcli = "", nompro = "", cvepro = "", mmon = "";
            Int32 TCjsC = 0, TCjsM = 0, ini = 0;
            decimal TImpC = 0, TImpM = 0;
            foreach (DataRow row in Actual.Rows)
            {
                if (ini == 0)
                {
                    mcli = row["cnte_clave"].ToString();
                    //foreach(DataRow Row in Clientes.Select("cnte_clave = '"+ row["cnte_clave"] +"'"))
                    nomcli = row["cnte_nombre"].ToString();
                    ini = 1;
                    mmon = row["moneda"].ToString().Trim();
                    Info.Rows.Add(row["moneda"], "", 1, "", "MONEDA " + mmon, "", "", "");
                    Info.Rows.Add(row["moneda"], mcli, 1, "", nomcli, "", "", "");
                    CmbMoneda.Items.Add(mmon);
                }
                if (cvepro != row["prod_clave"])
                {
                    cvepro = row["prod_clave"].ToString();
                    //foreach(DataRow Row in Productos.Select("prod_clave = '"+ row["prod_clave"] +"'")) 
                    nompro = row["Prod_nombre"].ToString();
                }
                if (Opc == 1) // xCliente
                {
                    if (mcli != row["cnte_clave"].ToString() || mmon != row["moneda"].ToString().Trim())
                    {
                        Info.Rows.Add(mmon, mcli, 3, "", "Total de " + nomcli, TCjsC.ToString("##,###"), (TImpC / TCjsC).ToString("##,##0.00"), TImpC.ToString("##,##0.00"), "", "", "0", "0", "0");
                        mcli = row["cnte_clave"].ToString();
                        //foreach (DataRow Row in Clientes.Select("cnte_clave = '" + row["cnte_clave"] + "'"))
                        nomcli = row["cnte_nombre"].ToString();
                        TCjsC = 0; TImpC = 0;
                        if (mmon != row["moneda"].ToString().Trim())
                        {
                            Info.Rows.Add(mmon, "ZZZZZZ", 4, "", "Total " + mmon, TCjsM.ToString("##,###"), "", TImpM.ToString("##,##0.00"), "", "", TCjsM.ToString("##,###"), 0,TImpM.ToString("##,##0.00"));
                            mmon = row["moneda"].ToString().Trim();
                            Info.Rows.Add(row["moneda"], "", 1, "", "MONEDA " + mmon, "", "", "");
                            CmbMoneda.Items.Add(mmon);
                            TCjsM = 0; TImpM = 0;
                        }
                        Info.Rows.Add(mmon, mcli, 1, "", nomcli, "", "", "");

                    }
                }
                decimal mImp = Convert.ToDecimal(row["importe"]);  //(row["um_clave"].ToString().Trim() == "PESOS") ? Convert.ToDecimal(row["ImpNal"]) : Convert.ToDecimal(row["ImpExp"]);
                decimal mPre = mImp / Convert.ToDecimal(row["cajas"]);
                Info.Rows.Add(row["moneda"], mcli, 2, cvepro, nompro, Convert.ToInt32(row["cajas"]).ToString("##,###"), mPre.ToString("##,###.#0"), mImp.ToString("##,###.#0"), "", "", "0", "0", "0");//Convert.ToInt32(row["cajas"]).ToString("##,###"), 0,mImp.ToString("##,##0.#0"));
                TCjsC += Convert.ToInt32(row["cajas"]);
                TImpC += mImp;
                TCjsM += Convert.ToInt32(row["cajas"]);
                TImpM += mImp;
            }
            Info.Rows.Add(mmon, mcli, 3, "", "Total de " + nomcli, TCjsC.ToString("##,###"), (TImpC / TCjsC).ToString("##,##0.00"), TImpC.ToString("##,##0.00"), "", "", "0", "0", "0"); //TCjsC.ToString("##,###"), (TImpC / TCjsC).ToString("##,##0.00"), TImpC.ToString("##,##0.00"));
            Info.Rows.Add(mmon, "ZZZZZZ", 4, "", "Total " + mmon, TCjsM.ToString("##,###"), "", TImpM.ToString("##,##0.00"), "", "", TCjsM.ToString("##,###"), 0 ,TImpM.ToString("##,##0.00"));
            TCjsC = 0; TImpC = 0; TCjsM = 0; TImpM = 0; ini = 0;
            if (Anterior.Rows.Count > 0)
            {
                foreach (DataRow row in Anterior.Rows)
                {
                    if (row.RowState == DataRowState.Deleted)
                        continue;
                    if (ini == 0)
                    {
                        mcli = row["cnte_clave"].ToString();
                        nomcli = row["cnte_nombre"].ToString();
                        ini = 1;
                        mmon = row["moneda"].ToString();
                    }
                    //mmon = row["moneda"].ToString();
                    if (mcli != row["cnte_clave"].ToString())
                    {
                        string Exis = "N";
                        foreach (DataRow Row in Info.Select("Moneda = '" + mmon + "' and cvecli = '" + mcli + "' and cvepro = '3'"))
                        {
                            Exis = "S";
                            Row["Cajas2"] = TCjsC.ToString("##,###");
                            Row["Precio2"] = (TImpC / TCjsC).ToString("##,###.00");
                            Row["Importe2"] = TImpC.ToString("##,###.00");
                            Row["DifCajas"] = (((Row["Cajas"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Cajas"])) - Convert.ToDecimal(Row["Cajas2"])).ToString("##,###");
                            Row["DifImporte"] = (((Row["Importe"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Importe"])) - Convert.ToDecimal(Row["Importe2"])).ToString("##,##0.00");
                        }
                        //if (Exis == "N")
                        mcli = row["cnte_clave"].ToString();
                        nomcli = row["cnte_nombre"].ToString();
                        TCjsC = 0; TImpC = 0;
                        if (mmon != row["moneda"].ToString().Trim())
                        {
                            foreach (DataRow Row in Info.Select("Moneda = '" + mmon + "' and cvepro = '4'"))
                            {
                                Row["Cajas2"] = TCjsM.ToString("##,##0"); ;
                                Row["Importe2"] = TImpM.ToString("##,##0.00");
                                Row["DifCajas"] = (((Row["Cajas"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Cajas"])) - Convert.ToDecimal(Row["Cajas2"])).ToString("##,###");
                                Row["DifImporte"] = (((Row["Importe"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Importe"])) - Convert.ToDecimal(Row["Importe2"])).ToString("##,##0.00");
                                TCjsM = 0; TImpM = 0;
                            }
                            mmon = row["moneda"].ToString().Trim();
                        }
                        //Info.Rows.Add(row["moneda"], "", 1, "", "MONEDA " + mmon, "", "", "");
                        //CmbMoneda.Items.Add(mmon);
                        //}
                    }
                    cvepro = row["prod_clave"].ToString();
                    decimal mImp = Convert.ToDecimal(row["importe"]);  //(row["um_clave"].ToString().Trim() == "PESOS") ? Convert.ToDecimal(row["ImpNal"]) : Convert.ToDecimal(row["ImpExp"]);
                    string Existe = "N";
                    foreach (DataRow Row in Info.Select("Moneda = '" + mmon + "' and cvecli = '" + mcli + "' and Codigo = '" + cvepro + "'"))
                    {
                        Existe = "S";
                        Row["Cajas2"] = Convert.ToInt32(row["cajas"]).ToString("#,###");
                        Row["Precio2"] = (mImp / Convert.ToInt32(row["cajas"])).ToString("##,###.00");
                        Row["Importe2"] = mImp.ToString("##,###.00");
                        Row["DifCajas"] = (((Row["Cajas"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Cajas"])) - Convert.ToDecimal(Row["Cajas2"])).ToString("##,###");
                        Row["DifImporte"] = (((Row["Importe"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Importe"])) - Convert.ToDecimal(Row["Importe2"])).ToString("##,##0.00");
                    }
                    if (Existe == "N")
                    {
                        Existe = "N";
                        foreach (DataRow Row in Info.Select("Moneda = '" + mmon + "' and cvecli = '" + mcli + "'"))
                            Existe = "S";
                        if (Existe == "N")
                        {
                            //foreach (DataRow Row in Clientes.Select("cnte_clave = '" + mcli + "'"))
                            nomcli = row["cnte_nombre"].ToString();
                            Info.Rows.Add(row["moneda"], mcli, 1, "", nomcli, "", "", "");
                            Info.Rows.Add(row["moneda"], mcli, 3, "", "Total de " + nomcli, "", "", "", "", "", "", "");
                        }
                        Existe = "S";
                        //foreach (DataRow Row1 in Productos.Select("prod_clave = '" + cvepro + "'"))
                        nompro = row["Prod_nombre"].ToString();
                        Info.Rows.Add(mmon, mcli, 2, cvepro, nompro, "", "", "", Convert.ToInt32(row["cajas"]).ToString("##,###"), (mImp / (Convert.ToInt32(row["cajas"]))).ToString("##,##0.#0"), mImp.ToString("##,##0.#0"), (Convert.ToInt32(row["cajas"]) * -1).ToString("##,###"), (mImp * -1).ToString("##,##0.#0"));
                    }
                    TCjsC += Convert.ToInt32(row["cajas"]);
                    TImpC += mImp;
                    TCjsM += Convert.ToInt32(row["cajas"]);
                    TImpM += mImp;
                }
                foreach (DataRow Row in Info.Select("Moneda = '" + mmon + "' and cvecli = '" + mcli + "' and cvepro = '3'"))
                {
                    Row["Cajas2"] = TCjsC.ToString("##,###");
                    Row["Precio2"] = (TImpC / TCjsC).ToString("##,###.00");
                    Row["Importe2"] = TImpC.ToString("##,###.00");
                    Row["DifCajas"] = (((Row["Cajas"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Cajas"])) - Convert.ToDecimal(Row["Cajas2"])).ToString("##,###");
                    Row["DifImporte"] = (((Row["Importe"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Importe"])) - Convert.ToDecimal(Row["Importe2"])).ToString("##,##0.00");
                }
                foreach (DataRow Row in Info.Select("Moneda = '" + mmon + "' and cvepro = '4'"))
                {
                    Row["Cajas2"] = TCjsM.ToString("##,###"); ;
                    Row["Importe2"] = TImpM.ToString("##,###.00");
                    Row["DifCajas"] = (((Row["Cajas"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Cajas"])) - ((Row["Cajas2"].ToString().Trim().Length == 0) ? 0 :Convert.ToDecimal(Row["Cajas2"]))).ToString("##,###");
                    Row["DifImporte"] = (((Row["Importe"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Importe"])) - Convert.ToDecimal(Row["Importe2"])).ToString("##,##0.00");
                    TCjsM = 0; TImpM = 0;
                }
            }
        }

        private void CreaTabla()
        {
            Info.Columns.Add("Moneda");
            Info.Columns.Add("CveCli");
            Info.Columns.Add("CvePro");
            Info.Columns.Add("Codigo");
            Info.Columns.Add("Nombre");
            Info.Columns.Add("Cajas");
            Info.Columns.Add("Precio");
            Info.Columns.Add("Importe");
            Info.Columns.Add("Cajas2");
            Info.Columns.Add("Precio2");
            Info.Columns.Add("Importe2");
            Info.Columns.Add("DifCajas");
            Info.Columns.Add("DifIMporte");
        }

        private void Formato()
        {
            DgDatos.Columns[0].Visible = false;
            DgDatos.Columns[1].Visible = false;
            DgDatos.Columns[2].Visible = false;
            DgDatos.Columns[5].HeaderText = "Cajas " + FecIni.Year.ToString("####");
            DgDatos.Columns[7].HeaderText = "Importe " + FecIni.Year.ToString("####");
            DgDatos.Columns[8].HeaderText = "Cajas " + FecIni.AddYears(-1).Year.ToString("####");
            DgDatos.Columns[9].HeaderText = "Precio " + FecIni.AddYears(-1).Year.ToString("####");
            DgDatos.Columns[10].HeaderText = "Importe " + FecIni.AddYears(-1).Year.ToString("####");
            DgDatos.Columns[3].Width = 80;
            DgDatos.Columns[4].Width = 350;
            DgDatos.Columns[5].Width = 60;
            DgDatos.Columns[6].Width = 60;
            DgDatos.Columns[7].Width = 80;
            DgDatos.Columns[8].Width = 60;
            DgDatos.Columns[9].Width = 60;
            DgDatos.Columns[10].Width = 75;
            DgDatos.Columns[11].Width = 60;
            DgDatos.Columns[12].Width = 80;
            DgDatos.Columns[5].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            DgDatos.Columns[6].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            DgDatos.Columns[7].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            DgDatos.Columns[8].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            DgDatos.Columns[9].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            DgDatos.Columns[10].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            DgDatos.Columns[11].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            DgDatos.Columns[12].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            DgDatos.Columns[5].DefaultCellStyle.Format = "#,###";
            DgDatos.Columns[7].DefaultCellStyle.Format = "#,###.00";
            DgDatos.Columns[8].DefaultCellStyle.Format = "#,###";
            DgDatos.Columns[10].DefaultCellStyle.Format = "#,###.00";
            int i = 0;
            foreach (DataRow row in Info.Rows)
            {
                if (row["cvepro"].ToString() == "1")
                    DgDatos.Rows[i].DefaultCellStyle.BackColor = System.Drawing.Color.LightBlue;
                if (row["cvepro"].ToString() == "3")
                    DgDatos.Rows[i].DefaultCellStyle.BackColor = System.Drawing.Color.LightGreen;
                if (row["cvepro"].ToString() == "4")
                    DgDatos.Rows[i].DefaultCellStyle.BackColor = System.Drawing.Color.Yellow;
                i++;
            }

        }

        private void ExcelDirecto()
        {
            Microsoft.Office.Interop.Excel.Application excelApp = new Microsoft.Office.Interop.Excel.Application();
            Microsoft.Office.Interop.Excel.Workbook excelBook = excelApp.Workbooks.Add();
            Microsoft.Office.Interop.Excel.Worksheet excelWorksheet = (Microsoft.Office.Interop.Excel.Worksheet)excelBook.Worksheets.get_Item(1);

            int Tope = 200000;
            int ii = 0; int jj = dataGridView1.Rows.Count, xx = 0;
            if (dataGridView1.Rows.Count > Tope)
            {
                do
                {
                    if (ii + Tope > jj)
                        ii = jj;
                    else
                        ii += Tope;
                    for (int ini = xx; ini < ii; ini++)
                        dataGridView1.Rows[ini].Selected = true;
                    dataGridView1.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableWithoutHeaderText;
                    Clipboard.SetDataObject(dataGridView1.GetClipboardContent().GetText());
                    excelWorksheet.Cells[xx + 2, 1].Select();
                    excelWorksheet.Paste();
                    //for (int ini = xx; ini < ii; ini++)
                    //    dataGridView1.Rows[ini].Selected = false;
                    dataGridView1.ClearSelection();
                    xx += Tope;
                } while (ii < jj);
            }
            else
            {
                dataGridView1.SelectAll();
                dataGridView1.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableWithoutHeaderText;
                Clipboard.SetDataObject(dataGridView1.GetClipboardContent().GetText());
                excelWorksheet.Cells[2, 1].Select();
                excelWorksheet.Paste();
            }
            excelWorksheet.Name = "Datos";
            for (int i = 0; i < dataGridView1.ColumnCount; i++)
                excelWorksheet.Cells[1, i + 1] = dataGridView1.Columns[i].HeaderText.ToString();
            excelApp.Columns.AutoFit();
            int fila_ultima = dataGridView1.Rows.Count;
            int columna_ultima = dataGridView1.ColumnCount;
            //if (fila_ultima > 65000)
            //    fila_ultima = 65000;
            Excel.Range oRange = excelWorksheet.Range[excelWorksheet.Cells[1, 1], excelWorksheet.Cells[fila_ultima + 1, columna_ultima]];

            if (excelApp.Application.Sheets.Count < 2)
                excelWorksheet = (Excel.Worksheet)excelBook.Worksheets.Add();
            else
                excelWorksheet = excelApp.Worksheets[2];

            excelWorksheet.Name = "Tabla dinamica";


            Excel.Range oRange2 = excelWorksheet.Cells[1, 1];
            Excel.PivotCache oPivotCache = (Excel.PivotCache)excelBook.PivotCaches().Add(Excel.XlPivotTableSourceType.xlDatabase, oRange);
            Excel.PivotTable oPivotTable = (Excel.PivotTable)excelWorksheet.PivotTables().Add(PivotCache: oPivotCache, TableDestination: oRange2, TableName: "Ventas");

            Excel.PivotField oPivotField = (Excel.PivotField)oPivotTable.PivotFields("cnte_nombre");//nombre
            Excel.PivotField oPivotField1 = (Excel.PivotField)oPivotTable.PivotFields("Prod_nombre");//nombre
            Excel.PivotField oPivotField6 = (Excel.PivotField)oPivotTable.PivotFields("anio");
            Excel.PivotField oPivotField2 = (Excel.PivotField)oPivotTable.PivotFields("cajas");//cajas
            Excel.PivotField oPivotField5 = (Excel.PivotField)oPivotTable.PivotFields("Importe");
            //Excel.PivotField oPivotField7 = (Excel.PivotField)oPivotTable.PivotFields("Precio");
            //Excel.PivotField oPivotField2 = (Excel.PivotField)oPivotTable.PivotFields("pesou");//peso_neto
            oPivotField.Orientation = Excel.XlPivotFieldOrientation.xlRowField;
            oPivotField.Name = "cnte_nombre";
            oPivotField1.Orientation = Excel.XlPivotFieldOrientation.xlRowField;
            oPivotField1.Name = "prod_nombre";
            oPivotField6.Orientation = Excel.XlPivotFieldOrientation.xlColumnField;
            oPivotField6.Name = " anio";
            oPivotField2.Orientation = Excel.XlPivotFieldOrientation.xlDataField;
            oPivotField2.Function = Excel.XlConsolidationFunction.xlSum;
            oPivotField2.Name = " cajas";
            oPivotField5.Orientation = Excel.XlPivotFieldOrientation.xlDataField;
            oPivotField5.Function = Excel.XlConsolidationFunction.xlSum;
            oPivotField5.Name = " Importe";
            //oPivotField7.Orientation = Excel.XlPivotFieldOrientation.xlDataField;
            //oPivotField7.Function = Excel.XlConsolidationFunction.xlAverage;
            //oPivotField7.Name = " Precio";

            //Excel.PivotField oPivotField3 = (Excel.PivotField)oPivotTable.PivotFields("fecha");//fecha
            //oPivotField3.Orientation = Excel.XlPivotFieldOrientation.xlPageField;
            //oPivotField3.Name = " Fecha";

            //Excel.PivotField oPivotField3 = (Excel.PivotField)oPivotTable.PivotFields("nomtabla");//variedad
            //oPivotField3.Orientation = Excel.XlPivotFieldOrientation.xlPageField;
            //oPivotField3.Name = "nomtabla";

            Excel.PivotField oPivotField3 = (Excel.PivotField)oPivotTable.PivotFields("moneda");
            oPivotField3.Orientation = Excel.XlPivotFieldOrientation.xlPageField;
            oPivotField3.Name = "moneda";

            //Excel.PivotField oPivotField4 = (Excel.PivotField)oPivotTable.PivotFields("NomSubCli");//Proveedor
            //oPivotField4.Orientation = Excel.XlPivotFieldOrientation.xlPageField;
            //oPivotField4.Name = "NomSubCli";
            excelApp.Visible = true;
            //if (BD.Rows.Count > 65000)
            //{
            //excelWorksheet.Cells[1, 7] = "NOTA: MODIFICAR EL RANGO DE DATOS DE LA TABLA DINAMICA A " + fila_ultima.ToString();
            //    MessageBox.Show("NOTA: MODIFICAR EL RANGO DE DATOS DE LA TABLA DINAMICA A " + fila_ultima.ToString(), "AVISO", MessageBoxButtons.OK, MessageBoxIcon.Information); 
            //}
        }

        private void ExportaExcel()
        {
            //dataGridView1.DataSource = Info;
            Microsoft.Office.Interop.Excel.Application excelApp = new Microsoft.Office.Interop.Excel.Application();
            Microsoft.Office.Interop.Excel.Workbook excelBook = excelApp.Workbooks.Add();
            Microsoft.Office.Interop.Excel.Worksheet excelWorksheet = (Microsoft.Office.Interop.Excel.Worksheet)excelBook.Worksheets.get_Item(1);
            Excel.Range r;

            int Tope = 200000;
            int ii = 0; int jj = DgDatos.Rows.Count, xx = 0;
            if (DgDatos.Rows.Count > Tope)
            {
                do
                {
                    if (ii + Tope > jj)
                        ii = jj;
                    else
                        ii += Tope;
                    for (int ini = xx; ini < ii; ini++)
                        DgDatos.Rows[ini].Selected = true;
                    DgDatos.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableWithoutHeaderText;
                    Clipboard.SetDataObject(dataGridView1.GetClipboardContent().GetText());
                    excelWorksheet.Cells[xx + 2, 1].Select();
                    excelWorksheet.Paste();
                    //for (int ini = xx; ini < ii; ini++)
                    //    dataGridView1.Rows[ini].Selected = false;
                    dataGridView1.ClearSelection();
                    xx += Tope;
                } while (ii < jj);
            }
            else
            {
                DgDatos.SelectAll();
                DgDatos.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableWithoutHeaderText;
                Clipboard.SetDataObject(DgDatos.GetClipboardContent().GetText());
                excelWorksheet.Cells[4, 1].Select();
                excelWorksheet.Paste();
            }
            excelWorksheet.Name = "Datos";
            excelWorksheet.Cells[1, 1] = Let3;
            int j = 1;
            for (int i = 0; i < DgDatos.ColumnCount; i++)
                if (DgDatos.Columns[i].Visible)
                {
                    excelWorksheet.Cells[1 + 2, j] = DgDatos.Columns[i].HeaderText.ToString();
                    j++;
                }
            r = excelWorksheet.Range[excelWorksheet.Cells[3, 1], excelWorksheet.Cells[3, 10]];
            r.Font.Bold = true;
            j = 4;
            foreach (DataRow row in Info.Rows)
            {
                if (row["cvepro"].ToString() == "1")
                {
                    //DgDatos.Rows[i].DefaultCellStyle.BackColor = System.Drawing.Color.LightBlue;
                    r = excelWorksheet.Range[excelWorksheet.Cells[j, 1], excelWorksheet.Cells[j, 10]];
                    r.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightBlue);
                    r = excelWorksheet.Range[excelWorksheet.Cells[j, 1], excelWorksheet.Cells[j, 10]];
                    r.Font.Bold = true;
                }
                if (row["cvepro"].ToString() == "3")
                {
                    //DgDatos.Rows[i].DefaultCellStyle.BackColor = System.Drawing.Color.LightGreen;
                    r = excelWorksheet.Range[excelWorksheet.Cells[j, 1], excelWorksheet.Cells[j, 10]];
                    r.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.LightGreen);
                    r = excelWorksheet.Range[excelWorksheet.Cells[j, 1], excelWorksheet.Cells[j, 10]];
                    r.Font.Bold = true;
                }
                j++;
            }
            excelApp.Columns.AutoFit();
            //int fila_ultima = dataGridView1.Rows.Count;
            //int columna_ultima = dataGridView1.ColumnCount;
            //if (fila_ultima > 65000)
            //    fila_ultima = 65000;
            //Excel.Range oRange = excelWorksheet.Range[excelWorksheet.Cells[1, 1], excelWorksheet.Cells[fila_ultima + 1, columna_ultima]];

            //if (excelApp.Application.Sheets.Count < 2)
            //    excelWorksheet = (Excel.Worksheet)excelBook.Worksheets.Add();
            //else
            //    excelWorksheet = excelApp.Worksheets[2];

            //excelWorksheet.Name = "Tabla dinamica";


            //Excel.Range oRange2 = excelWorksheet.Cells[1, 1];
            //Excel.PivotCache oPivotCache = (Excel.PivotCache)excelBook.PivotCaches().Add(Excel.XlPivotTableSourceType.xlDatabase, oRange);
            //Excel.PivotTable oPivotTable = (Excel.PivotTable)excelWorksheet.PivotTables().Add(PivotCache: oPivotCache, TableDestination: oRange2, TableName: "Ventas");

            //Excel.PivotField oPivotField = (Excel.PivotField)oPivotTable.PivotFields("cnte_nombre");//nombre
            //Excel.PivotField oPivotField1 = (Excel.PivotField)oPivotTable.PivotFields("Prod_nombre");//nombre
            //Excel.PivotField oPivotField2 = (Excel.PivotField)oPivotTable.PivotFields("fcn_num_unidades");//cajas
            //Excel.PivotField oPivotField5 = (Excel.PivotField)oPivotTable.PivotFields("Importe");
            //Excel.PivotField oPivotField6 = (Excel.PivotField)oPivotTable.PivotFields("anio");
            //Excel.PivotField oPivotField7 = (Excel.PivotField)oPivotTable.PivotFields("Precio");
            //Excel.PivotField oPivotField2 = (Excel.PivotField)oPivotTable.PivotFields("pesou");//peso_neto
            //oPivotField.Orientation = Excel.XlPivotFieldOrientation.xlRowField;
            //oPivotField.Name = "cnte_nombre";
            //oPivotField1.Orientation = Excel.XlPivotFieldOrientation.xlRowField;
            //oPivotField1.Name = "prod_nombre";
            //oPivotField2.Orientation = Excel.XlPivotFieldOrientation.xlDataField;
            //oPivotField2.Function = Excel.XlConsolidationFunction.xlSum;
            //oPivotField2.Name = " fcn_num_unidades";
            //oPivotField5.Orientation = Excel.XlPivotFieldOrientation.xlDataField;
            //oPivotField5.Function = Excel.XlConsolidationFunction.xlSum;
            //oPivotField5.Name = " Importe";
            //oPivotField6.Orientation = Excel.XlPivotFieldOrientation.xlColumnField;
            //oPivotField6.Name = " anio";
            //oPivotField7.Orientation = Excel.XlPivotFieldOrientation.xlDataField;
            //oPivotField7.Function = Excel.XlConsolidationFunction.xlAverage;
            //oPivotField7.Name = " Precio";

            //Excel.PivotField oPivotField3 = (Excel.PivotField)oPivotTable.PivotFields("fecha");//fecha
            //oPivotField3.Orientation = Excel.XlPivotFieldOrientation.xlPageField;
            //oPivotField3.Name = " Fecha";

            //Excel.PivotField oPivotField3 = (Excel.PivotField)oPivotTable.PivotFields("nomtabla");//variedad
            //oPivotField3.Orientation = Excel.XlPivotFieldOrientation.xlPageField;
            //oPivotField3.Name = "nomtabla";

            //Excel.PivotField oPivotField3 = (Excel.PivotField)oPivotTable.PivotFields("um_clave");
            //oPivotField3.Orientation = Excel.XlPivotFieldOrientation.xlPageField;
            //oPivotField3.Name = "um_clave";

            //Excel.PivotField oPivotField4 = (Excel.PivotField)oPivotTable.PivotFields("NomSubCli");//Proveedor
            //oPivotField4.Orientation = Excel.XlPivotFieldOrientation.xlPageField;
            //oPivotField4.Name = "NomSubCli";
            excelApp.Visible = true;
            //if (BD.Rows.Count > 65000)
            //{
            //excelWorksheet.Cells[1, 7] = "NOTA: MODIFICAR EL RANGO DE DATOS DE LA TABLA DINAMICA A " + fila_ultima.ToString();
            //    MessageBox.Show("NOTA: MODIFICAR EL RANGO DE DATOS DE LA TABLA DINAMICA A " + fila_ultima.ToString(), "AVISO", MessageBoxButtons.OK, MessageBoxIcon.Information); 
            //}
        }

        private void PBExcel_Click(object sender, EventArgs e)
        {
            ExportaExcel();
        }

        private void GeneraInfoTotal()
        {
            thisConnection.Open();
            string anio = "'" + FecIni.Year.ToString() + "' as anio, ";
            string cadena = "SELECT a.um_clave as moneda, b.lin_clave, b.prod_clave, C.prod_nombre, d.lin_nombre, " + anio + " SUM(b.fcn_num_unidades) as Cajas, iif(a.um_clave = 'PESOS',SUM(b.fcn_num_unidades * b.fcn_precio_mn) + SUM(b.fcn_num_unidades * b.fcn_precio_mn) * (a.fcn_impuesto / 100), SUM(b.fcn_num_unidades * b.fcn_precio_usd)) AS Importe " + //, isnull(SUM(b.fcn_num_unidades * b.fcn_precio_usd),0) AS ImpExp  " +
                           "FROM tb_mstr_facturas_nal A , tb_det_facturas B, tb_cat_producto C, tb_cat_linea D " +
                           "WHERE a.fcn_fecha BETWEEN '" + FecIni.ToShortDateString() + "' AND '" + FecFin.ToShortDateString() + "' AND a.fcn_estatus != 'C' AND a.fcn_folio = b.fcn_folio AND a.fcn_lugar = b.fcn_tipo " +
                           "AND b.prod_clave = c.prod_clave AND b.lin_clave = d.lin_clave and (a.cnte_clave <= '" + CliFin + "' and a.cnte_clave >= '" + CliIni + "') " +
                           "GROUP BY a.um_clave, b.lin_clave, d.lin_nombre, c.prod_nombre, b.prod_clave,a.fcn_impuesto " +
                           "ORDER BY a.um_clave, b.lin_clave, c.prod_nombre ";
            SqlDataAdapter da = new SqlDataAdapter(cadena, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            DataSet ds = new DataSet();
            da.Fill(ds, "Info");
            Actual = ds.Tables["Info"];
            cadena = "SELECT a.um_clave as Moneda , b.lin_clave, b.prod_clave, C.prod_nombre, d.lin_nombre, " + anio + " SUM(b.pdn_num_unidades) as Cajas, isnull(iif(a.um_clave = 'PESOS',SUM(b.pdn_num_unidades * b.pdn_precio_mn) + SUM(b.pdn_num_unidades * b.pdn_precio_mn) * (a.pdn_iva / 100), SUM(b.pdn_num_unidades * b.pdn_precio_usd)),0) AS Importe " + //isnull(SUM(b.fcn_num_unidades * b.fcn_precio_mn),0) AS ImpNal, isnull(SUM(b.fcn_num_unidades * b.fcn_precio_usd),0) AS ImpExp " +
                           "FROM tb_mstr_pedidos_nal A , tb_det_pedidos B, tb_cat_producto C, tb_cat_linea D " +
                           "WHERE a.pdn_fecha BETWEEN '" + FecIni.ToShortDateString() + "' AND '" + FecFin.ToShortDateString() + "' AND (a.pdn_estatus = 'T' or a.pdn_estatus = ' ') AND a.pdn_folio = b.pdn_folio AND b.pdn_tipo = 'NAL' " +
                           "AND b.prod_clave = c.prod_clave AND b.lin_clave = d.lin_clave and (a.cnte_clave <= '" + CliFin + "' and a.cnte_clave >= '" + CliIni + "') " +
                           "GROUP BY a.um_clave, b.lin_clave, D.lin_nombre, c.prod_nombre, b.prod_clave,a.pdn_iva " +
                           "ORDER BY a.um_clave, b.lin_clave, c.prod_nombre ";
            da = new SqlDataAdapter(cadena, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            ds = new DataSet();
            da.Fill(ds, "InfoP");
            DataTable ActualP = ds.Tables["InfoP"];
            //Actual.Merge(ActualP);
            //Actual.DefaultView.Sort = "moneda, lin_clave, prod_nombre";
            //Actual = Actual.DefaultView.ToTable(true);
            foreach (DataRow row in ActualP.Rows)
            {
                string mMon = row["Moneda"].ToString();
                string mLin = row["lin_clave"].ToString();
                string mPro = row["prod_clave"].ToString();
                Boolean Existe = false;
                foreach (DataRow Row in Actual.Select("Moneda = '" + mMon + "' and lin_clave = '" + mLin + "' and Prod_clave = '" + mPro + "'"))
                {
                    Row["Cajas"] = Convert.ToInt32(Row["Cajas"]) + Convert.ToInt32(row["Cajas"]);
                    Row["Importe"]  = Convert.ToDecimal(Row["Importe"]) + Convert.ToDecimal(row["Importe"]);
                    Existe = true;
                }
                if (!Existe)
                    Actual.Rows.Add(mMon, mLin, mPro, row["prod_nombre"].ToString(), row["lin_nombre"].ToString(), anio, row["Cajas"].ToString(), row["Importe"].ToString());
            }
            LlenaConocimientos();
            foreach (DataRow row in PDT.Rows)
            {
                string mMon = row["UM_CLAVE"].ToString();
                string mLin = row["lin_clave"].ToString();
                string mPro = row["prod_clave"].ToString();
                Boolean Existe = false;
                foreach (DataRow Row in Actual.Select("Moneda = '" + mMon + "' and lin_clave = '" + mLin + "' and Prod_clave = '" + mPro + "'"))
                {
                    Row["Cajas"] = Convert.ToInt32(Row["Cajas"]) + Convert.ToInt32(row["pdn_num_unidades"]);
                    Row["Importe"] = Convert.ToDecimal(Row["Importe"]) + (Convert.ToInt32(row["pdn_num_unidades"]) * Convert.ToDecimal(row["pdn_precio_mn"]));
                    Existe = true;
                }
                if (!Existe)
                    Actual.Rows.Add(mMon, mLin, mPro, row["prod_nombre"].ToString(), row["lin_nombre"].ToString(), anio, row["pdn_num_unidades"].ToString(), (Convert.ToDecimal(row["pdn_precio_mn"]) * Convert.ToDecimal(row["pdn_num_unidades"])).ToString());
            }
            Actual.DefaultView.Sort = "moneda, lin_clave, prod_nombre";
            Actual = Actual.DefaultView.ToTable(true);
            anio = "'" + FecIni.AddYears(-1).Year.ToString() + "' as anio, ";
            cadena = "SELECT a.um_clave as moneda, b.lin_clave, b.prod_clave, C.prod_nombre, d.lin_nombre, '2020' AS anio, SUM(b.fcn_num_unidades) as Cajas, iif(a.um_clave = 'PESOS',SUM(b.fcn_num_unidades * b.fcn_precio_mn), SUM(b.fcn_num_unidades * b.fcn_precio_usd)) AS Importe " + //, isnull(SUM(b.fcn_num_unidades * b.fcn_precio_usd),0) AS ImpExp  " +
                           "FROM tb_mstr_facturas_nal A , tb_det_facturas B, tb_cat_producto C, tb_cat_linea D " +
                           "WHERE a.fcn_fecha BETWEEN '" + FecIni.AddYears(-1).ToShortDateString() + "' AND '" + FecFin.AddYears(-1).ToShortDateString() + "' AND a.fcn_estatus != 'C' AND a.fcn_folio = b.fcn_folio AND a.fcn_lugar = b.fcn_tipo " +
                           "AND b.prod_clave = c.prod_clave AND b.lin_clave = d.lin_clave and (a.cnte_clave <= '" + CliFin + "' and a.cnte_clave >= '" + CliIni + "') " +
                           "GROUP BY a.um_clave, b.lin_clave, d.lin_nombre, c.prod_nombre, b.prod_clave " +
                           "ORDER BY a.um_clave, b.lin_clave, c.prod_nombre ";
            da = new SqlDataAdapter(cadena, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            ds = new DataSet();
            da.Fill(ds, "Info");
            Anterior = ds.Tables["Info"];
            InfoGral = Actual.Copy();
            InfoGral.Merge(Anterior);
            thisConnection.Close();
        }

        private void ProcesaTotal()
        {
            Info.Rows.Clear();
            string mli = "", nomli = "", nompro = "", cvepro = "", mmon = "";
            Int32 TCjsC = 0, TCjsM = 0, ini = 0;
            decimal TImpC = 0, TImpM = 0;
            foreach (DataRow row in Actual.Rows)
            {
                if (ini == 0)
                {
                    mli = row["lin_clave"].ToString();
                    //foreach(DataRow Row in Clientes.Select("cnte_clave = '"+ row["cnte_clave"] +"'"))
                    nomli = row["lin_nombre"].ToString();
                    ini = 1;
                    mmon = row["moneda"].ToString().Trim();
                    Info.Rows.Add(row["moneda"], "", 1, "", "MONEDA " + mmon, "", "", "");
                    Info.Rows.Add(row["moneda"], mli, 1, "", nomli, "", "", "");
                    CmbMoneda.Items.Add(mmon);

                }
                if (cvepro != row["prod_clave"].ToString())
                {
                    cvepro = row["prod_clave"].ToString();
                    //foreach(DataRow Row in Productos.Select("prod_clave = '"+ row["prod_clave"] +"'")) 
                    nompro = row["Prod_nombre"].ToString();
                    //mmon = row["moneda"].ToString();
                }
                if (mli != row["lin_clave"].ToString() || mmon != row["moneda"].ToString().Trim())
                {


                    Info.Rows.Add(mmon, mli, 3, "", "Total de " + nomli, TCjsC.ToString("##,###"), (TImpC / TCjsC).ToString("##,##0.00"), TImpC.ToString("##,##0.00"), "", "", "0", "0", "0");
                    mli = row["lin_clave"].ToString();
                    //foreach (DataRow Row in Clientes.Select("cnte_clave = '" + row["cnte_clave"] + "'"))
                    nomli = row["lin_nombre"].ToString();
                    TCjsC = 0; TImpC = 0;
                    if (mmon != row["moneda"].ToString().Trim())
                    {
                        Info.Rows.Add(mmon, "ZZZZZZ", 4, "", "Total " + mmon, TCjsM.ToString("##,###"), "", TImpM.ToString("##,##0.00"), "", "", "0", "","0"); //TCjsM.ToString("##,###"), TImpM.ToString("##,##0.00"));
                        mmon = row["moneda"].ToString().Trim();
                        Info.Rows.Add(row["moneda"], "", 1, "", "MONEDA " + mmon, "", "", "");
                        CmbMoneda.Items.Add(mmon);
                        TCjsM = 0; TImpM = 0;
                    }

                    Info.Rows.Add(mmon, mli, 1, "", nomli, "", "", "");
                }

                decimal mImp = Convert.ToDecimal(row["importe"]);  //(row["um_clave"].ToString().Trim() == "PESOS") ? Convert.ToDecimal(row["ImpNal"]) : Convert.ToDecimal(row["ImpExp"]);
                decimal mPre = mImp / Convert.ToDecimal(row["cajas"]);
                Info.Rows.Add(row["moneda"], mli, 2, cvepro, nompro, Convert.ToInt32(row["cajas"]).ToString("##,###"), mPre.ToString("##,###.#0"), mImp.ToString("##,###.#0"), "", "","0", "0", "0"); //Convert.ToInt32(row["cajas"]).ToString("##,###"), mImp.ToString("##,##0.#0"));
                TCjsC += Convert.ToInt32(row["cajas"]);
                TImpC += mImp;
                TCjsM += Convert.ToInt32(row["cajas"]);
                TImpM += mImp;
            }
            Info.Rows.Add(mmon, mli, 3, "", "Total de " + nomli, TCjsC.ToString("##,###"), (TImpC / TCjsC).ToString("##,##0.00"), TImpC.ToString("##,##0.00"));
            Info.Rows.Add(mmon, "ZZZZZZ", 4, "", "Total " + mmon, TCjsM.ToString("##,###"), "", TImpM.ToString("##,##0.00"), "", "", TCjsM.ToString("##,###"), TImpM.ToString("##,##0.00"));
            TCjsC = 0; TImpC = 0; ini = 0; TCjsM = 0; TImpM = 0;
            if (Anterior.Rows.Count > 0)
            {
                foreach (DataRow row in Anterior.Rows)
                {
                    if (ini == 0)
                    {
                        mli = row["lin_clave"].ToString().Trim();
                        nomli = row["lin_nombre"].ToString();
                        ini = 1;
                        mmon = row["moneda"].ToString().Trim();
                    }
                    if (mli != row["lin_clave"].ToString().Trim() || mmon != row["moneda"].ToString().Trim())
                    {
                        //string Exis = "N";
                        foreach (DataRow Row in Info.Select("Moneda = '" + mmon + "' and cvecli = '" + mli + "' and cvepro = '3'"))
                        {
                            //Exis = "S";
                            Row["Cajas2"] = TCjsC.ToString("##,##0");
                            Row["Precio2"] = (TImpC / TCjsC).ToString("##,###.00");
                            Row["Importe2"] = TImpC.ToString("##,###.00");
                            Row["DifCajas"] = (((Row["Cajas"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Cajas"])) - Convert.ToDecimal(Row["Cajas2"])).ToString("##,###");
                            Row["DifImporte"] = (((Row["Importe"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Importe"])) - Convert.ToDecimal(Row["Importe2"])).ToString("##,##0.00");
                            TCjsC = 0; TImpC = 0;
                        }
                        //if (Exis == "N")
                        mli = row["lin_clave"].ToString().Trim();
                        nomli = row["lin_nombre"].ToString();
                        //mmon = row["moneda"].ToString();
                        if (mmon != row["moneda"].ToString().Trim())
                        {
                            foreach (DataRow Row in Info.Select("Moneda = '" + mmon + "' and cvepro = '4'"))
                            {
                                Row["Cajas2"] = TCjsM.ToString("##,##0"); 
                                Row["Importe2"] = TImpM.ToString("##,###.00");
                                Row["DifCajas"] = (((Row["Cajas"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Cajas"])) - Convert.ToDecimal(Row["Cajas2"])).ToString("##,###");
                                Row["DifImporte"] = (((Row["Importe"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Importe"])) - Convert.ToDecimal(Row["Importe2"])).ToString("##,##0.00");
                                TCjsM = 0; TImpM = 0;
                            }
                            mmon = row["moneda"].ToString().Trim();
                        }
                    }
                    cvepro = row["prod_clave"].ToString();
                    decimal mImp = Convert.ToDecimal(row["importe"]);  //(row["um_clave"].ToString().Trim() == "PESOS") ? Convert.ToDecimal(row["ImpNal"]) : Convert.ToDecimal(row["ImpExp"]);
                    string Existe = "N";
                    foreach (DataRow Row in Info.Select("Moneda = '" + mmon + "' and cvecli = '" + mli + "' and Codigo = '" + cvepro + "'"))
                    {
                        Existe = "S";
                        Row["Cajas2"] = Convert.ToDecimal(row["cajas"]).ToString("##,##0");
                        Row["Precio2"] = (mImp / Convert.ToDecimal(row["cajas"])).ToString("##,###.00");
                        Row["Importe2"] = mImp.ToString("##,###.00");
                        Row["DifCajas"] = (((Row["Cajas"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Cajas"])) - Convert.ToDecimal(Row["Cajas2"])).ToString("##,###");
                        Row["DifImporte"] = (((Row["Importe"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Importe"])) - Convert.ToDecimal(Row["Importe2"])).ToString("##,##0.00");
                    }
                    if (Existe == "N")
                    {
                        Existe = "N";
                        foreach (DataRow Row in Info.Select("Moneda = '" + mmon + "' and cvecli = '" + mli + "'"))
                            Existe = "S";
                        if (Existe == "N")
                        {
                            //foreach (DataRow Row in Clientes.Select("cnte_clave = '" + mcli + "'"))
                            nomli = row["lin_nombre"].ToString();
                            Info.Rows.Add(row["moneda"], mli, 1, "", nomli, "", "", "");
                            Info.Rows.Add(row["moneda"], mli, 3, "", "Total de " + nomli, "", "", "", "", "", "", "");
                        }
                        Existe = "S";
                        //foreach (DataRow Row1 in Productos.Select("prod_clave = '" + cvepro + "'"))
                        nompro = row["Prod_nombre"].ToString();
                        Info.Rows.Add(mmon, mli, 2, cvepro, nompro, "", "", "", Convert.ToDecimal(row["cajas"]).ToString("##,###"), (mImp / Convert.ToDecimal(row["cajas"])).ToString("##,##0.#0"), mImp.ToString("##,##0.#0"), (Convert.ToDecimal(row["cajas"]) * -1).ToString("##,###"), (mImp * -1).ToString("##,##0.#0"));
                    }
                    TCjsC += Convert.ToInt32(row["cajas"]);
                    TImpC += mImp;
                    TCjsM += Convert.ToInt32(row["cajas"]);
                    TImpM += mImp;
                }
                foreach (DataRow Row in Info.Select("Moneda = '" + mmon + "' and cvecli = '" + mli + "' and cvepro = '3'"))
                {
                    Row["Cajas2"] = TCjsC.ToString("##,###");
                    Row["Precio2"] = (TImpC / TCjsC).ToString("##,###.00");
                    Row["Importe2"] = TImpC.ToString("##,###.00");
                    Row["DifCajas"] = (((Row["Cajas"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Cajas"])) - Convert.ToDecimal(Row["Cajas2"])).ToString("##,###");
                    Row["DifImporte"] = (((Row["Importe"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Importe"])) - Convert.ToDecimal(Row["Importe2"])).ToString("##,##0.00");
                }
                foreach (DataRow Row in Info.Select("Moneda = '" + mmon + "' and cvepro = '4'"))
                {
                    Row["Cajas2"] = TCjsM.ToString("##,###"); 
                    Row["Importe2"] = TImpM.ToString("##,###.00");
                    Row["DifCajas"] = (((Row["Cajas"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Cajas"])) - ((Row["Cajas2"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Cajas2"]))).ToString("#,###");
                    Row["DifImporte"] = (((Row["Importe"].ToString().Trim().Length == 0) ? 0 : Convert.ToDecimal(Row["Importe"])) - Convert.ToDecimal(Row["Importe2"])).ToString("##,##0.00");
                    TCjsM = 0; TImpM = 0;
                }
            }
        }

        private void CmbMoneda_KeyPress(object sender, KeyPressEventArgs e)
        {
            Info.Rows.Clear();
            DataRow[] rows = Tmp.Select("Moneda = '" + CmbMoneda.Text + "'");
            foreach (DataRow row in rows)
                Info.ImportRow(row);
            Formato();
        }

        private void InfoNotasCyC(Int32 Op)
        {
            DateTime FI = (Op == 1) ? FecIni : FecIni.AddYears(-1), FF = (Op == 1) ? FecFin : FecFin.AddYears(-1);
            NotasCyC.Rows.Clear();
            string query = "SELECT A.fcn_folio, fcn_fecha, pdn_folio, fcn_monto, A.cnte_clave, A.ncr_monto, a.um_clave, B.prod_clave, B.fcn_num_unidades, B.fcn_precio_mn, " +
                        "C.nc_folio, C.nc_fecha, C.nc_monto, D.clavep, D.dnc_cantidad, D.dnc_precio_mn, d.dnc_precio_usd " +
                        "FROM tb_mstr_facturas_nal A " +
                        "LEFT JOIN " +
                        "tb_det_facturas B ON A.fcn_folio = B.fcn_folio AND A.fcn_lugar = B.fcn_tipo " +
                        "LEFT JOIN " +
                        "tb_mstr_notascyc C ON C.fcn_folio = A.fcn_folio AND C.cnte_clave = A.cnte_clave " +
                        "LEFT JOIN " +
                        "tb_det_notascyc D ON C.nc_folio = D.nc_folio AND C.nc_devbon = D.dnc_devbon AND B.prod_clave = D.clavep AND D.dnc_lugar = c.nc_lugar " +
                        "WHERE A.fcn_fecha BETWEEN '" + FI.ToShortDateString() + "' AND '" + FF.ToShortDateString() + "' AND A.ncr_monto > 0 AND D.dnc_cantidad > 0 " +
                        "AND C.nc_estatus != 'C' AND D.dnc_devbon = 'DEV' AND D.dnc_tipo = 'NCR' " + //AND A.fcn_lugar <> 'EXP' " +
                        "ORDER BY A.um_clave, A.cnte_clave, B.prod_clave ";
            SqlDataAdapter da = new SqlDataAdapter(query, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            DataSet ds7 = new DataSet();
            da.Fill(ds7, "NCyC");
            NotasCyC = ds7.Tables["NCyC"];

            int Cont = 0, tot = NotasCyC.Rows.Count;
            decimal dif = 1;
            DataTable Temporal = new DataTable();
            if (Op == 1)
                Temporal = Actual.Copy();
            else
                Temporal = Anterior.Copy();
            foreach (DataRow rw in Temporal.Rows) 
            {
                string mCli = rw["cnte_clave"].ToString(), mProd = rw["prod_clave"].ToString(), mMon = rw["moneda"].ToString().Trim(); ;
                foreach (DataRow row in NotasCyC.Select("cnte_clave = '" + mCli + "' and prod_clave = '" + mProd + "' and um_clave = '" + mMon + "'" ))
                {
                    decimal mUniN = Convert.ToDecimal(row["dnc_cantidad"]), mImpN = (row["um_clave"].ToString().Trim() == "PESOS") ? Convert.ToDecimal(row["dnc_precio_mn"]) : Convert.ToDecimal(row["dnc_precio_USD"]);
                    rw["cajas"] = Convert.ToDecimal(rw["cajas"]) - Convert.ToDecimal(mUniN);
                    rw["Importe"] = Convert.ToDecimal(rw["Importe"]) - (mImpN * mUniN);
                    dif = Convert.ToDecimal(rw["cajas"]);
                    Cont++;
                }
                if (dif == 0)
                {
                    dif = 1;
                    continue;
                }
                dif = 1;
            }


            DataTable tmp = Temporal.Copy(); 
            DataRow[] Dts = tmp.Select("cajas > 0");
            Temporal.Rows.Clear();
            foreach (DataRow Row in Dts)
                Temporal.ImportRow(Row);

            //foreach (DataRow Row in Temporal.Select("cajas <= 0.0"))
            //{
            //    Row.Delete();
                //Row.AcceptChanges();
            //}
            
            if (Op == 1)
                Actual =  Temporal.Copy();
            else
                Anterior = Temporal.Copy();
        }

        private void InfoNotasCyCTotal(Int32 Op)
        {
            DateTime FI = (Op == 1) ? FecIni : FecIni.AddYears(-1), FF = (Op == 1) ? FecFin : FecFin.AddYears(-1);
            NotasCyC.Rows.Clear();
            string query = "SELECT A.fcn_folio, fcn_fecha, pdn_folio, fcn_monto, A.cnte_clave, A.ncr_monto, a.um_clave, B.prod_clave, B.fcn_num_unidades, B.fcn_precio_mn, " +
                        "C.nc_folio, C.nc_fecha, C.nc_monto, D.clavep, D.dnc_cantidad, D.dnc_precio_mn, d.dnc_precio_usd " +
                        "FROM tb_mstr_facturas_nal A " +
                        "LEFT JOIN " +
                        "tb_det_facturas B ON A.fcn_folio = B.fcn_folio AND A.fcn_lugar = B.fcn_tipo " +
                        "LEFT JOIN " +
                        "tb_mstr_notascyc C ON C.fcn_folio = A.fcn_folio AND C.cnte_clave = A.cnte_clave " +
                        "LEFT JOIN " +
                        "tb_det_notascyc D ON C.nc_folio = D.nc_folio AND C.nc_devbon = D.dnc_devbon AND B.prod_clave = D.clavep AND D.dnc_lugar = c.nc_lugar " +
                        "WHERE A.fcn_fecha BETWEEN '" + FI.ToShortDateString() + "' AND '" + FF.ToShortDateString() + "' AND A.ncr_monto > 0 AND D.dnc_cantidad > 0 " +
                        "AND C.nc_estatus != 'C' AND D.dnc_devbon = 'DEV' AND D.dnc_tipo = 'NCR' " + // AND A.fcn_lugar <> 'EXP' " +
                        "ORDER BY A.um_clave, A.cnte_clave, B.prod_clave ";
            SqlDataAdapter da = new SqlDataAdapter(query, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            DataSet ds7 = new DataSet();
            da.Fill(ds7, "NCyC");
            NotasCyC = ds7.Tables["NCyC"];

            int Cont = 0, tot = NotasCyC.Rows.Count;
            decimal dif = 1;
            DataTable Temporal = new DataTable();
            if (Op == 1)
                Temporal = Actual.Copy();
            else
                Temporal = Anterior.Copy();
            foreach (DataRow rw in Temporal.Rows)
            {
                string mProd = rw["prod_clave"].ToString(), mMon = rw["moneda"].ToString().Trim();
                foreach (DataRow row in NotasCyC.Select("prod_clave = '" + mProd + "' and um_clave = '"+ mMon +"'"))
                {
                    decimal mUniN = Convert.ToDecimal(row["dnc_cantidad"]), mImpN = (row["um_clave"].ToString().Trim() == "PESOS") ? Convert.ToDecimal(row["dnc_precio_mn"]) : Convert.ToDecimal(row["dnc_precio_USD"]);//mImpN = Convert.ToDecimal(row["dnc_precio_mn"]);
                    rw["cajas"] = Convert.ToDecimal(rw["cajas"]) - Convert.ToDecimal(mUniN);
                    rw["Importe"] = Convert.ToDecimal(rw["Importe"]) - (mImpN * mUniN);
                    dif = Convert.ToDecimal(rw["cajas"]);
                    Cont++;
                }
                if (dif == 0)
                {
                    dif = 1;
                    continue;
                }
                dif = 1;
            }
            foreach (DataRow Row in Temporal.Select("cajas <= 0.0"))
            {
                Row.Delete();
                //Row.AcceptChanges();
            }
            Temporal.AcceptChanges();
            if (Op == 1)
                Actual = Temporal.Copy();
            else
                Anterior = Temporal.Copy();
        }

        private void LlenaConocimientos()
        {
            //Irapuato
            string  query = "SELECT tdp.pdn_folio, tdp.lin_clave, tdp.prod_clave, tdp.pdn_num_unidades, tdp.pdn_precio_mn, " +
                            "tm.cve_subcli, tm.cnte_clave, tdp.pdn_folio as folio, tm.pfn_fecha, tm.pfn_monto, " +
                            "tcpr.prod_nombre, tcc.cnte_nombre, tcc.vend_clave, tcl.lin_nombre, tm.pfn_lugar, tm.pfn_iva, tdp.pdn_precio_usd, tm.um_clave, tm.pfn_elaboro as fcn_elaboro " +
                            "FROM tb_det_pedidos as tdp, " +
                            "tb_mstr_irapuato tm, tb_cat_producto tcpr, tb_cat_cliente tcc, tb_cat_linea tcl " +
                            "WHERE (tm.cnte_clave BETWEEN '" + CliIni  + "' AND '" + CliFin + "') " +
                            "and (tm.pfn_fecha <= '" + FecFin.ToShortDateString() + "' and tm.pfn_fecha >= '" + FecIni.ToShortDateString() + "') and tm.pfn_estatus ='I' " +
                            "and tdp.pdn_folio= tm.pdn_folio AND (tdp.pdn_tipo='NAL') " +
                            "and EXISTS (select Count(*) from tb_mstr_facturas_nal tmfn WHERE tmfn.pdn_folio = tm.pfn_folio AND tmfn.fcn_lugar = tm.pfn_lugar) " +
                            "AND tcpr.prod_clave = tdp.prod_clave AND tcc.cnte_clave = tm.cnte_clave and tcl.lin_clave = tdp.lin_clave " +
                            "ORDER BY tm.um_clave, tm.pfn_folio";
            SqlDataAdapter da = new SqlDataAdapter(query, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            DataSet ds = new DataSet();
            da.Fill(ds, "tablas2");
            PDT = ds.Tables["tablas2"];
            //cancun
            query = "SELECT tdp.pdn_folio, tdp.lin_clave, tdp.prod_clave, tdp.pdn_num_unidades, tdp.pdn_precio_mn, " +
                    "tm.cve_subcli, tm.cnte_clave, tdp.pdn_folio as folio, tm.pfn_fecha, tm.pfn_monto, " +
                    "tcpr.prod_nombre, tcc.cnte_nombre, tcc.vend_clave, tcl.lin_nombre, tm.pfn_lugar, tm.pfn_iva, tdp.pdn_precio_usd, tm.um_clave, tm.pfn_elaboro as fcn_elaboro " +
                    "FROM tb_det_pedidos as tdp, " +
                    "tb_mstr_cancun tm, tb_cat_producto tcpr, tb_cat_cliente tcc, tb_cat_linea tcl " +
                    "WHERE (tm.cnte_clave BETWEEN '" + CliIni  + "' AND '" + CliFin + "') " +
                    "and (tm.pfn_fecha <= '" + FecFin.ToShortDateString() + "' and tm.pfn_fecha >= '" + FecIni.ToShortDateString() + "') and tm.pfn_estatus ='I' " +
                    "and tdp.pdn_folio= tm.pdn_folio AND (tdp.pdn_tipo='NAL') " +
                    "and EXISTS (select Count(*) from tb_mstr_facturas_nal tmfn WHERE tmfn.pdn_folio = tm.pfn_folio AND tmfn.fcn_lugar = tm.pfn_lugar) " +
                    "AND tcpr.prod_clave = tdp.prod_clave AND tcc.cnte_clave = tm.cnte_clave and tcl.lin_clave = tdp.lin_clave " +
                    "ORDER BY tm.um_clave, tm.pfn_folio";
            da = new SqlDataAdapter(query, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            da.Fill(ds, "tablas2");
            PDT = ds.Tables["tablas2"];
            ////guadalajara
            query = "SELECT tdp.pdn_folio, tdp.lin_clave, tdp.prod_clave, tdp.pdn_num_unidades, tdp.pdn_precio_mn, " +
                    "tm.cve_subcli, tm.cnte_clave, tdp.pdn_folio as folio, tm.pfn_fecha, tm.pfn_monto, " +
                    "tcpr.prod_nombre, tcc.cnte_nombre, tcc.vend_clave, tcl.lin_nombre, tm.pfn_lugar, tm.pfn_iva, tdp.pdn_precio_usd, tm.um_clave, tm.pfn_elaboro as fcn_elaboro " +
                    "FROM tb_det_pedidos as tdp, " +
                    "tb_mstr_gdl tm, tb_cat_producto tcpr, tb_cat_cliente tcc, tb_cat_linea tcl " +
                    "WHERE (tm.cnte_clave BETWEEN '" + CliIni + "' AND '" +  CliFin + "') " +
                    "and (tm.pfn_fecha <= '" + FecFin.ToShortDateString() + "' and tm.pfn_fecha >= '" + FecIni.ToShortDateString() + "') and tm.pfn_estatus ='I' " +
                    "and tdp.pdn_folio= tm.pdn_folio AND (tdp.pdn_tipo='NAL') " +
                    "and EXISTS (select Count(*) from tb_mstr_facturas_nal tmfn WHERE tmfn.pdn_folio = tm.pfn_folio AND tmfn.fcn_lugar = tm.pfn_lugar) " +
                    "AND tcpr.prod_clave = tdp.prod_clave AND tcc.cnte_clave = tm.cnte_clave and tcl.lin_clave = tdp.lin_clave " +
                    "ORDER BY tm.um_clave, tm.pfn_folio";
            da = new SqlDataAdapter(query, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            da.Fill(ds, "tablas2");
            PDT = ds.Tables["tablas2"];
            ////cuautitlan
            query = "SELECT tdp.pdn_folio, tdp.lin_clave, tdp.prod_clave, tdp.pdn_num_unidades, tdp.pdn_precio_mn, " +
                            "tm.cve_subcli, tm.cnte_clave, tdp.pdn_folio as folio, tm.pfn_fecha, tm.pfn_monto, " +
                            "tcpr.prod_nombre, tcc.cnte_nombre, tcc.vend_clave, tcl.lin_nombre, tm.pfn_lugar, tm.pfn_iva, tdp.pdn_precio_usd, tm.um_clave, tm.pfn_elaboro as fcn_elaboro " +
                            "FROM tb_det_pedidos as tdp, " +
                            "tb_mstr_cuau tm, tb_cat_producto tcpr, tb_cat_cliente tcc, tb_cat_linea tcl " +
                            "WHERE (tm.cnte_clave BETWEEN '" + CliIni + "' AND '" + CliFin  + "') " +
                            "and (tm.pfn_fecha <= '" + FecFin.ToShortDateString() + "' and tm.pfn_fecha >= '" + FecIni.ToShortDateString() + "') and tm.pfn_estatus ='I' " +
                            "and tdp.pdn_folio= tm.pdn_folio AND (tdp.pdn_tipo='NAL') " +
                            "and EXISTS (select Count(*) from tb_mstr_facturas_nal tmfn WHERE tmfn.pdn_folio = tm.pfn_folio AND tmfn.fcn_lugar = tm.pfn_lugar) " +
                            "AND tcpr.prod_clave = tdp.prod_clave AND tcc.cnte_clave = tm.cnte_clave and tcl.lin_clave = tdp.lin_clave " +
                            "ORDER BY tm.um_clave, tm.pfn_folio";
            da = new SqlDataAdapter(query, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            da.Fill(ds, "tablas2");
            PDT = ds.Tables["tablas2"];
            ////DF
            query = "SELECT tdp.pdn_folio, tdp.lin_clave, tdp.prod_clave, tdp.pdn_num_unidades, tdp.pdn_precio_mn, " +
                    "tm.cve_subcli, tm.cnte_clave, tdp.pdn_folio as folio, tm.pfn_fecha, tm.pfn_monto, " +
                    "tcpr.prod_nombre, tcc.cnte_nombre, tcc.vend_clave, tcl.lin_nombre, tm.pfn_lugar, tm.pfn_iva, tdp.pdn_precio_usd, tm.um_clave, tm.pfn_elaboro as fcn_elaboro " +
                    "FROM tb_det_pedidos as tdp, " +
                    "tb_mstr_df tm, tb_cat_producto tcpr, tb_cat_cliente tcc, tb_cat_linea tcl " +
                    "WHERE (tm.cnte_clave BETWEEN '" + CliIni + "' AND '" + CliFin + "') " +
                    "and (tm.pfn_fecha <= '" + FecFin.ToShortDateString() + "' and tm.pfn_fecha >= '" + FecIni.ToShortDateString() + "') and tm.pfn_estatus ='I' " +
                    "and tdp.pdn_folio= tm.pdn_folio AND (tdp.pdn_tipo='NAL') " +
                    "and EXISTS (select Count(*) from tb_mstr_facturas_nal tmfn WHERE tmfn.pdn_folio = tm.pfn_folio AND tmfn.fcn_lugar = tm.pfn_lugar) " +
                    "AND tcpr.prod_clave = tdp.prod_clave AND tcc.cnte_clave = tm.cnte_clave and tcl.lin_clave = tdp.lin_clave " +
                    "ORDER BY tm.um_clave, tm.pfn_folio";
            da = new SqlDataAdapter(query, thisConnection);
            da.SelectCommand.CommandTimeout = 0;
            da.Fill(ds, "tablas2");
            PDT = ds.Tables["tablas2"];
        }
    }

}
