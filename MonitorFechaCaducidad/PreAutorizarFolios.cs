using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace MonitorFechaCaducidad
{
    public partial class PreAutorizarFolios : Form
    {
        SqlConnection thisConnecion = new SqlConnection(Utilerias.Class1.ConnectionString);


        public PreAutorizarFolios()
        {
            InitializeComponent();
        }

        private void RbtCam_CheckedChanged(object sender, EventArgs e)
        {
            RbtCam.Checked = false;
            LblTipo.Text = "PTC";
            ReciboPTC();
        }

        private void RbtPla_CheckedChanged(object sender, EventArgs e)
        {
            LblTipo.Text = "PTP";
            RbtPla.Checked = false;
            ReciboPT();
        }

        private void ReciboPTC()
        {
            if (thisConnecion.State == ConnectionState.Closed)
            {
                thisConnecion.Open();
            }
            string Cadena = "Select RPT_fecha, LIN_CLAVE, RPT_PESADOR FROM TB_MSTR_RECEPCION_PT WHERE RPT_RECIBO = @folio";

            SqlCommand cmd;
            cmd = new SqlCommand(Cadena);
            cmd.Connection = thisConnecion;
            cmd.Parameters.Add("@folio", SqlDbType.VarChar).Value = TxtFol.Text;
            SqlDataReader datos;
            datos = cmd.ExecuteReader();
            while (datos.Read())
            {
                string c;
                int d;
                c = datos["LIN_CLAVE"].ToString().Trim();
                d = c.ToString().Length;
                try
                {
                    LblLin.Text = datos["LIN_CLAVE"].ToString().Substring(d - 2, 2).Trim();
                }
                catch
                {

                }
                LblTur.Text = "A";
                LblDia.Text = Convert.ToDateTime(datos["RPT_FECHA"]).ToString("dd");
                LblFec.Text = Convert.ToDateTime(datos["RPT_FECHA"]).ToShortDateString();
                LblSup.Text = datos["RPT_PESADOR"].ToString();
            }

            Cadena = "Select A.PROD_CLAVE, B.PROD_NOMBRE, A.RPTD_CANTIDAD, B.PROD_NOMB_INGLES, B.PROD_CODEGTIN FROM TB_DET_RECEPCION_PT A, TB_CAT_PRODUCTO B WHERE A.RPT_RECIBO = @folio AND A.PROD_CLAVE = B.PROD_CLAVE";

            cmd = new SqlCommand(Cadena);
            cmd.Connection = thisConnecion;
            cmd.Parameters.Add("@folio", SqlDbType.VarChar).Value = TxtFol.Text;
            datos = cmd.ExecuteReader();
            DGDatos.Rows.Clear();
            string mGTIN = "", mNOMING = "";
            while (datos.Read())
            {
                mGTIN = datos["PROD_CODEGTIN"].ToString().Trim();
                if (mGTIN.Trim().Length == 0)
                    mGTIN = datos["PROD_CLAVE"].ToString().Trim();
                if (datos["PROD_NOMBRE"].ToString().IndexOf("ESPARRAGO") > -1)
                    mNOMING = datos["PROD_NOMB_INGLES"].ToString().Substring(0, 50);
                else
                    mNOMING = datos["PROD_NOMB_INGLES"].ToString().Substring(100, 50);
                //mtipoeti = datos["prod_tipoeti"].ToString();
                mNOMING = mNOMING.Replace("'", "");
                DGDatos.Rows.Add(datos["PROD_CLAVE"].ToString(), datos["PROD_NOMBRE"].ToString(), Convert.ToInt16(datos["RPTD_CANTIDAD"]).ToString("#,###"), mNOMING, mGTIN);
            }
            if (thisConnecion.State == ConnectionState.Open)
            {
                thisConnecion.Close();
            }
        }


        private void ReciboPT()
        {
            if (thisConnecion.State == ConnectionState.Closed)
            {
                thisConnecion.Open();
            }
            string Cadena = "Select ordp_fecha, ordp_linea, ordp_turno, ordp_responsable FROM TB_MSTR_ORDENES_PROD WHERE ORDP_FOLIO = @folio";

            SqlCommand cmd;
            cmd = new SqlCommand(Cadena);
            cmd.Connection = thisConnecion;
            cmd.Parameters.Add("@folio", SqlDbType.VarChar).Value = TxtFol.Text;
            SqlDataReader datos;
            datos = cmd.ExecuteReader();
            while (datos.Read())
            {
                string c;
                int d;
                c = datos["ordp_linea"].ToString().Trim();
                d = c.ToString().Length;
                LblLin.Text = datos["ordp_linea"].ToString().Substring(d - 2, 2).Trim();
                LblTur.Text = datos["ORDP_TURNO"].ToString();
                LblDia.Text = Convert.ToDateTime(datos["ORDP_FECHA"]).ToString("dd");
                LblFec.Text = Convert.ToDateTime(datos["ORDP_FECHA"]).ToShortDateString();
                LblSup.Text = datos["ordp_responsable"].ToString();
            }

            Cadena = "Select A.PROD_CLAVE, B.PROD_NOMBRE, A.FODP_UNIDADES, B.PROD_NOMB_INGLES, B.PROD_CODEGTIN FROM TB_DET_FINAL_ODP A, TB_CAT_PRODUCTO B WHERE A.ORDP_FOLIO = @folio AND A.PROD_CLAVE = B.PROD_CLAVE";

            cmd = new SqlCommand(Cadena);
            cmd.Connection = thisConnecion;
            cmd.Parameters.Add("@folio", SqlDbType.VarChar).Value = TxtFol.Text;
            datos = cmd.ExecuteReader();
            DGDatos.Rows.Clear();
            string mGTIN = "", mNOMING = "";
            while (datos.Read())
            {
                mGTIN = datos["PROD_CODEGTIN"].ToString().Trim();
                if (mGTIN.Trim().Length == 0)
                    mGTIN = datos["PROD_CLAVE"].ToString().Trim();
                if (datos["PROD_NOMBRE"].ToString().IndexOf("ESPARRAGO") > -1)
                    mNOMING = datos["PROD_NOMB_INGLES"].ToString().Substring(0, 50);
                else
                    mNOMING = datos["PROD_NOMB_INGLES"].ToString().Substring(100, 50);
                //mtipoeti = datos["prod_tipoeti"].ToString();
                mNOMING = mNOMING.Replace("'", "");
                DGDatos.Rows.Add(datos["PROD_CLAVE"].ToString(), datos["PROD_NOMBRE"].ToString(), Convert.ToInt16(datos["FODP_UNIDADES"]).ToString("#,###"), mNOMING, mGTIN);
            }
            if (thisConnecion.State == ConnectionState.Open)
            {
                thisConnecion.Close();
            }
        }

        private void DGDatos_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (DGDatos.CurrentCell.ColumnIndex == 1)
            {
                if (thisConnecion.State == ConnectionState.Closed)
                {
                    thisConnecion.Open();
                }
                if (LblTipo.Text == "PTP")
                {
                    string Cadena = "Select TARIMA,NUM_LOTE,NUM_CAJAS,CAJAS_SUR, FECHA, FECHACAD, LOTE_CONTROL, isnull(ConseReimp, 0) as ConseReimp FROM TB_DET_ETI_FINAL WHERE FOLIO = @folio AND CVE_PROD = @prod ORDER BY TARIMA";
                    DGDatos2.Rows.Clear();
                    SqlCommand cmd;
                    cmd = new SqlCommand(Cadena);
                    cmd.Connection = thisConnecion;
                    cmd.Parameters.Add("@folio", SqlDbType.VarChar).Value = TxtFol.Text;
                    cmd.Parameters.Add("@prod", SqlDbType.VarChar).Value = DGDatos.CurrentRow.Cells["CVE"].Value.ToString();
                    SqlDataReader datos;
                    datos = cmd.ExecuteReader();
                    while (datos.Read())
                    {
                        //mFec= (datos["NUM_LOTE"].ToString().Trim().Length > 0) ? (datos["NUM_LOTE"].ToString().Substring(datos["NUM_LOTE"].ToString().Length - 6, 5)) : "";
                        //if (Convert.ToString(datos["FECHACAD"]) != "NULL")
                        DateTime mFEC = Convert.ToDateTime(datos["FECHACAD"].ToString().Substring(6, 2) + "/" + datos["FECHACAD"].ToString().Substring(4, 2) + "/" + datos["FECHACAD"].ToString().Substring(0, 4));
                        //DGDatos2.Rows.Add(datos["TARIMA"].ToString(), datos["NUM_LOTE"].ToString(), datos["NUM_CAJAS"], datos["CAJAS_SUR"], "", false, 0, 0, mFEC, Convert.ToDateTime(datos["FECHA"]).ToString("dd"));
                        DGDatos2.Rows.Add(datos["TARIMA"].ToString(), datos["NUM_LOTE"].ToString(), datos["NUM_CAJAS"], datos["CAJAS_SUR"], true, mFEC, datos["FECHA"].ToString(), "", datos["ConseReimp"].ToString());
                        //BtnAct.Visible = true;
                    }
                }
                if (LblTipo.Text == "PTC")
                {
                    string Cadena = "Select TARIMA,'' AS NUM_LOTE,ETIQUETA,SURTIDO, PTI_FECHA, FECHA_CAD, LOTE, isnull(ConseReimp, 0) as ConseReimp FROM TB_DET_TRAZABILIDAD WHERE RECIBO = @folio AND PROD_CLAVE = @prod ORDER BY TARIMA";
                    DGDatos2.Rows.Clear();
                    SqlCommand cmd;
                    cmd = new SqlCommand(Cadena);
                    cmd.Connection = thisConnecion;
                    cmd.Parameters.Add("@folio", SqlDbType.VarChar).Value = TxtFol.Text;
                    cmd.Parameters.Add("@prod", SqlDbType.VarChar).Value = DGDatos.CurrentRow.Cells["CVE"].Value.ToString();
                    SqlDataReader datos;
                    datos = cmd.ExecuteReader();
                    while (datos.Read())
                    {
                        //mFec= (datos["NUM_LOTE"].ToString().Trim().Length > 0) ? (datos["NUM_LOTE"].ToString().Substring(datos["NUM_LOTE"].ToString().Length - 6, 5)) : "";
                        //if (Convert.ToString(datos["FECHACAD"]) != "NULL")
                        string mmfec = "";
                        if (datos["FECHA_CAD"].ToString().Trim().Length > 0)
                        {

                            try
                            {
                                mmfec = datos["FECHA_CAD"].ToString().Trim().Substring(0, 2).PadLeft(2, '0') + "/" + datos["FECHA_CAD"].ToString().Trim().Substring(3, 2).PadLeft(2, '0') + "/" + datos["FECHA_CAD"].ToString().Trim().Substring(6, 4);

                            }
                            catch
                            {
                                mmfec = datos["FECHA_CAD"].ToString().Trim().Substring(0, 2).PadLeft(2, '0') + "/" + datos["FECHA_CAD"].ToString().Trim().Substring(3, 2).PadLeft(2, '0') + "/" + datos["FECHA_CAD"].ToString().Trim().Substring(6, 2);

                            }
                            //DateTime mFEC = Convert.ToDateTime(mmfec);
                        }
                        //DGDatos2.Rows.Add(datos["TARIMA"].ToString(), datos["NUM_LOTE"].ToString(), datos["NUM_CAJAS"], datos["CAJAS_SUR"], "", false, 0, 0, mFEC, Convert.ToDateTime(datos["FECHA"]).ToString("dd"));
                        DGDatos2.Rows.Add(datos["TARIMA"].ToString(), datos["NUM_LOTE"].ToString(), datos["ETIQUETA"], datos["SURTIDO"], true
                            , mmfec, datos["PTI_FECHA"], datos["LOTE"], datos["ConseReimp"].ToString());
                        //BtnAct.Visible = true;
                    }
                }
                if (thisConnecion.State == ConnectionState.Open)
                {
                    thisConnecion.Close();
                }
            }
        }

        private static string Corta(string s, int max)
        {
            s = s ?? "";
            return s.Length <= max ? s : s.Substring(0, max);
        }

        private void BtnImp_Click(object sender, EventArgs e)
        {
            if (txtmotivo.Text.Length == 0) {
                MessageBox.Show("Favor de Ingresar un Motivo Valido");
                return;
            }

            if (RbtCamionetas.Checked == false && RbtTrailer.Checked == false) {
                MessageBox.Show("Favor de Selecionar si se autorizara para trailers, o para camionetas");
                return;
            }
            string estatus = RbtCamionetas.Checked ? "C" : "A";
            for (int j = 0; j < DGDatos2.Rows.Count; j++)
            {
                string Autorizar = Convert.ToString(DGDatos2.Rows[j].Cells["AUTORIZADO"].Value).Trim();
                if (Autorizar == "True")
                {
                    string var_pro = DGDatos.CurrentRow.Cells["CVE"].Value.ToString();
                    string var_tarima = DGDatos2.Rows[j].Cells["TARIMA"].Value.ToString();
                    string consulta;

                    if (LblTipo.Text == "PTP")
                        consulta = "UPDATE tb_det_eti_final SET preautorizado = @estatus WHERE folio = @folio AND cve_prod = @prod AND TARIMA = @tarima";
                    else if (LblTipo.Text == "PTC")
                        consulta = "UPDATE tb_det_trazabilidad SET preautorizado = @estatus WHERE Recibo = @folio AND prod_clave = @prod AND TARIMA = @tarima AND tipo = 'PTC'";
                    else
                        continue;

                    if (thisConnecion.State == ConnectionState.Closed)
                    {
                        thisConnecion.Open();
                    }
                    SqlTransaction tran = thisConnecion.BeginTransaction();
                    try
                    {
                        using (SqlCommand cmnd1 = new SqlCommand(consulta, thisConnecion, tran))
                        {
                            cmnd1.Parameters.Add("@estatus", SqlDbType.VarChar).Value = estatus;
                            cmnd1.Parameters.Add("@folio", SqlDbType.VarChar).Value = TxtFol.Text;
                            cmnd1.Parameters.Add("@prod", SqlDbType.VarChar).Value = var_pro;
                            cmnd1.Parameters.Add("@tarima", SqlDbType.VarChar).Value = var_tarima;
                            cmnd1.ExecuteNonQuery();
                        }

                        string cadenaregmov = "INSERT INTO tb_registro_movimientos (fecha, nom_compu, nom_usu, tipo_mov, op_clave, folio, detalle, sistema, mov_folio, Arm_solicita, usuario_autoriza, motivo) " +
                                    "VALUES (GETDATE(), @compu, @usu, 'PreAutor', '3.18', @folio, @detalle, 'SISGAB', @folio, '', '', @motivo)";
                        using (SqlCommand cmdent = new SqlCommand(cadenaregmov, thisConnecion, tran))
                        {
                            cmdent.Parameters.Add("@compu", SqlDbType.VarChar).Value = Environment.MachineName.Trim();
                            cmdent.Parameters.Add("@usu", SqlDbType.VarChar).Value = Utilerias.Class1.Usu_login ?? "";
                            cmdent.Parameters.Add("@folio", SqlDbType.VarChar).Value = TxtFol.Text;
                            cmdent.Parameters.Add("@detalle", SqlDbType.VarChar).Value = Corta("PREAUTORIZACION FOLIO " + TxtFol.Text + ", Producto: " + var_pro + " , Tarima: " + var_tarima + " Motivo: " + txtmotivo.Text, 200);
                            cmdent.Parameters.Add("@motivo", SqlDbType.VarChar).Value = Corta(txtmotivo.Text, 50);
                            cmdent.ExecuteNonQuery();
                        }
                        tran.Commit();
                    }
                    catch (Exception ex)
                    {
                        tran.Rollback();
                        MessageBox.Show("Error al preautorizar la tarima " + var_tarima + ": " + ex.Message);
                        return;
                    }
                    finally
                    {
                        if (thisConnecion.State == ConnectionState.Open)
                        {
                            thisConnecion.Close();
                        }
                    }
                }
            }
            MessageBox.Show("FOLIOS AUTORIZADOS CORRECTAMENTE");
            DGDatos2.Rows.Clear();
            DGDatos.Rows.Clear();
            txtmotivo.Text = "";
            LblSup.Text = ".....";
            LblFec.Text = "  /  / ";
            LblDia.Text = "0";
            LblTur.Text = "0";
            LblLin.Text = "0";
            TxtFol.Text = "";
        }
    }
}
