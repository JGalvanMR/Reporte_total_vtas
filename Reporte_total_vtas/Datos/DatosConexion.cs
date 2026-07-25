using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Data;


namespace Reporte_total_vtas.Datos
{
    class DatosConexion
    {
        SqlConnection thisConnection = new SqlConnection(Utilerias.Class1.ConnectionString);


        public void AbrirConexion()
        {
            thisConnection.Open();
        }

        private void CerrarConexion()
        {
            thisConnection.Close();
        }


        public DataTable DataTableSqlCosulta(string Consulta)
        {

            DataTable dt = new DataTable();
            SqlCommand cmd = new SqlCommand(Consulta, thisConnection);
            SqlDataAdapter da = new SqlDataAdapter(cmd);
            da.Fill(dt);
            //thisConnection.Close();
            return dt;

        }

        public void EjectutarSqlConsulta(string Consulta)
        {
            thisConnection.Open();
            SqlCommand cmd = new SqlCommand(Consulta, thisConnection);
            cmd.ExecuteNonQuery();
            thisConnection.Close();

        }
    }
}
