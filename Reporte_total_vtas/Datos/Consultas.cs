using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Data;


namespace Reporte_total_vtas.Datos
{
    class Consultas
    {
        DatosConexion con = new DatosConexion();
        public DataTable ConsultarFechasSemana(int Semana, int Anio) 
        {
            return con.DataTableSqlCosulta("SELECT FECHA1, FECHA2 FROM TB_CAT_semanas WHERE SEMANA = "+Semana+" AND ANO = "+Anio+"");        
        }
    }
}
