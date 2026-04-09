using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Web;
using System.Web.Mvc;
using OfficeOpenXml;
using System.Configuration;
using System;
using System.Globalization;

namespace Vales_Actualizado.Controllers
{
    public class HomeController : Controller
    {
        private readonly string connectionString = ConfigurationManager.ConnectionStrings["DefaultConnection"].ConnectionString;
        public ActionResult Index()
        {
            Session.Clear();
            return View();            
        }
        // Función que se encarga de tomar los datos del Excel y almacenarlos en una tabla en el server
        [HttpPost]
        public ActionResult Upload(IEnumerable<HttpPostedFileBase> files)
        {            
            if (files != null && files.Any())
            {                
                foreach (var file in files)
                {
                    if (file != null && file.ContentLength > 0)
                    {
                        ExcelPackage.LicenseContext = LicenseContext.NonCommercial;                        
                        try
                        {
                            using (var package = new ExcelPackage(file.InputStream))
                            {
                                var worksheet = package.Workbook.Worksheets.First();
                                var startRow = 2;
                                var rowCount = worksheet.Dimension.Rows;
                                var dataTable = EstructuraTabla(worksheet);

                                for (int row = startRow; row <= rowCount; row++)
                                {
                                    var dataRow = dataTable.NewRow();
                                    LlenarColumnas(dataRow, worksheet, row);
                                    dataTable.Rows.Add(dataRow);
                                }

                                //Elimina los datos anteriores para evitar la sobrecarga de informacion y solo almacenar la que se utilizara
                                using (var connection = new SqlConnection(connectionString))
                                {
                                    connection.Open();
                                    var deleteCommand = new SqlCommand("TRUNCATE TABLE TRANSACCIONES_VALERA", connection);
                                    deleteCommand.ExecuteNonQuery();
                                }

                                //Almacena de forma efecctiva y rapida en SQL con SQL Bulk 
                                using (var sqlBulk = new SqlBulkCopy(connectionString))
                                {
                                    sqlBulk.DestinationTableName = "[TEST].[dbo].[TRANSACCIONES_VALERA]";
                                    sqlBulk.WriteToServer(dataTable);
                                }

                                TempData["Message"] = "Los datos se han cargado correctamente";
                                TempData["status"] = "success";

                                Session["UploadedFile"] = file;
                            }
                        }
                        catch (Exception ex)
                        {
                            TempData["Message"] = $"Error al cargar los datos: {ex.Message}";
                            TempData["status"] = "error";
                        }
                    }
                }
            }
            else
            {
                TempData["Message"] = "Por favor, seleccione uno o más archivos a cargar.";
                TempData["status"] = "info";
            }

            return RedirectToAction("Index");
        }

        //Sube el excel del banco
        [HttpPost]
        public ActionResult UploadExcel(IEnumerable<HttpPostedFileBase> files)
        {
            if (files != null && files.Any())
            {
                foreach (var file in files)
                {
                    if (file != null && file.ContentLength > 0)
                    {
                        ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

                        try
                        {
                            using (var package = new ExcelPackage(file.InputStream))
                            {
                                var worksheet = package.Workbook.Worksheets.First();
                                var startRow = 2;
                                var rowCount = worksheet.Dimension.Rows;

                                var dataTable = EstructuraTabla(worksheet);

                                for (int row = startRow; row < rowCount; row++)
                                {
                                    var dataRow = dataTable.NewRow();
                                    LlenarColumnas(dataRow, worksheet, row);
                                    dataTable.Rows.Add(dataRow);
                                }

                                //Elimina los datos anteriores para evitar la sobrecarga de informacion y solo almacenar la que se utilizara
                                //using (var connection = new SqlConnection(connectionString))
                                //{
                                //    connection.Open();
                                //    var deleteCommand = new SqlCommand("TRUNCATE TABLE TRANSACCIONES_VALERA", connection);
                                //    deleteCommand.ExecuteNonQuery();
                                //}

                                //Almacena de forma efecctiva y rapida en SQL con SQL Bulk 
                                using (var sqlBulk = new SqlBulkCopy(connectionString))
                                {
                                    sqlBulk.DestinationTableName = "[TEST].[dbo].[TempMovimientosF]";
                                    sqlBulk.WriteToServer(dataTable);
                                }


                                TempData["Message"] = "Los datos se han cargado correctamente";
                                TempData["status"] = "success";

                                Session["UploadedFile"] = file;
                            }
                        }
                        catch (Exception ex)
                        {
                            TempData["Message"] = $"Error al cargar los datos: {ex.Message}";
                            TempData["status"] = "error";
                        }
                    }
                }
            }
            else
            {
                TempData["Message"] = "Por favor, seleccione uno o más archivos a cargar.";
                TempData["status"] = "info";
            }

            return RedirectToAction("Index");
        }

        private DataTable EstructuraTabla(ExcelWorksheet worksheet)
        {
            var dataTable = new DataTable();

            ExcelWorksheet ExcelWorksheet = worksheet;

            dataTable.Columns.Add("ID");
            dataTable.Columns.Add("GRUPO");
            dataTable.Columns.Add("FORMATO");
            dataTable.Columns.Add("NOMBRE_FORMATO");
            dataTable.Columns.Add("NOMBRE_AFILIACION");
            dataTable.Columns.Add("AFILIACION");
            dataTable.Columns.Add("FECHA_TRANSACCION", typeof(DateTime));
            dataTable.Columns.Add("FECHA_LIQUIDACION", typeof(DateTime));
            dataTable.Columns.Add("MONTO_TRANSACCION", typeof(decimal));
            dataTable.Columns.Add("TARJETA");
            dataTable.Columns.Add("BIN");
            dataTable.Columns.Add("AUTORIZACION");
            dataTable.Columns.Add("NUMERO_FACTURA");
            dataTable.Columns.Add("PRODUCTO");            
            return dataTable;
        }
        
        private void LlenarColumnas(DataRow dataRow, ExcelWorksheet worksheet, int row)
        {            
            int id = 1;
            if (dataRow?.Table != null)
            {
                id = dataRow.Table.Rows.Count + 1;
            }

            if (worksheet.Cells[1, 1].Text == "GRUPO")
            {
                dataRow["ID"] = id;
                dataRow["GRUPO"] = worksheet.Cells[row, 1].Text.Trim();
                dataRow["FORMATO"] = worksheet.Cells[row, 2].Text.Trim();                
                dataRow["NOMBRE_FORMATO"] = DBNull.Value;                
                dataRow["NOMBRE_AFILIACION"] = DBNull.Value;
                dataRow["AFILIACION"] = worksheet.Cells[row, 5].Text.Trim();
                string textoFecha = worksheet.Cells[row, 6].GetValue<string>()?.Trim();
                string textoFechaLiquidacion = worksheet.Cells[row, 7].GetValue<string>()?.Trim();
                DateTime fechaConvertida;
                DateTime fechaLiquidacionConvertida;

                try
                {
                    fechaConvertida = ConvertMonth(textoFecha);
                    dataRow["FECHA_TRANSACCION"] = fechaConvertida;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"No se pudo convertir la fecha de transacción: {textoFecha}. Error: {ex.Message}");
                    dataRow["FECHA_TRANSACCION"] = DBNull.Value;
                }

                try
                {
                    fechaLiquidacionConvertida = ConvertMonth(textoFechaLiquidacion);
                    dataRow["FECHA_LIQUIDACION"] = fechaLiquidacionConvertida;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"No se pudo convertir la fecha de liquidación: {textoFechaLiquidacion}. Error: {ex.Message}");
                    dataRow["FECHA_LIQUIDACION"] = DBNull.Value;
                }

                dataRow["MONTO_TRANSACCION"] = (worksheet.Cells[row, 8].GetValue<decimal>());
                dataRow["TARJETA"] = worksheet.Cells[row, 9].Text.Trim();
                dataRow["BIN"] = worksheet.Cells[row, 10].Text.Trim();
                dataRow["AUTORIZACION"] = worksheet.Cells[row, 11].Text.Trim();
                dataRow["NUMERO_FACTURA"] = worksheet.Cells[row, 12].Text.Trim();
                dataRow["PRODUCTO"] = worksheet.Cells[row, 13].Text.Trim();
            }

            else if (worksheet.Cells[1, 1].Text == "No. Comercio") //segundo formato
            {
                dataRow["ID"] = id;
                dataRow["GRUPO"] = DBNull.Value;
                dataRow["FORMATO"] = DBNull.Value;
                dataRow["NOMBRE_FORMATO"] = DBNull.Value;
                dataRow["NOMBRE_AFILIACION"] = worksheet.Cells[row, 2].Text.Trim();
                dataRow["AFILIACION"] = worksheet.Cells[row, 1].Text.Trim();
                dataRow["FECHA_TRANSACCION"] = DateTime.Parse(worksheet.Cells[row, 6].Text.Trim());
                dataRow["FECHA_LIQUIDACION"] = DBNull.Value;
                dataRow["MONTO_TRANSACCION"] = (worksheet.Cells[row, 5].GetValue<decimal>());
                dataRow["TARJETA"] = worksheet.Cells[row, 3].Text.Trim();
                dataRow["BIN"] = DBNull.Value;
                dataRow["AUTORIZACION"] = worksheet.Cells[row, 7].Text.Trim();
                dataRow["NUMERO_FACTURA"] = worksheet.Cells[row, 4].Text.Trim();
                dataRow["PRODUCTO"] = DBNull.Value;
            }

            else if (worksheet.Cells[1, 1].Text == "AFILIACION")
            {
                dataRow["ID"] = id;
                dataRow["GRUPO"] = DBNull.Value;
                dataRow["FORMATO"] = DBNull.Value;
                dataRow["NOMBRE_FORMATO"] = worksheet.Cells[row, 9].Text.Trim();
                dataRow["NOMBRE_AFILIACION"] = worksheet.Cells[row, 2].Text.Trim();
                dataRow["AFILIACION"] = worksheet.Cells[row, 1].Text.Trim();
                //dataRow["FECHA_TRANSACCION"] = DateTime.Parse(worksheet.Cells[row, 3].Text.Trim());
                if (worksheet.Cells[row, 3] == null)
                {
                    dataRow["FECHA_TRANSACCION"] = DBNull.Value;
                }
                else
                {
                    dataRow["FECHA_TRANSACCION"] = DateTime.Parse(worksheet.Cells[row, 3].Text.Trim());
                }

                if (worksheet.Cells[row, 4] == null)
                {
                    dataRow["FECHA_LIQUIDACION"] = DBNull.Value;
                }
                else
                {
                    dataRow["FECHA_LIQUIDACION"] = DateTime.Parse(worksheet.Cells[row, 4].Text.Trim());
                }

                dataRow["MONTO_TRANSACCION"] = (worksheet.Cells[row, 5].GetValue<decimal>());
                dataRow["TARJETA"] = worksheet.Cells[row, 6].Text.Trim();
                dataRow["BIN"] = DBNull.Value;
                dataRow["AUTORIZACION"] = worksheet.Cells[row, 7].Text.Trim();

                if (worksheet.Cells[row, 8] == null)
                {
                    dataRow["NUMERO_FACTURA"] = DBNull.Value;
                }
                else
                {
                    dataRow["NUMERO_FACTURA"] = worksheet.Cells[row, 8].Text.Trim();
                }
                dataRow["PRODUCTO"] = DBNull.Value;
            }

            else if (worksheet.Cells[1, 1].Text == "IdAfiliado")
            {
                dataRow["ID"] = id;
                dataRow["GRUPO"] = DBNull.Value;
                dataRow["FORMATO"] = DBNull.Value;
                dataRow["NOMBRE_FORMATO"] = DBNull.Value;
                dataRow["NOMBRE_AFILIACION"] = worksheet.Cells[row, 2].Text.Trim();
                dataRow["AFILIACION"] = worksheet.Cells[row, 1].Text.Trim();

                string FechaTexto = worksheet.Cells[row, 6].GetValue<string>()?.Trim();                
                DateTime fechaConvertida;                

                try
                {
                    fechaConvertida = ConvertDate(FechaTexto);
                    dataRow["FECHA_TRANSACCION"] = fechaConvertida;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"No se pudo convertir la fecha de transacción: {FechaTexto}. Error: {ex.Message}");
                    dataRow["FECHA_TRANSACCION"] = DBNull.Value;
                }

                try
                {
                    fechaConvertida = ConvertDate(FechaTexto);
                    dataRow["FECHA_LIQUIDACION"] = fechaConvertida;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"No se pudo convertir la fecha de transacción: {FechaTexto}. Error: {ex.Message}");
                    dataRow["FECHA_LIQUIDACION"] = DBNull.Value;
                }

                dataRow["MONTO_TRANSACCION"] = (worksheet.Cells[row, 13].GetValue<decimal>());
                dataRow["TARJETA"] = worksheet.Cells[row, 4].Text.Trim();
                dataRow["BIN"] = DBNull.Value;

                string autorizacion = worksheet.Cells[row, 11].GetValue<string>()?.Trim();
                string autorizacionNueva;

                if (autorizacion.Length < 6)
                    {
                        autorizacionNueva = AddZero(autorizacion);
                        dataRow["AUTORIZACION"] = autorizacionNueva;
                    }
                    else
                    {
                        dataRow["AUTORIZACION"] = autorizacion;
                    }                

                
                dataRow["NUMERO_FACTURA"] = DBNull.Value;
                dataRow["PRODUCTO"] = DBNull.Value;
            }

        }    

        // Función que se encarga de convertir la fecha del Excel a un formato legible y comparable con la Base de datos "yyyy-MM-dd"
        private DateTime ConvertMonth(string FechaTexto)
        {
            string[] meses = { "ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC" };
            int _MM = Array.FindIndex(meses, mes => mes == FechaTexto.Substring(3, 3)) + 1;

            if (_MM == 0)
            {
                throw new ArgumentException("Mes no válido en la fecha: " + FechaTexto);
            }

            string formattedDate = FechaTexto.Substring(0, 2) + "-" + _MM.ToString("D2") + "-" + FechaTexto.Substring(7);
            return DateTime.ParseExact(formattedDate, "dd-MM-yy", CultureInfo.InvariantCulture);
        }

        private DateTime ConvertDate(string FechaTexto)
        {
            // Parse the input string to DateTime, then set time to 00:00:00.000
            DateTime parsedDate = DateTime.ParseExact(FechaTexto, "yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture);
            return new DateTime(parsedDate.Year, parsedDate.Month, parsedDate.Day, 0, 0, 0, 0);
        }

        private string AddZero(string autorizacion)
        {
            if (string.IsNullOrEmpty(autorizacion))
                return autorizacion;

            if (autorizacion.Length < 6)
                return autorizacion.PadLeft(6, '0');
            else
                return autorizacion;
        }

        //Funcion que se encarga de extraer los datos de la DB y almacenarlos en una tabla nueva 
        [HttpPost]
        public ActionResult CreateTempTable(string startDate, string endDate)
        {
            try
            {
                DateTime startDateParsed = DateTime.ParseExact(startDate, "yyyy-MM-dd", CultureInfo.InvariantCulture);
                DateTime endDateParsed = DateTime.ParseExact(endDate, "yyyy-MM-dd", CultureInfo.InvariantCulture);

                string query = @"TRUNCATE TABLE TempMovimientosF;
                                INSERT INTO TempMovimientosF (AUTORIZACION, TARJETA, FECHA_COMPRA, FECHA_FIN, IMPORTE, SUCURSAL)
                                SELECT
                                    FOLIOPROVEEDOR,
                                    REFERENCIA,
                                    CONVERT(DATE, FECHA, 23),
                                    CONVERT(DATE, FECHA_CORTE, 23),
                                    IMPORTE, 
                                    SUCURSAL
                                FROM [TSER01\MSSQLSERVER2K8R2].[SERVICIOSFINANCIEROS].[dbo].[movimientosF] WITH (readuncommitted)
                                WHERE FECHA BETWEEN @StartDate AND @EndDate";

                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();
                    using (SqlCommand command = new SqlCommand(query, connection))
                    {
                        command.Parameters.AddWithValue("@StartDate", startDateParsed);
                        command.Parameters.AddWithValue("@EndDate", endDateParsed);
                        command.CommandTimeout = 100000;

                        int rowsAffected = command.ExecuteNonQuery();
                        Console.WriteLine($"Rows affected: {rowsAffected}");
                        if (rowsAffected == 0)
                        {
                            Console.WriteLine("No se insertaron datos en la tabla");
                        }
                    }
                }

                //ViewBag.Message = "Los rangos de fechas se han cargado.";
                //ViewBag.Status = "success";
                TempData["Message"] = "Los rangos de fechas se han cargado.";
                TempData["Status"] = "success";
            }
            catch (Exception)
            {
                //ViewBag.Message = $"Error al cargar fechas";
                //ViewBag.Status = "error";
                TempData["Message"] = "Error al cargar fechas";
                TempData["Status"] = "error";
            }

            return RedirectToAction("index");
        }

        //Funcion que se encarga de comparar todos los registros existentes de la base de datos con los del Excel
        [HttpPost]
        public ActionResult CompararExistentes(string cookieValue, string NomArchivo)
        {            
            try
            {
                string query = @"SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED;
                                SELECT DISTINCT
                                    L.AFILIACION,
                                    CONVERT(varchar, L.FECHA_TRANSACCION, 23) AS FECHA,
                                    L.MONTO_TRANSACCION,
                                    L.AUTORIZACION,
                                    L.TARJETA
                                FROM 
                                    TRANSACCIONES_VALERA AS L
                                INNER JOIN 
                                    TempMovimientosF AS T
                                    ON T.IMPORTE = L.MONTO_TRANSACCION
                                    AND CONVERT(INT, CONVERT(varchar, T.FECHA_COMPRA, 112)) = CONVERT(INT, CONVERT(varchar, L.FECHA_TRANSACCION, 112)) 
                                    --AND LEFT(LTRIM(RTRIM(T.TARJETA)), 4) = LEFT(LTRIM(RTRIM(L.TARJETA)), 4)
                                    AND RIGHT(LTRIM(RTRIM(T.TARJETA)), 2) = RIGHT(LTRIM(RTRIM(L.TARJETA)), 2)
                                    AND T.AUTORIZACION = L.AUTORIZACION
                                ORDER BY 
                                    L.AFILIACION, FECHA ASC;";

                DataTable resultados = ExecuteQuery(query);
                byte[] excelData = GenerateExcel(resultados);

                //ControllerContext.HttpContext.Response.Cookies.Add(new HttpCookie("dlc", cookieValue));

                var uploadedFile = Session["UploadedFile"] as HttpPostedFileBase;

                if (!string.IsNullOrEmpty(cookieValue))
                {
                    var httpCookie = new HttpCookie("dlc", cookieValue)
                    {
                        //Expires = DateTime.Now.AddMinutes(1), // Expira en 1 minuto
                        Expires = DateTime.Now.AddMinutes(30),
                        Path = "/"
                    };
                    ControllerContext.HttpContext.Response.Cookies.Add(httpCookie);
                }
                return File(excelData, $"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "Total Encontrados " + NomArchivo + ".xlsx");
            }

            catch (Exception ex)
            {
                TempData["Message"] = $"Error al descargar el archivo: {ex.Message}";
                TempData["Status"] = "error";
                return View("Index");
            } 
       
        }

        //Funcion que se encarga de comparar todos los registros que no existenten de la base de datos con los del Excel
        [HttpPost]
        public ActionResult CompararNoExistentes(string cookieValue2, string NomArchivo)
        {
            try
            {
                string query = @"SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED;
                        SELECT DISTINCT
                            L.AFILIACION,
                            CONVERT(varchar, L.FECHA_TRANSACCION, 23) AS FECHA,
                            L.MONTO_TRANSACCION,
                            L.AUTORIZACION,
                            L.TARJETA
                        FROM 
                            TRANSACCIONES_VALERA AS L
                        LEFT JOIN 
                            TempMovimientosF AS T
                            ON T.IMPORTE = L.MONTO_TRANSACCION
                            AND LEFT(T.TARJETA, 4) = LEFT(L.TARJETA, 4)
                            AND RIGHT(LTRIM(RTRIM(T.TARJETA)), 2) = RIGHT(LTRIM(RTRIM(L.TARJETA)), 2)
                            AND T.AUTORIZACION = L.AUTORIZACION
	                        WHERE 
                            T.TARJETA IS NULL
                        ORDER BY 
                            L.AFILIACION, FECHA ASC;";

                DataTable resultados = ExecuteQuery(query);
                byte[] excelData = GenerateExcel(resultados);

                //ControllerContext.HttpContext.Response.Cookies.Add(new HttpCookie("dlc", cookieValue2));
                     
                var uploadedFile = Session["UploadedFile"] as HttpPostedFileBase;

                if (!string.IsNullOrEmpty(cookieValue2))
                {
                    var httpCookie = new HttpCookie("dlc", cookieValue2)
                    {
                        //Expires = DateTime.Now.AddMinutes(1), // Expira en 1 minuto
                        Expires = DateTime.Now.AddSeconds(10),
                        Path = "/"
                    };
                    ControllerContext.HttpContext.Response.Cookies.Add(httpCookie);
                }
                return File(excelData, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", $"Total No Encontrados " + NomArchivo + ".xlsx");
            }
            catch (Exception ex)
            {
                TempData["Message"] = $"Error al descargar el archivo: {ex.Message}";
                TempData["Status"] = "error";
                return View("Index");
            }
        }


        //Funcion que se encarga de ejecutar las consultas de comparaciones 
        private DataTable ExecuteQuery(string query)
        {
            DataTable dt = new DataTable();
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                using (SqlCommand cmd = new SqlCommand(query, connection))
                {
                    cmd.CommandTimeout = 10000; //Tiempo de espera
                    SqlDataAdapter da = new SqlDataAdapter(cmd);
                    da.Fill(dt);
                }

                connection.Close();
            }
            return dt;
        }

        //Funcion que se encarga de crear el Excel
        private byte[] GenerateExcel(DataTable dataTable)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            using (ExcelPackage package = new ExcelPackage())
            {
                ExcelWorksheet worksheet = package.Workbook.Worksheets.Add("Sheet1");
                worksheet.Cells["A1"].LoadFromDataTable(dataTable, true);
                return package.GetAsByteArray();
            } 
        }
    }
}
