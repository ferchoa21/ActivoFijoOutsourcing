using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.IO;

namespace ActivoFijoOutsourcing
{
    class Log
    {

        private static string path_logs = AppDomain.CurrentDomain.BaseDirectory + "Logs";
        private static string ext = ".s21";
        private static string tam_max_mb = "5";

        public static void grabarLog(string carpeta, string nombre_log, string metodo, string mensaje, string detalle)
        {
            try
            {
                verificarRuta(path_logs);
                Renombrar(carpeta, nombre_log);

                StreamWriter log;

                if (carpeta.Equals(""))
                    log = new StreamWriter(path_logs + "/" + nombre_log + ext, true);
                else
                {
                    verificarRuta(path_logs + "/" + carpeta);
                    log = new StreamWriter(path_logs + "/" + carpeta + "/" + nombre_log + ext, true);
                }

                log.WriteLine("Fecha: " + DateTime.Now.ToString("dd-MM-yyyy HH:mm:ss:fff"));
                log.WriteLine("Método: " + metodo);
                log.WriteLine("Mensaje Simple: " + mensaje);
                log.WriteLine("Detalle: " + detalle);
                log.WriteLine("================================");

                log.Close();
            }
            catch (Exception ex)
            {
                Console.WriteLine(ex.ToString());
            }

        }

        public static void grabarLogSimple(string carpeta, string nombre_log, string datos)
        {
            try
            {
                verificarRuta(path_logs);
                Renombrar(carpeta, nombre_log);

                StreamWriter log;

                if (carpeta.Equals(""))
                    log = new StreamWriter(path_logs + "/" + nombre_log + ext, true);
                else
                {
                    verificarRuta(path_logs + "/" + carpeta);
                    log = new StreamWriter(path_logs + "/" + carpeta + "/" + nombre_log + ext, true);
                }

                string cadena = "";

                cadena += DateTime.Now.ToString("dd-MM-yyyy HH:mm:ss:fff") + "\t >>> \t";
                cadena += datos;

                log.WriteLine(cadena);
                log.Close();
            }
            catch (Exception ex)
            {
                Console.WriteLine(ex.ToString());
            }

        }

        /// <summary>
        /// Si no existe el directorio físico, lo crea
        /// </summary>
        /// <param name="path"></param>
        private static void verificarRuta(string path)
        {
            try
            {
                if (!Directory.Exists(path))
                    Directory.CreateDirectory(path);
            }
            catch (Exception)
            {
            }
        }

        /// <summary>
        /// Creación de backups para que el archivo no sea tan grande y demore al leer
        /// </summary>
        /// <param name="carpeta"></param>
        /// <param name="nombre_log"></param>
        private static void Renombrar(string carpeta, string nombre_log)
        {
            try
            {
                string ruta;
                if (carpeta.Equals(""))
                    ruta = path_logs + "\\" + nombre_log + ext;
                else
                    ruta = path_logs + "\\" + carpeta + "\\" + nombre_log + ext;

                if (File.Exists(ruta))
                {
                    long length = new FileInfo(ruta).Length;

                    int max_size = -1;

                    try
                    {
                        max_size = int.Parse(tam_max_mb);
                        max_size *= 1000000;
                    }
                    catch (Exception)
                    {
                        max_size = -1;
                    }

                    if (max_size != -1)
                    {
                        if (length > max_size)
                        {
                            string fecha = DateTime.Now.ToString("dd-MM-yyyy HH:mm:ss:fff");
                            fecha = fecha.Replace(":", "-");
                            File.Move(ruta, path_logs + "\\" + carpeta + "\\" + nombre_log + "_hasta_" + fecha + ext);
                        }
                    }
                }
            }
            catch (Exception)
            {
            }
        }

    }
}
