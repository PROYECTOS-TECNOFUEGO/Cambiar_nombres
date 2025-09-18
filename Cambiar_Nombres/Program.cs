using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;

class Program
{
    static void Main(string[] args)
    {
        // Ruta del directorio donde están los archivos a renombrar
        Console.WriteLine("Ingrese la ruta del directorio donde se encuentran los archivos:");
        string rutaArchivos = Console.ReadLine();

        // Buscar automáticamente el archivo Excel en el directorio
        string[] archivosExcel = Directory.GetFiles(rutaArchivos, "*.xlsx");
        if (archivosExcel.Length == 0)
        {
            Console.WriteLine("No se encontró ningún archivo Excel en el directorio.");
            return;
        }

        // Si hay más de un archivo Excel, mostrar opciones
        string rutaCedulas;
        if (archivosExcel.Length > 1)
        {
            Console.WriteLine("Se encontraron varios archivos Excel:");
            for (int i = 0; i < archivosExcel.Length; i++)
            {
                Console.WriteLine($"{i + 1}. {Path.GetFileName(archivosExcel[i])}");
            }
            Console.Write("Seleccione el número de archivo a usar: ");
            int seleccion;
            while (!int.TryParse(Console.ReadLine(), out seleccion) || seleccion < 1 || seleccion > archivosExcel.Length)
            {
                Console.Write("Selección inválida. Intente de nuevo: ");
            }
            rutaCedulas = archivosExcel[seleccion - 1];
        }
        else
        {
            rutaCedulas = archivosExcel[0];
        }

        Console.WriteLine($"\nUtilizando archivo: {Path.GetFileName(rutaCedulas)}");

        if (Directory.Exists(rutaArchivos) && File.Exists(rutaCedulas))
        {
            Console.WriteLine("\nLeyendo el archivo de Excel...");
            // Leer el archivo de Excel y cargar las cédulas y nombres en un diccionario
            Dictionary<string, string> cedulasNombres = new Dictionary<string, string>();
            using (var workbook = new XLWorkbook(rutaCedulas))
            {
                var worksheet = workbook.Worksheet(1); // Leer la primera hoja
                foreach (var row in worksheet.RowsUsed())
                {
                    var cedula = row.Cell(1).GetValue<string>().Trim(); // Primera columna: cédula
                    var nombre = row.Cell(2).GetValue<string>().Trim(); // Segunda columna: nombre
                    Console.WriteLine($"Cédula: {cedula}, Nombre: {nombre}"); // Diagnóstico
                    cedulasNombres[cedula] = nombre;
                }
            }
            Console.WriteLine("\nArchivo de Excel cargado correctamente.");

            // Obtener todos los archivos en el directorio especificado
            string[] archivos = Directory.GetFiles(rutaArchivos);
            foreach (string archivo in archivos)
            {
                string nombreArchivo = Path.GetFileNameWithoutExtension(archivo); // Obtener el nombre sin extensión
                string extension = Path.GetExtension(archivo); // Obtener la extensión del archivo

                // Ignorar archivos Excel
                if (extension.ToLower() == ".xlsx")
                    continue;

                // Verificar si el nombre del archivo comienza con "cc-"
                if (nombreArchivo.StartsWith("CC "))
                {
                    // Extraer la cédula quitando el prefijo "cc-"
                    string cedula = nombreArchivo.Substring(3);

                    Console.WriteLine($"Procesando archivo: {nombreArchivo + extension}"); // Diagnóstico

                    // Buscar si la cédula existe en el diccionario
                    if (cedulasNombres.ContainsKey(cedula))
                    {
                        string nuevoNombre = cedulasNombres[cedula]; // Obtener el nombre asociado a la cédula
                        string nuevaRuta = Path.Combine(rutaArchivos, nuevoNombre + extension);

                        try
                        {
                            // Renombrar el archivo
                            File.Move(archivo, nuevaRuta);
                            Console.WriteLine($"Archivo renombrado: {nombreArchivo + extension} -> {nuevoNombre + extension}");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error al renombrar el archivo {nombreArchivo + extension}: {ex.Message}");
                        }
                    }
                    else
                    {
                        Console.WriteLine($"No se encontró coincidencia para la cédula {cedula}. Archivo omitido.");
                    }
                }
            }
            Console.WriteLine("\nProceso completado. Todos los archivos han sido procesados.");
        }
        else
        {
            if (!Directory.Exists(rutaArchivos))
                Console.WriteLine("La ruta del directorio especificado no existe.");
            if (!File.Exists(rutaCedulas))
                Console.WriteLine("El archivo Excel no existe en la ruta especificada.");
        }
    }
}