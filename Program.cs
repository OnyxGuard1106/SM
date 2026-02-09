using ClosedXML.Excel;
using ClosedXML.Excel.Drawings;
using DocumentFormat.OpenXml.Bibliography;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;

namespace SM_EXCEL_EDITOR
{
    internal class Program
    {
        private static readonly HttpClient client = new HttpClient();
        static void Main(string[] args)
        {
            var excelService = new SheetGenerator();
            var barcodeService = new BarcodeGenerator(client);

            string path = @"C:\Users\tavit\Downloads\PO-7682 SM.xlsx";
            string folderPath = @"C:\Users\tavit\Downloads";
            string templateName = "Hogar";

            bool exit = false;

            while (!exit)
            {
                Console.Clear();
                Console.WriteLine("Configuración actual");
                Console.WriteLine($"Archivo: {path}");
                Console.WriteLine($"Plantilla: {templateName}");
                Console.WriteLine($"Descarga: {folderPath}");

                Console.WriteLine("Generador de Shipping Marks");
                Console.WriteLine();
                Console.WriteLine("1. Generador de Hojas de excel");
                Console.WriteLine("2. Generador de Códigos de Barra");
                Console.WriteLine("3. Establecer Directorios y Plantilla");
                Console.WriteLine("4. Salir");
                Console.WriteLine("\nSelección:");

                if (!int.TryParse(Console.ReadLine(), out int choice)) continue;

                switch (choice)
                {
                    case 1:
                        Console.Clear();
                        excelService.ShippingMarkGenerator(path, templateName);
                        Console.WriteLine("Generación Completada");
                        Console.WriteLine("\nPresione cualquier tecla para continuar");
                        Console.ReadLine();
                        break;
                    case 2:
                        Console.Clear();
                        Console.WriteLine("Pasos A Seguir");
                        Console.WriteLine("1. Actualizar el Excel");
                        Console.WriteLine("2. Romper Vínculos de Libro");
                        Console.WriteLine("3. Guardar el archivo");
                        Console.WriteLine("4. Cerrar el archivo");
                        Console.WriteLine("Presione Cualquier tecla para continuar");
                        Console.ReadLine();
                        barcodeService.GenerateBarcodes(path, folderPath);
                        Console.WriteLine("\nPresione Cualquier tecla para continuar");
                        Console.ReadLine();
                        break;
                    case 3:
                        Console.Clear();
                        Console.WriteLine("Establecer Directorios y Plantilla\n");
                        Console.WriteLine($"Nombre de la Plantilla Actual: {templateName}");
                        Console.WriteLine("Establezca una nueva Plantilla o presione Enter si desea mantenerla: ");
                        string newTemplateName = Console.ReadLine();

                        if(!string.IsNullOrWhiteSpace(newTemplateName))templateName = newTemplateName;

                        Console.WriteLine($"Ruta completa del archivo Excel Actual: {path}");
                        Console.WriteLine("Establezca una nueva Ruta o presione Enter si deasea mantenerla: ");
                        string newPath = Console.ReadLine();
                        if (!string.IsNullOrWhiteSpace(newPath)) path = newPath;

                        Console.WriteLine($"Ruta completa de la carpeta para descargar Códigos de Barra: {folderPath}");
                        Console.WriteLine("Establezca una nueva Ruta o presione Enter si desea mantenerla: ");
                        string newFolderPath = Console.ReadLine();
                        if (!string.IsNullOrWhiteSpace(newFolderPath)) folderPath = newFolderPath;

                        Console.WriteLine("\nConfiguración Actualizada. Cambios Guardados.");
                        Console.WriteLine("\nPresione Cualquier tecla para continuar");
                        Console.ReadLine();
                        break;
                    case 4:
                        exit = true;
                        break;
                }
            }
        }
    }
}
