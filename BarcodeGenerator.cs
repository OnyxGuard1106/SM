using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Text;
using System.Threading.Tasks;
using System.IO;

namespace SM_EXCEL_EDITOR
{
    public class BarcodeGenerator
    {
        private readonly HttpClient _client;
        public BarcodeGenerator (HttpClient client)
        {
            _client = client;
        }
        public void GenerateBarcodes (string path, string folderPath)
        {
            using (var wbook2 = new XLWorkbook(path))
            {
                var modelSheets = wbook2.Worksheets.Where(x => x.Visibility == XLWorksheetVisibility.Visible && x.Name != "PO Models" && x.Name != "Hogar");

                foreach (var sheet in modelSheets)
                {
                    try
                    {
                        string upcValue = sheet.Cell("E15").GetFormattedString().Trim();
                        string modelName = sheet.Cell("E10").GetFormattedString().Trim();

                        if (string.IsNullOrEmpty(upcValue) || string.IsNullOrEmpty(modelName)) continue;

                        string requestUrl = $"https://barcode.orcascan.com?type=ean13&data={upcValue}&fontsize=Fit&format=png&download=true";

                        var imageBytes = _client.GetByteArrayAsync(requestUrl).Result;

                        string safeFileName = string.Join("_", modelName.Split(Path.GetInvalidFileNameChars()));
                        string filePath = Path.Combine(folderPath, $"{safeFileName}.png");

                        File.WriteAllBytes(filePath, imageBytes);

                        Console.WriteLine($"Imagen guardada: {safeFileName}.png");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine(ex.Message);
                    }
                }
            }
        }
    }
}
