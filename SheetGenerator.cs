using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SM_EXCEL_EDITOR
{
    public class SheetGenerator
    {
        public void ShippingMarkGenerator(string path, string templateName)
        {
            using (var wbook = new XLWorkbook(path))
            {
                var template = wbook.Worksheet(templateName);

                var mainList = wbook.Worksheet("PO Models");

                string POnumber = mainList.Cell(2, 1).Value.ToString().Trim();

                var modelCells = mainList.Column(2).CellsUsed().Skip(1);

                foreach (var cell in modelCells)
                {
                    string modelName = cell.Value.ToString().Trim();

                    if (!wbook.Worksheets.Any(x => x.Name == modelName))
                    {
                        var newSheet = template.CopyTo(modelName);
                        foreach (var pic in newSheet.Pictures)
                        {
                            pic.Name = $"{pic.Name}_{Guid.NewGuid().ToString().Substring(0, 4)}";
                        }
                        newSheet.TabColor = template.TabColor;
                        newSheet.ShowGridLines = false;

                        newSheet.Cell("E10").Value = modelName;

                        newSheet.Cell("F11").Value = POnumber;

                        newSheet.Cell("F11").Value = int.Parse(POnumber);
                        newSheet.Cell("F11").Style.NumberFormat.Format = "0";

                        newSheet.Cell("AA24").FormulaA1 = "=E15";
                    }
                }
                wbook.Worksheets.Delete("Hogar");
                wbook.Save();
            }
        }
    }
}
