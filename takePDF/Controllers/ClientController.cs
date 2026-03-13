using Microsoft.AspNetCore.Mvc;
using OfficeOpenXml;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace takePDF.Controllers
{
	[ApiController]
	[Route("api/[controller]")]
	public class ClientController : ControllerBase
	{
	  [HttpGet("client")]
	  public IActionResult GetClientReport(string clientName, string Invoice = "1050")
		{
            var info1 = GetFromExcel1(clientName, Invoice);
            if (info1 == null) return NotFound("Клиент не найден");

            Console.WriteLine("doom1 ok");

            var info2 = GetFromExcel2(clientName, Invoice);
            if (info2 == null) return NotFound("Клиент не найден");

            Console.WriteLine("doom2 ok");

            /*PrintToConsole(info2);*/

            var pdf = CreatePdf(info1, info2);

            return File(pdf, "application/pdf", "DebtReport.pdf");
        }

        void PrintToConsole(object[,] data)
        {
            int rows = data.GetLength(0);
            int cols = data.GetLength(1);
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    Console.Write($"{data[r, c]}\t");
                }
                Console.WriteLine();
            }
        }

        List<string> GetFromExcel1(string clientName, string Invoice)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            var path = Path.Combine("wwwroot", "data", "doom.xlsx");
            using var package = new ExcelPackage(new FileInfo(path));
            if (package.Workbook.Worksheets.Count == 0)
            {
                return null; // Или выбросить исключение, если файл пустой
            }
            foreach (var ws in package.Workbook.Worksheets.Skip(0))
            {
                // ищем все совпадения в листе
                var foundCells = ws.Cells[ws.Dimension.Address]
                                   .Where(c => c.Text.Contains($"{clientName}-{Invoice}")).ToList();
                if (foundCells.Any())
                {
                    foreach (var cell in foundCells)
                    {
                        int row = cell.Start.Row;

                        // Читаем всю строку
                        var values = ws.Cells[row, 1, row, ws.Dimension.End.Column].Select(c => c.Text ?? string.Empty).ToList();
                        return values;
                    }
                }
            }
           return null;
        }
        object[,] GetFromExcel2(string clientName, string Invoice)
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            var path = Path.Combine("wwwroot", "data", "doom2.xlsx");
            using var package = new ExcelPackage(new FileInfo(path));
            foreach (var ws in package.Workbook.Worksheets)
            {
                var foundCell = ws.Cells[ws.Dimension.Address]
                    .FirstOrDefault(c => c.Text.Contains($"{clientName}-{Invoice}"));
                if (foundCell != null)
				{
                    int startRow = foundCell.Start.Row;
                    int endRow = foundCell.Start.Row;
                    int startCol = foundCell.Start.Column;
                    int endCol = foundCell.Start.Column;

                    // вверх
                    while (startRow > 1 && !string.IsNullOrWhiteSpace(ws.Cells[startRow - 1, startCol].Text))
                        startRow--;

                    // вниз
                    while (endRow < ws.Dimension.End.Row && !string.IsNullOrWhiteSpace(ws.Cells[endRow + 1, startCol].Text))
                        endRow++;

                    // влево
                    while (startCol > 1 && !string.IsNullOrWhiteSpace(ws.Cells[startRow, startCol - 1].Text))
                        startCol--;

                    // вправо
                    while (endCol < ws.Dimension.End.Column && !string.IsNullOrWhiteSpace(ws.Cells[startRow, endCol + 1].Text))
                        endCol++;

                    // итоговый диапазон (Ctrl+A)
                    var tableRange = ws.Cells[startRow, startCol, endRow, endCol];
                    return tableRange.Value as object[,];
                }
            }
            return null;
        }

        byte[] CreatePdf(List<string> rows, object[,] row_col)
        {
            QuestPDF.Settings.License = LicenseType.Community;

            return Document.Create(container =>
            {
                container.Page(page =>
                {
                    page.Size(PageSizes.A4.Landscape());
                    page.Margin(5);

                    page.Content().Column(column =>
                    {
                        // ===== Первая таблица =====
                        column.Item().Table(table =>
                        {
                            table.ColumnsDefinition(columns =>
                            {
                                for (int i = 0; i < 11; i++)
                                    columns.RelativeColumn();
                            });

                            table.Header(header =>
                            {
                                header.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text("№").Bold().AlignCenter();
                                header.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text("имя").Bold().AlignCenter();
                                header.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text("тел.номер").Bold().AlignCenter();
                                header.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text("город").Bold().AlignCenter();
                                header.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text("место").Bold().AlignCenter();
                                header.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text("куб").Bold().AlignCenter();
                                header.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text("вес(кг)").Bold().AlignCenter();
                                header.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text("вес на один куб").Bold().AlignCenter();
                                header.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text("доп, оплата").Bold().AlignCenter();
                                header.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text("цена в дол.США").Bold().AlignCenter();
                                header.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text("итого в дол.США").Bold().AlignCenter();
                            });

                            table.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(rows[0]);
                            table.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(rows[2]);
                            table.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(rows[3]);
                            table.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(rows[4]);
                            table.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(rows[5]);
                            table.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(rows[7]);
                            table.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(rows[8]);
                            table.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(rows[9]);
                            table.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(rows[10]);
                            table.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(rows[11]);
                            table.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(rows[12]);
                        });

                        // Отступ между таблицами
                        column.Item().PaddingTop(20);

                        // ===== Вторая таблица =====
                        column.Item().Table(table2 =>
                        {
                            table2.ColumnsDefinition(columns =>
                            {
                                for (int i = 0; i < 12; i++)
                                    columns.RelativeColumn();
                            });



                            Console.WriteLine(row_col.GetLength(0)+" "+row_col.GetLength(1));
                            for(int i = 0; i < row_col.GetLength(0); i++)
							{
                                table2.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(row_col[i, 0]);
                                table2.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(row_col[i, 1]);
                                table2.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(row_col[i, 2]);
                                table2.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(row_col[i, 3]);
                                table2.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(row_col[i, 4]);
                                table2.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(row_col[i, 5]);
                                table2.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(row_col[i, 6]);
                                table2.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(row_col[i, 7]);
                                table2.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(row_col[i, 8]);
                                table2.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(row_col[i, 9]);
                                table2.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(row_col[i, 10]);
                                table2.Cell().Border(1).BorderColor(Colors.Black).Padding(5).Text(row_col[i, 11]);
                            }
                        });
                    });
                });
            }).GeneratePdf();
        }


    }
}



