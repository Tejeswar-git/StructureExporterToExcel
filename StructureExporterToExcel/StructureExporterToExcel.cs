using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Excel = DocumentFormat.OpenXml.Spreadsheet;
using IntelliCAD.ApplicationServices;
using IntelliCAD.EditorInput;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Teigha.DatabaseServices;
using Teigha.Geometry;
using Teigha.Runtime;
using Exception = System.Exception;
using Application = IntelliCAD.ApplicationServices.Application;

namespace StructureExporter
{
    public static class StructureExporter
    {
        private class StructureInfo
        {
            public string Type { get; set; }
            public string Size { get; set; }
            public Point3d Position { get; set; }
            public string NearestAddress { get; set; } = "N/A";
            public double Latitude { get; set; }
            public double Longitude { get; set; }
        }

        private class AddressInfo
        {
            public string Address { get; set; }
            public Point3d Position { get; set; }
        }

        [CommandMethod("ESDTE")]
        public static void ExportStructures()
        {
            Document doc = Application.DocumentManager.MdiActiveDocument;
            Database db = doc.Database;
            Editor ed = doc.Editor;

            string dwgPath = db.Filename;
            if (string.IsNullOrEmpty(dwgPath) || dwgPath.StartsWith("Drawing", StringComparison.OrdinalIgnoreCase))
            {
                ed.WriteMessage("\nError: Please save the drawing before exporting.");
                return;
            }
            string excelPath = Path.Combine(Path.GetDirectoryName(dwgPath), $"{Path.GetFileNameWithoutExtension(dwgPath)}_Report.xlsx");

            try
            {
                List<StructureInfo> structures = new List<StructureInfo>();
                List<AddressInfo> addresses = new List<AddressInfo>();
                List<Polyline> centerlines = new List<Polyline>();
                List<Polyline> propertyLines = new List<Polyline>();
                List<List<Point3d>> hatchPolygons = new List<List<Point3d>>();


                using (Transaction tr = db.TransactionManager.StartTransaction())
                {
                    BlockTable bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);
                    BlockTableRecord ms = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForRead);

                    List<Extents3d> gridBoundaries = new List<Extents3d>();
                    string[] gridBlockNames = { "_VFRM-LABL-50SC_V2", "_VFRM-LABL-50SC" };
                    string[] gridLayers = { "G-BRDR-VFRM-PLOT", "G-BRDR-VFRM-PLOT-TEXT" };
                    string[] hhLayers = { "EXISTING TELCO HANDHOLE", "EXISTING LUMOS HANDHOLE", "PROP_HH" };

                    foreach (ObjectId id in ms)
                    {
                        Entity ent = tr.GetObject(id, OpenMode.ForRead) as Entity;
                        if (ent == null) continue;

                        if (ent is BlockReference brGrid)
                        {
                            string bName = brGrid.Name.ToUpper();
                            if (brGrid.IsDynamicBlock || bName.StartsWith("*U"))
                            {
                                var btr = (BlockTableRecord)tr.GetObject(brGrid.DynamicBlockTableRecord, OpenMode.ForRead);
                                bName = btr.Name.ToUpper();
                            }
                            if (gridBlockNames.Contains(bName)) gridBoundaries.Add(brGrid.GeometricExtents);
                        }
                        else if (ent is Polyline plGrid && gridLayers.Any(l => l.Equals(plGrid.Layer, StringComparison.OrdinalIgnoreCase)))
                        {
                            gridBoundaries.Add(plGrid.GeometricExtents);
                        }
                        else if (ent is Hatch hatch)
                        {
                            hatch.UpgradeOpen();
                            hatch.EvaluateHatch(true);

                            for (int i = 0; i < hatch.NumberOfLoops; i++)
                            {
                                HatchLoop loop = hatch.GetLoopAt(i);

                                if ((loop.LoopType & HatchLoopTypes.External) == 0)
                                    continue;


                                List<Point3d> poly = new List<Point3d>();

                                if (loop.IsPolyline)
                                {
                                    foreach (BulgeVertex bv in loop.Polyline)
                                    {
                                        poly.Add(new Point3d(bv.Vertex.X, bv.Vertex.Y, 0));
                                    }
                                }
                                else
                                {
                                    foreach (Curve2d c in loop.Curves)
                                    {
                                        if (c is LineSegment2d ln)
                                        {
                                            poly.Add(new Point3d(ln.StartPoint.X, ln.StartPoint.Y, 0));
                                            poly.Add(new Point3d(ln.EndPoint.X, ln.EndPoint.Y, 0));
                                        }
                                    }
                                }

                                if (poly.Count > 2)
                                {
                                    if (!poly[0].IsEqualTo(poly.Last()))
                                        poly.Add(poly[0]);

                                    hatchPolygons.Add(poly);
                                }
                            }
                        }

                    }

                    if (gridBoundaries.Count == 0)
                    {
                        ed.WriteMessage("\nError: No grid boundaries found.");
                        return;
                    }

                    foreach (ObjectId id in ms)
                    {
                        Entity ent = (Entity)tr.GetObject(id, OpenMode.ForRead);
                        string layer = ent.Layer.ToUpper();

                        if (ent is Polyline pl)
                        {
                            if (layer.Contains("CENTERLINE")) centerlines.Add(pl);
                            else if (layer.Contains("PROPERTY LINES")) propertyLines.Add(pl);
                        }
                        else if (ent is BlockReference br)
                        {
                            if (layer == "ADDRESS")
                            {
                                foreach (ObjectId attId in br.AttributeCollection)
                                {
                                    AttributeReference att = (AttributeReference)tr.GetObject(attId, OpenMode.ForRead);
                                    if (att.Tag.ToUpper() == "ADDRESS")
                                    {
                                        addresses.Add(new AddressInfo { Address = att.TextString.Trim(), Position = br.Position });
                                        break;
                                    }
                                }
                            }
                            else
                            {
                                if (!IsInsideGrid(br.Position, gridBoundaries))
                                    continue;

                                // Ignore if inside hatch
                                if (IsPointInsideAnyHatch(br.Position, hatchPolygons))
                                    continue;

                                StructureInfo info = ReadStructure(br, tr);

                                if (info != null)
                                {
                                    if (!info.Type.Contains("HANDHOLE") || hhLayers.Contains(layer))
                                        structures.Add(info);
                                }
                            }
                        }
                    }

                    ObjectId geoId = db.GeoDataObject;
                    GeoLocationData geo = null;
                    if (!geoId.IsNull) geo = tr.GetObject(geoId, OpenMode.ForRead) as GeoLocationData;

                    foreach (var s in structures)
                    {
                        if (geo != null)
                        {
                            Point3d ll = geo.TransformToLonLatAlt(s.Position);
                            s.Longitude = ll.X; s.Latitude = ll.Y;
                        }
                        AddressInfo matchedAddr = FindNearestAddress(s.Position, addresses, centerlines, propertyLines);
                        if (matchedAddr != null) s.NearestAddress = matchedAddr.Address;
                    }
                    tr.Commit();
                }

                if (structures.Count > 0)
                {
                    ExportStyledExcel(structures, excelPath);
                    MessageBox.Show("Structure Export Process is Completed!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    ed.WriteMessage("\nNo matching structures found.");
                }
            }
            catch (Exception ex) { ed.WriteMessage($"\nError: {ex.Message}"); }
        }
        private static bool IsPointInsideAnyHatch(Point3d pt, List<List<Point3d>> hatchPolys)
        {
            Point2d p = new Point2d(pt.X, pt.Y);

            foreach (var poly in hatchPolys)
            {
                if (IsPointInsidePolygon(p, poly))
                    return true;
            }

            return false;
        }
        private static bool IsPointInsidePolygon(Point2d pt, List<Point3d> poly)
        {
            bool inside = false;
            int count = poly.Count;

            for (int i = 0, j = count - 1; i < count; j = i++)
            {
                Point3d pi = poly[i];
                Point3d pj = poly[j];

                bool intersect =
                    ((pi.Y > pt.Y) != (pj.Y > pt.Y)) &&
                    (pt.X < (pj.X - pi.X) * (pt.Y - pi.Y) /
                     (pj.Y - pi.Y + 0.0000001) + pi.X);

                if (intersect)
                    inside = !inside;
            }

            return inside;
        }

        private static StructureInfo ReadStructure(BlockReference br, Transaction tr)
        {
            string name = br.Name.ToUpper();
            if (br.IsDynamicBlock || name.StartsWith("*U"))
            {
                BlockTableRecord btr = (BlockTableRecord)tr.GetObject(br.DynamicBlockTableRecord, OpenMode.ForRead);
                name = btr.Name.ToUpper();
            }

            string size = "UNKNOWN";
            if (name.Contains("FLOWER POT_V2")) size = "11\"X18\"X18\"";
            else if (name.Contains("BORE PIT")) size = "4'X4'X4'";
            else
            {
                foreach (DynamicBlockReferenceProperty p in br.DynamicBlockReferencePropertyCollection)
                {
                    if (p.PropertyName.ToUpper() == "HH_TYPE") { size = p.Value.ToString(); break; }
                }
            }
            if (size == "UNKNOWN" && !name.Contains("HANDHOLE")) return null;
            return new StructureInfo { Type = name, Size = size, Position = br.Position };
        }

        private static AddressInfo FindNearestAddress(Point3d sPos, List<AddressInfo> addresses, List<Polyline> centerlines, List<Polyline> propertyLines)
        {
            double minDist = double.MaxValue;
            AddressInfo bestAddr = null;
            Point3d sPos2d = new Point3d(sPos.X, sPos.Y, 0);
            var blockingLines = centerlines.Concat(propertyLines).ToList();

            foreach (var addr in addresses)
            {
                Point3d aPos2d = new Point3d(addr.Position.X, addr.Position.Y, 0);
                bool intersects = false;
                if (blockingLines.Count > 0)
                {
                    using (Line testLine = new Line(sPos2d, aPos2d))
                    {
                        foreach (Polyline blk in blockingLines)
                        {
                            Point3dCollection pts = new Point3dCollection();
                            blk.IntersectWith(testLine, Intersect.OnBothOperands, pts, IntPtr.Zero, IntPtr.Zero);
                            if (pts.Count > 0) { intersects = true; break; }
                        }
                    }
                }
                if (!intersects)
                {
                    double d = sPos2d.DistanceTo(aPos2d);
                    if (d < minDist) { minDist = d; bestAddr = addr; }
                }
            }
            return bestAddr;
        }

        private static void ExportStyledExcel(List<StructureInfo> data, string path)
        {
            if (File.Exists(path)) { try { File.Delete(path); } catch { return; } }

            using (SpreadsheetDocument doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook))
            {
                WorkbookPart wbPart = doc.AddWorkbookPart();
                wbPart.Workbook = new Excel.Workbook();
                WorksheetPart wsPart = wbPart.AddNewPart<WorksheetPart>();
                WorkbookStylesPart stylePart = wbPart.AddNewPart<WorkbookStylesPart>();
                stylePart.Stylesheet = CreateStylesheet();
                stylePart.Stylesheet.Save();

                Excel.SheetData sheetData = new Excel.SheetData();
                wsPart.Worksheet = new Excel.Worksheet(sheetData);
                Excel.Sheets sheets = doc.WorkbookPart.Workbook.AppendChild(new Excel.Sheets());
                sheets.Append(new Excel.Sheet() { Id = doc.WorkbookPart.GetIdOfPart(wsPart), SheetId = 1, Name = "Structures" });

                var groups = data.GroupBy(x => x.Size).ToList();
                int colOffset = 0;

                Dictionary<uint, Excel.Row> rowCache = new Dictionary<uint, Excel.Row>();

                foreach (var group in groups)
                {
                    FastAppendRow(sheetData, rowCache, 1, colOffset + 1, new[] { group.Key }, 2);
                    FastAppendRow(sheetData, rowCache, 2, colOffset, new[] { "SL.NO", "ADDRESS", "LAT & LONG OF PIT LOCATION" }, 1);

                    int rowIdx = 3; int sl = 1;
                    var sortedGroup = group.OrderBy(x => {
                        var m = Regex.Match(x.NearestAddress, @"^\d*\s*(.*)$");
                        return m.Groups[1].Value.Trim();
                    }).ThenBy(x => {
                        var m = Regex.Match(x.NearestAddress, @"^\d+");
                        return m.Success ? int.Parse(m.Value) : 0;
                    });

                    foreach (var item in sortedGroup)
                    {
                        string latLong = string.Format(CultureInfo.InvariantCulture, "{0:F6}, {1:F6}", item.Latitude, item.Longitude);
                        FastAppendRow(sheetData, rowCache, rowIdx++, colOffset, new[] { sl++.ToString(), item.NearestAddress, latLong }, 3);
                    }
                    colOffset += 4;
                }
                wbPart.Workbook.Save();
            }
        }

        private static void FastAppendRow(Excel.SheetData sheetData, Dictionary<uint, Excel.Row> cache, int rowIndex, int colOffset, string[] values, uint styleIndex)
        {
            uint rIdx = (uint)rowIndex;
            if (!cache.TryGetValue(rIdx, out Excel.Row row))
            {
                row = new Excel.Row { RowIndex = rIdx };
                sheetData.Append(row);
                cache.Add(rIdx, row);
            }

            for (int i = 0; i < values.Length; i++)
            {
                Excel.Cell cell = new Excel.Cell
                {
                    CellReference = GetCellReference(colOffset + i, rowIndex),
                    DataType = Excel.CellValues.String,
                    StyleIndex = styleIndex,
                    CellValue = new Excel.CellValue(values[i])
                };
                row.Append(cell);
            }
        }

        private static string GetCellReference(int col, int row)
        {
            int alpha = col / 26; int remainder = col % 26;
            char colChar = (char)('A' + remainder);
            return alpha > 0 ? $"{(char)('A' + alpha - 1)}{colChar}{row}" : $"{colChar}{row}";
        }

        private static Excel.Stylesheet CreateStylesheet()
        {
            return new Excel.Stylesheet(
                new Excel.Fonts(new Excel.Font(), new Excel.Font(new Excel.Bold())),
                new Excel.Fills(
                    new Excel.Fill(new Excel.PatternFill { PatternType = Excel.PatternValues.None }),
                    new Excel.Fill(new Excel.PatternFill { PatternType = Excel.PatternValues.Gray125 }),
                    new Excel.Fill(new Excel.PatternFill(new Excel.ForegroundColor { Rgb = "B4C6E7" }) { PatternType = Excel.PatternValues.Solid })
                ),
                new Excel.Borders(
                    new Excel.Border(),
                    new Excel.Border(
                        new Excel.LeftBorder(new Excel.Color { Auto = true }) { Style = Excel.BorderStyleValues.Thin },
                        new Excel.RightBorder(new Excel.Color { Auto = true }) { Style = Excel.BorderStyleValues.Thin },
                        new Excel.TopBorder(new Excel.Color { Auto = true }) { Style = Excel.BorderStyleValues.Thin },
                        new Excel.BottomBorder(new Excel.Color { Auto = true }) { Style = Excel.BorderStyleValues.Thin })
                ),
                new Excel.CellFormats(
                    new Excel.CellFormat(),
                    new Excel.CellFormat { FontId = 1, FillId = 2, BorderId = 1, ApplyFont = true, ApplyFill = true, ApplyBorder = true, Alignment = new Excel.Alignment { Horizontal = Excel.HorizontalAlignmentValues.Center } },
                    new Excel.CellFormat { FontId = 1, FillId = 2, BorderId = 1, ApplyFont = true, ApplyFill = true, ApplyBorder = true, Alignment = new Excel.Alignment { Horizontal = Excel.HorizontalAlignmentValues.Center } },
                    new Excel.CellFormat { FontId = 0, FillId = 0, BorderId = 1, ApplyBorder = true }
                )
            );
        }

        private static bool IsInsideGrid(Point3d pt, List<Extents3d> grids)
        {
            foreach (var ext in grids)
            {
                if (pt.X >= ext.MinPoint.X && pt.X <= ext.MaxPoint.X &&
                    pt.Y >= ext.MinPoint.Y && pt.Y <= ext.MaxPoint.Y) return true;
            }
            return false;
        }
    }
}