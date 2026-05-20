\# AutoCAD Wire Counter Plugin



A C# AutoCAD plugin for counting connected wires using crossing window selection.



\## Features

\- Crossing window selection

\- Intersection detection

\- Connected wire counting



\## Command

CountConnectedWires



\## Technologies

\- C#

\- AutoCAD .NET API

\- Visual Studio



\## Author

Sumitraj Singh

































using System;

using System.Collections.Generic;

using System.IO;

using System.Linq;

using System.Reflection;

using ClosedXML.Excel;

using Autodesk.AutoCAD.EditorInput;

using Autodesk.AutoCAD.ApplicationServices;

using Autodesk.AutoCAD.DatabaseServices;

using Autodesk.AutoCAD.Geometry;

using Autodesk.AutoCAD.Runtime;



using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;

using AcLine = Autodesk.AutoCAD.DatabaseServices.Line;

using AcColor = Autodesk.AutoCAD.Colors.Color;

using AcColorMethod = Autodesk.AutoCAD.Colors.ColorMethod;



\[assembly: CommandClass(typeof(GraphCommand))]



public class GraphCommand

{

&#x20;   static GraphCommand()

&#x20;   {

&#x20;       AppDomain.CurrentDomain.AssemblyResolve += (s, a) =>

&#x20;       {

&#x20;           string folder = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);

&#x20;           string dll = Path.Combine(folder, new AssemblyName(a.Name).Name + ".dll");

&#x20;           return File.Exists(dll) ? Assembly.LoadFrom(dll) : null;

&#x20;       };

&#x20;   }



&#x20;   class Circuit

&#x20;   {

&#x20;       public string No = "";

&#x20;       public string Room = "";

&#x20;       public short Color;

&#x20;   }



&#x20;   class LoadItem

&#x20;   {

&#x20;       public string Code = "";

&#x20;       public int Watt;

&#x20;       public int Count;

&#x20;   }



&#x20;   \[CommandMethod("GRAPH")]

&#x20;   public void CreateGraph()

&#x20;   {

&#x20;       Document doc = AcApp.DocumentManager.MdiActiveDocument;

&#x20;       Database db = doc.Database;

&#x20;       Editor ed = doc.Editor;



&#x20;       PromptOpenFileOptions opt = new PromptOpenFileOptions("\\nSelect Excel file: ");

&#x20;       opt.Filter = "Excel Files (\*.xlsx)|\*.xlsx";



&#x20;       PromptFileNameResult res = ed.GetFileNameForOpen(opt);

&#x20;       if (res.Status != PromptStatus.OK) return;



&#x20;       if (!File.Exists(res.StringResult))

&#x20;       {

&#x20;           ed.WriteMessage("\\nExcel file not found.");

&#x20;           return;

&#x20;       }



&#x20;       Dictionary<string, List<LoadItem>> loadTable = ReadLoadData(res.StringResult);



&#x20;       List<Circuit> data = new List<Circuit>

&#x20;       {

&#x20;          new Circuit{No="R1", Room="Living / Kitchen Lighting", Color=1},

new Circuit{No="R2", Room="Kitchen Socket", Color=1},

new Circuit{No="R3", Room="Living AC", Color=1},

new Circuit{No="R4", Room="Refrigerator", Color=1},



new Circuit{No="Y1", Room="C.Bedroom / C.Toilet Lighting", Color=2},

new Circuit{No="Y2", Room="C.Bedroom AC", Color=2},

new Circuit{No="Y3", Room="C.Toilet Geyser", Color=2},

new Circuit{No="Y4", Room="Micro Wave / Mixer", Color=2},



new Circuit{No="B1", Room="M.Bedroom / M.Toilet Lighting", Color=5},

new Circuit{No="B2", Room="M.Bedroom AC", Color=5},

new Circuit{No="B3", Room="M.Toilet Geyser", Color=5},

new Circuit{No="B4", Room="Spare", Color=5}

&#x20;       };



&#x20;       using (doc.LockDocument())

&#x20;       using (Transaction tr = db.TransactionManager.StartTransaction())

&#x20;       {

&#x20;           BlockTable bt = (BlockTable)tr.GetObject(db.BlockTableId, OpenMode.ForRead);

&#x20;           BlockTableRecord ms = (BlockTableRecord)tr.GetObject(

&#x20;               bt\[BlockTableRecord.ModelSpace], OpenMode.ForWrite);



&#x20;           CreateLayer(db, tr, "SLD\_RED", 1);

&#x20;           CreateLayer(db, tr, "SLD\_YELLOW", 2);

&#x20;           CreateLayer(db, tr, "SLD\_BLUE", 5);

&#x20;           CreateLayer(db, tr, "SLD\_TEXT", 7);

&#x20;           CreateLayer(db, tr, "SLD\_FRAME", 8);

&#x20;           CreateLayer(db, tr, "SLD\_GREEN", 3);

&#x20;           CreateLayer(db, tr, "SLD\_MAGENTA", 6);



&#x20;           Text(ms, tr, "3BHK FLAT TYPE 1", 210, 530, 18, "SLD\_TEXT");



&#x20;           DrawMainPanel(ms, tr);

&#x20;           DrawAllCircuits(ms, tr, data, loadTable);



&#x20;           tr.Commit();

&#x20;       }



&#x20;       ed.WriteMessage("\\nGraph created successfully.");

&#x20;   }



&#x20;   void DrawMainPanel(BlockTableRecord ms, Transaction tr)

&#x20;   {

&#x20;       Rect(ms, tr, 170, 430, 560, 500, "SLD\_BLUE");



&#x20;       Text(ms, tr, "SAMADHAN GORAI", 175, 490, 3.2, "SLD\_TEXT");

&#x20;       Text(ms, tr, "3BHK FLAT TYPE-1", 175, 482, 3.2, "SLD\_TEXT");

&#x20;       Text(ms, tr, "6 WAY TPN DB", 175, 474, 3.2, "SLD\_TEXT");



&#x20;       Text(ms, tr, "MAIN DB", 340, 488, 4.2, "SLD\_TEXT");

&#x20;       Text(ms, tr, "25A 4P MCB", 335, 475, 3.2, "SLD\_TEXT");

&#x20;       Text(ms, tr, "25A 4P 30mA RCCB", 328, 465, 3.2, "SLD\_TEXT");



&#x20;       Text(ms, tr, "R PHASE : 1.5KW", 510, 490, 3.0, "SLD\_TEXT");

&#x20;       Text(ms, tr, "Y PHASE : 1.5KW", 510, 482, 3.0, "SLD\_TEXT");

&#x20;       Text(ms, tr, "B PHASE : 1.5KW", 510, 474, 3.0, "SLD\_TEXT");



&#x20;       double\[] xs = { 230, 242, 254, 266, 290, 302, 314, 326, 370, 382, 394, 406 };

&#x20;       string\[] nos = { "R1", "R2", "R3", "R4", "Y1", "Y2", "Y3", "Y4", "B1", "B2", "B3", "B4" };



&#x20;       for (int i = 0; i < xs.Length; i++)

&#x20;       {

&#x20;           string layer = i < 4 ? "SLD\_RED" : i < 8 ? "SLD\_YELLOW" : "SLD\_BLUE";

&#x20;           Text(ms, tr, nos\[i], xs\[i] - 3, 445, 3.2, layer);

&#x20;           Line(ms, tr, xs\[i], 430, xs\[i], 420, layer);

&#x20;       }

&#x20;   }



&#x20;   void DrawAllCircuits(BlockTableRecord ms, Transaction tr, List<Circuit> data,

&#x20;    Dictionary<string, List<LoadItem>> loadTable)

&#x20;   {

&#x20;       double topY = 430;



&#x20;       Dictionary<string, double> xMap = new Dictionary<string, double>

&#x20;   {

&#x20;       {"R1",230}, {"R2",242}, {"R3",254}, {"R4",266},

&#x20;       {"Y1",290}, {"Y2",302}, {"Y3",314}, {"Y4",326},

&#x20;       {"B1",370}, {"B2",382}, {"B3",394}, {"B4",406}

&#x20;   };



&#x20;       double leftY = 390;

&#x20;       double midY = 0;

&#x20;       double rightY = 390;



&#x20;       double smallGap = 10;



&#x20;       foreach (Circuit c in data)

&#x20;       {

&#x20;           double x = xMap\[c.No];

&#x20;           string layer = GetLayer(c.Color);



&#x20;           bool isR = c.No.StartsWith("R");

&#x20;           bool isY = c.No.StartsWith("Y");

&#x20;           bool isB = c.No.StartsWith("B");



&#x20;           if (isY \&\& midY == 0)

&#x20;               midY = leftY - 15;



&#x20;           double y = isR ? leftY : isY ? midY : rightY;



&#x20;           if (c.No == "B1") y = 250;

&#x20;           else if (c.No == "B2") y = 285;

&#x20;           else if (c.No == "B3") y = 320;

&#x20;           else if (c.No == "B4") y = 355;



&#x20;           List<LoadItem> circuitLoads = null;



&#x20;           if (loadTable.TryGetValue(c.No, out circuitLoads) == false)

&#x20;               circuitLoads = null;



&#x20;           int branchTotalForLine = 1;



&#x20;           if (circuitLoads != null \&\& circuitLoads.Count > 0)

&#x20;               branchTotalForLine = circuitLoads.Sum(a => Math.Min(15, Math.Max(1, a.Count)));



&#x20;           double lastEntityY =

&#x20;   y - ((branchTotalForLine - 1) \* 7.0) -

&#x20;   ((circuitLoads == null ? 1 : circuitLoads.Count) \* 12.0);



&#x20;           Line(ms, tr, x, topY, x, lastEntityY, layer);

&#x20;           Circle(ms, tr, x, y, 1.6, layer);



&#x20;           if (isR || isY)

&#x20;           {

&#x20;               double listCenterY =

&#x20;                   y - ((branchTotalForLine \* 3.5) / 2.0);



&#x20;               if (circuitLoads != null \&\& circuitLoads.Count > 0)

&#x20;               {

&#x20;                   DrawEntities(ms, tr,

&#x20;                       circuitLoads,

&#x20;                       x - 10,

&#x20;                       y,

&#x20;                       x,

&#x20;                       layer,

&#x20;                       true);

&#x20;               }



&#x20;               Text(ms, tr,

&#x20;                   c.Room,

&#x20;                   x - 170,

&#x20;                   listCenterY - 2,

&#x20;                   3.5,

&#x20;                   "SLD\_TEXT");

&#x20;           }



&#x20;           if (isB)

&#x20;           {

&#x20;               double listCenterY =

&#x20;                   y - ((branchTotalForLine \* 3.5) / 2.0);



&#x20;               if (circuitLoads != null \&\& circuitLoads.Count > 0)

&#x20;               {

&#x20;                   DrawEntities(ms, tr,

&#x20;                       circuitLoads,

&#x20;                       x + 25,

&#x20;                       y,

&#x20;                       x,

&#x20;                       layer,

&#x20;                       false);

&#x20;               }



&#x20;               Text(ms, tr,

&#x20;                   c.Room,

&#x20;                   x + 120,

&#x20;                   listCenterY - 2,

&#x20;                   3.5,

&#x20;                   "SLD\_TEXT");

&#x20;           }



&#x20;               double used =

&#x20;                   branchTotalForLine \* 7.0 +

&#x20;                   ((circuitLoads == null ? 1 : circuitLoads.Count) \* 12.0) +

&#x20;                   smallGap + 10.0;



&#x20;           if (c.No == "R4") used += 40;

&#x20;           if (c.No == "Y4") used += 40;



&#x20;           if (isR) leftY -= used;

&#x20;           if (isY) midY -= used;

&#x20;           if (isB) rightY -= used;

&#x20;       }

&#x20;   }

&#x20;   void DrawEntities(BlockTableRecord ms, Transaction tr, List<LoadItem> loads,

double textX, double baseY, double busX, string layer, bool leftSide)

&#x20;   {

&#x20;       if (loads == null || loads.Count == 0)

&#x20;           return;



&#x20;       double y = baseY - 8;



&#x20;       double lineLength = 18;

&#x20;       double branchLength = 10;

&#x20;       double branchGap = 7.0;     // symbol mule gap motha kela

&#x20;       double entityGap = 12.0;



&#x20;       foreach (LoadItem item in loads)

&#x20;       {

&#x20;           int branchCount = item.Count;

&#x20;           if (branchCount < 1) branchCount = 1;

&#x20;           if (branchCount > 15) branchCount = 15;



&#x20;           double endX = leftSide ? busX - lineLength : busX + lineLength;



&#x20;           Line(ms, tr, busX, y + 1.2, endX, y + 1.2, layer);

&#x20;           Circle(ms, tr, busX, y + 1.2, 1.1, layer);



&#x20;           double branchX;

&#x20;           double labelX;

&#x20;           double symbolX;



&#x20;           if (leftSide)

&#x20;           {

&#x20;               branchX = endX + branchLength;

&#x20;               symbolX = branchX - 12;

&#x20;               labelX = symbolX - 30;

&#x20;           }

&#x20;           else

&#x20;           {

&#x20;               branchX = endX - branchLength;

&#x20;               symbolX = branchX + 12;

&#x20;               labelX = symbolX + 6;

&#x20;           }



&#x20;           double firstY = y + 1.2;

&#x20;           double lastY = y - ((branchCount - 1) \* branchGap) + 1.2;



&#x20;           Line(ms, tr, branchX, firstY, branchX, lastY, layer);



&#x20;           for (int b = 0; b < branchCount; b++)

&#x20;           {

&#x20;               double by = y - (b \* branchGap) + 1.2;



&#x20;               Line(ms, tr, endX, by, branchX, by, layer);



&#x20;               DrawEntitySymbol(ms, tr, item.Code, symbolX, by, leftSide);



&#x20;               string fullName = item.Code;



&#x20;               if (fullName == "TL") fullName = "Tube Light";

&#x20;               else if (fullName == "BL");

&#x20;               else if (fullName == "CF");

&#x20;               else if (fullName == "CL");

&#x20;               else if (fullName == "BB");

&#x20;               else if (fullName == "EF");

&#x20;               else if (fullName == "FL");

&#x20;               else if (fullName == "CTV");

&#x20;               else if (fullName == "CHG");

&#x20;               else if (fullName == "SS");

&#x20;               else if (fullName == "SO");

&#x20;               else if (fullName == "WM");

&#x20;               else if (fullName == "WP");

&#x20;               else if (fullName == "CP");

&#x20;               else if (fullName == "MX");

&#x20;               else if (fullName == "MW");

&#x20;               else if (fullName == "REF");

&#x20;               else if (fullName == "AC");

&#x20;               else if (fullName == "GY");



&#x20;               string branchName = fullName + " " + (b + 1);



&#x20;               Text(ms, tr, branchName, labelX, by - 1.3, 2.5, "SLD\_GREEN");

&#x20;           }



&#x20;           y -= (branchCount \* branchGap) + entityGap;

&#x20;       }

&#x20;   }



&#x20;   void DrawEntitySymbol(BlockTableRecord ms, Transaction tr,

&#x20;    string code, double x, double y, bool leftSide)

&#x20;   {

&#x20;       string symbolLayer = "SLD\_MAGENTA";

&#x20;       string redLayer = "SLD\_RED";

&#x20;       string blueLayer = "SLD\_BLUE";



&#x20;       bool twoWaySwitch = code == "SO" || code == "CHG" || code == "CTV" || code == "SS";

&#x20;       if (twoWaySwitch)

&#x20;           TwoWaySwitch(ms, tr, x, y, leftSide, symbolLayer);

&#x20;       else

&#x20;           OneWaySwitch(ms, tr, x, y, leftSide, symbolLayer);



&#x20;       // ---------- LIGHT ----------

&#x20;       if (code == "TL" || code == "BL" || code == "CL")

&#x20;       {

&#x20;           Circle(ms, tr, x, y, 2.0, redLayer);

&#x20;           Line(ms, tr, x - 2.8, y, x + 2.8, y, redLayer);

&#x20;           Line(ms, tr, x, y - 2.8, x, y + 2.8, redLayer);

&#x20;       }



&#x20;       // ---------- FAN ----------

&#x20;       else if (code == "CF")

&#x20;       {

&#x20;           Circle(ms, tr, x, y, 1.2, blueLayer);

&#x20;           Line(ms, tr, x, y, x + 4, y + 2, blueLayer);

&#x20;           Line(ms, tr, x, y, x - 4, y + 2, blueLayer);

&#x20;           Line(ms, tr, x, y, x, y - 4, blueLayer);

&#x20;       }



&#x20;       // ---------- SOCKET ----------

&#x20;       else if (code == "SO" || code == "CHG" ||

&#x20;                code == "CTV" || code == "SS")

&#x20;       {

&#x20;           Rect(ms, tr, x - 2.2, y - 1.6, x + 2.2, y + 1.6, redLayer);

&#x20;           Circle(ms, tr, x - 0.8, y, 0.3, redLayer);

&#x20;           Circle(ms, tr, x + 0.8, y, 0.3, redLayer);

&#x20;       }



&#x20;       // ---------- AC ----------

&#x20;       else if (code == "AC")

&#x20;       {

&#x20;           Rect(ms, tr, x - 4, y - 1.6, x + 4, y + 1.6, blueLayer);

&#x20;           Line(ms, tr, x - 2.5, y - 2.5, x + 2.5, y - 2.5, blueLayer);

&#x20;       }



&#x20;       // ---------- GEYSER ----------

&#x20;       else if (code == "GY")

&#x20;       {

&#x20;           Circle(ms, tr, x, y, 2.3, redLayer);

&#x20;           Line(ms, tr, x - 1.5, y + 2.3, x + 1.5, y + 2.3, redLayer);

&#x20;       }



&#x20;       // ---------- REF / WM / WP / MX / MW ----------

&#x20;       else if (code == "REF" || code == "WM" ||

&#x20;                code == "WP" || code == "MX" ||

&#x20;                code == "MW")

&#x20;       {

&#x20;           Rect(ms, tr, x - 2.5, y - 3, x + 2.5, y + 3, blueLayer);

&#x20;           Line(ms, tr, x - 1.5, y, x + 1.5, y, blueLayer);

&#x20;       }



&#x20;       // ---------- DEFAULT ----------

&#x20;       else

&#x20;       {

&#x20;           Circle(ms, tr, x, y, 1.8, symbolLayer);

&#x20;       }

&#x20;   }

&#x20;   void OneWaySwitch(BlockTableRecord ms, Transaction tr,

&#x20;       double x, double y, bool leftSide, string layer)

&#x20;   {

&#x20;       double d = leftSide ? 1 : -1;



&#x20;       Circle(ms, tr, x + d \* 4.0, y, 0.55, layer);

&#x20;       Line(ms, tr, x + d \* 4.5, y, x + d \* 10.5, y + 2.8, layer);

&#x20;       Circle(ms, tr, x + d \* 12.0, y, 0.35, layer);

&#x20;   }

&#x20;   void TwoWaySwitch(BlockTableRecord ms, Transaction tr,

&#x20;       double x, double y, bool leftSide, string layer)

&#x20;   {

&#x20;       double d = leftSide ? 1 : -1;

&#x20;       double commonX = x + d \* 4.0;

&#x20;       double bladeStartX = x + d \* 6.0;

&#x20;       double bladeEndX = x + d \* 13.0;



&#x20;       Circle(ms, tr, commonX, y, 0.55, layer);

&#x20;       Line(ms, tr, commonX, y + 2.2, commonX, y - 2.2, layer);



&#x20;       Line(ms, tr, bladeStartX, y + 2.2, bladeEndX, y + 4.6, layer);

&#x20;       Line(ms, tr, bladeStartX, y - 2.2, bladeEndX, y - 4.6, layer);



&#x20;       Circle(ms, tr, x + d \* 14.5, y + 4.6, 0.35, layer);

&#x20;       Circle(ms, tr, x + d \* 14.5, y - 4.6, 0.35, layer);

&#x20;   }

&#x20;   Dictionary<string, List<LoadItem>> ReadLoadData(string path)

&#x20;   {

&#x20;       Dictionary<string, List<LoadItem>> dict = new Dictionary<string, List<LoadItem>>();



&#x20;       using (XLWorkbook wb = new XLWorkbook(path))

&#x20;       {

&#x20;           IXLWorksheet ws = wb.Worksheets.First();



&#x20;           int headerRow = 8;

&#x20;           int wattRow = 9;



&#x20;           for (int r = 10; r <= 30; r++)

&#x20;           {

&#x20;               string refNo = ws.Cell(r, 4).GetString().Trim();



&#x20;               if (string.IsNullOrWhiteSpace(refNo)) continue;

&#x20;               if (!(refNo.StartsWith("R") || refNo.StartsWith("Y") || refNo.StartsWith("B"))) continue;



&#x20;               List<LoadItem> list = new List<LoadItem>();



&#x20;               for (int c = 9; c <= 28; c++)

&#x20;               {

&#x20;                   string header = ws.Cell(headerRow, c).GetString().Trim();



&#x20;                   if (string.IsNullOrWhiteSpace(header))

&#x20;                       header = ws.Cell(7, c).GetString().Trim();



&#x20;                   string code = MapHeaderToCode(header);

&#x20;                   int watt = ReadInt(ws.Cell(wattRow, c));

&#x20;                   int count = ReadInt(ws.Cell(r, c));



&#x20;                   if (count > 0 \&\& watt > 0 \&\& code != "")

&#x20;                   {

&#x20;                       list.Add(new LoadItem

&#x20;                       {

&#x20;                           Code = code,

&#x20;                           Watt = watt,

&#x20;                           Count = count

&#x20;                       });

&#x20;                   }

&#x20;               }



&#x20;               if (list.Count > 0)

&#x20;                   dict\[refNo] = list;

&#x20;           }

&#x20;       }



&#x20;       return dict;

&#x20;   }



&#x20;   int ReadInt(IXLCell cell)

&#x20;   {

&#x20;       try

&#x20;       {

&#x20;           return (int)Math.Round(cell.GetDouble());

&#x20;       }

&#x20;       catch

&#x20;       {

&#x20;           string s = cell.GetString();

&#x20;           string clean = new string(s.Where(ch => char.IsDigit(ch) || ch == '.').ToArray());



&#x20;           if (double.TryParse(clean, out double d))

&#x20;               return (int)Math.Round(d);



&#x20;           return 0;

&#x20;       }

&#x20;   }



&#x20;   string MapHeaderToCode(string header)

&#x20;   {

&#x20;       if (string.IsNullOrWhiteSpace(header)) return "";



&#x20;       string h = header.ToUpperInvariant();



&#x20;       if (h.Contains("TUBE")) return "TL";

&#x20;       if (h.Contains("BRACKET")) return "BL";

&#x20;       if (h.Contains("CEILING") \&\& h.Contains("FAN")) return "CF";

&#x20;       if (h.Contains("CEILING") \&\& h.Contains("LIGHT")) return "CL";

&#x20;       if (h.Contains("CHANDEL")) return "CL";

&#x20;       if (h.Contains("BELL")) return "BB";

&#x20;       if (h.Contains("EXHAUST")) return "EF";

&#x20;       if (h.Contains("FOOT")) return "FL";

&#x20;       if (h.Contains("COMPUTER") || h.Contains("TV")) return "CTV";

&#x20;       if (h.Contains("CHARGER")) return "CHG";

&#x20;       if (h.Contains("SHAVER")) return "SS";

&#x20;       if (h.Contains("SOCKET")) return "SO";

&#x20;       if (h.Contains("WASH")) return "WM";

&#x20;       if (h.Contains("WATER")) return "WP";

&#x20;       if (h.Contains("CHIMNEY")) return "CP";

&#x20;       if (h.Contains("MIXER")) return "MX";

&#x20;       if (h.Contains("MICRO")) return "MW";

&#x20;       if (h.Contains("REFRIGE")) return "REF";

&#x20;       if (h.Contains("AC")) return "AC";

&#x20;       if (h.Contains("GEYSER")) return "GY";



&#x20;       return header.Length > 4

&#x20;           ? header.Substring(0, 4).ToUpperInvariant()

&#x20;           : header.ToUpperInvariant();

&#x20;   }



&#x20;   string GetLayer(short color)

&#x20;   {

&#x20;       if (color == 1) return "SLD\_RED";

&#x20;       if (color == 2) return "SLD\_YELLOW";

&#x20;       return "SLD\_BLUE";

&#x20;   }



&#x20;   void Line(BlockTableRecord ms, Transaction tr,

&#x20;       double x1, double y1, double x2, double y2, string layer)

&#x20;   {

&#x20;       AcLine l = new AcLine(

&#x20;           new Point3d(x1, y1, 0),

&#x20;           new Point3d(x2, y2, 0));



&#x20;       l.Layer = layer;

&#x20;       ms.AppendEntity(l);

&#x20;       tr.AddNewlyCreatedDBObject(l, true);

&#x20;   }



&#x20;   void Circle(BlockTableRecord ms, Transaction tr,

&#x20;       double x, double y, double r, string layer)

&#x20;   {

&#x20;       Circle c = new Circle(new Point3d(x, y, 0), Vector3d.ZAxis, r);

&#x20;       c.Layer = layer;



&#x20;       ms.AppendEntity(c);

&#x20;       tr.AddNewlyCreatedDBObject(c, true);

&#x20;   }



&#x20;   void Rect(BlockTableRecord ms, Transaction tr,

&#x20;       double x1, double y1, double x2, double y2, string layer)

&#x20;   {

&#x20;       Line(ms, tr, x1, y1, x2, y1, layer);

&#x20;       Line(ms, tr, x2, y1, x2, y2, layer);

&#x20;       Line(ms, tr, x2, y2, x1, y2, layer);

&#x20;       Line(ms, tr, x1, y2, x1, y1, layer);

&#x20;   }



&#x20;   void Text(BlockTableRecord ms, Transaction tr,

&#x20;       string value, double x, double y, double h, string layer)

&#x20;   {

&#x20;       DBText t = new DBText();

&#x20;       t.Position = new Point3d(x, y, 0);

&#x20;       t.TextString = value ?? "";

&#x20;       t.Height = h;

&#x20;       t.Layer = layer;



&#x20;       ms.AppendEntity(t);

&#x20;       tr.AddNewlyCreatedDBObject(t, true);

&#x20;   }



&#x20;   void CreateLayer(Database db, Transaction tr, string name, short color)

&#x20;   {

&#x20;       LayerTable lt = (LayerTable)tr.GetObject(db.LayerTableId, OpenMode.ForRead);



&#x20;       if (!lt.Has(name))

&#x20;       {

&#x20;           lt.UpgradeOpen();



&#x20;           LayerTableRecord ltr = new LayerTableRecord();

&#x20;           ltr.Name = name;

&#x20;           ltr.Color = AcColor.FromColorIndex(AcColorMethod.ByAci, color);



&#x20;           lt.Add(ltr);

&#x20;           tr.AddNewlyCreatedDBObject(ltr, true);

&#x20;       }

&#x20;   }

}

