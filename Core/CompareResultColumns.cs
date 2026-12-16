using System;
using System.Collections.Generic;
using System.Globalization;

namespace MaterialSkinTemplate
{
    /// <summary>
    /// Compare 상세 시트는 1행 헤더 이름으로 열을 찾는다.
    /// Changed(Ins) 7열이 BIM Group Name 이어도 Changed(%) 가 다른 열에 있으면 통과한다.
    /// </summary>
    public static class CompareResultColumns
    {
        public const string LegacySchema = "legacy";
        public const string ModernSchema = "modern";

        public const string InstanceId = "Instance Id";
        public const string InstanceName = "Instance Name";
        public const string PositionX = "Position X";
        public const string PositionY = "Position Y";
        public const string PositionZ = "Position Z";
        public const string CoordinateX = "Coordinate X";
        public const string CoordinateY = "Coordinate Y";
        public const string CoordinateZ = "Coordinate Z";
        public const string Outfit = "W x D x H";
        public const string LateralNumber = "Lateral Number";
        public const string Tag = "Tag";
        public const string Utility = "Utility";
        public const string Changed = "Changed";
        public const string ChangedPct = "Changed(%)";
        public const string Diameter = "Diameter";
        public const string BimNozzle = "BIM Design Info(Nozzle)";
        public const string Information = "Information";

        public static string CellText(object cell)
        {
            if (cell == null || cell is DBNull)
                return string.Empty;

            if (cell is double number)
                return FormatDouble(number);
            if (cell is float floating)
                return FormatDouble(floating);
            if (cell is decimal money)
                return FormatDouble((double)money);
            if (cell is int || cell is long || cell is short || cell is byte)
                return Convert.ToInt64(cell, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture);

            return cell.ToString().Trim();
        }

        public static bool TryReadId(object cell, out long id, out string idText)
        {
            id = 0;
            idText = string.Empty;
            if (cell == null || cell is DBNull)
                return false;

            if (cell is double number)
                return WholeId(number, out id, out idText);
            if (cell is float floating)
                return WholeId(floating, out id, out idText);
            if (cell is decimal money)
                return WholeId((double)money, out id, out idText);
            if (cell is int || cell is long || cell is short || cell is byte)
            {
                id = Convert.ToInt64(cell, CultureInfo.InvariantCulture);
                if (id <= 0)
                    return false;
                idText = id.ToString(CultureInfo.InvariantCulture);
                return true;
            }

            string text = cell.ToString().Trim();
            if (text.Length == 0)
                return false;
            if (long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out id) && id > 0)
            {
                idText = id.ToString(CultureInfo.InvariantCulture);
                return true;
            }

            string plain = text.Replace(",", string.Empty).Replace(" ", string.Empty).Replace("\u00A0", string.Empty);
            if (double.TryParse(plain, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed))
                return WholeId(parsed, out id, out idText);

            return false;
        }

        public static bool TryParseCount(object cell, out int value)
        {
            value = 0;
            if (cell == null || cell is DBNull)
                return false;
            if (cell is double number)
            {
                value = (int)Math.Round(number);
                return true;
            }
            if (cell is float floating)
            {
                value = (int)Math.Round(floating);
                return true;
            }
            if (cell is decimal money)
            {
                value = (int)Math.Round(money);
                return true;
            }
            if (cell is int integer)
            {
                value = integer;
                return true;
            }
            if (cell is long wide)
            {
                value = (int)wide;
                return true;
            }

            string text = cell.ToString().Trim();
            if (text.Length == 0 || IsDash(text) || text.IndexOf('%') >= 0)
                return false;

            text = text.Replace(",", string.Empty).Replace(" ", string.Empty).Replace("\u00A0", string.Empty);
            if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed))
                return false;

            value = (int)Math.Round(parsed);
            return true;
        }

        public static bool TryParseDouble(object cell, out double value)
        {
            value = 0;
            if (cell == null || cell is DBNull)
                return false;
            if (cell is double number)
            {
                value = number;
                return true;
            }
            if (cell is float floating)
            {
                value = floating;
                return true;
            }
            if (cell is decimal money)
            {
                value = (double)money;
                return true;
            }
            if (cell is int || cell is long || cell is short || cell is byte)
            {
                value = Convert.ToDouble(cell, CultureInfo.InvariantCulture);
                return true;
            }

            string text = cell.ToString().Trim();
            if (text.Length == 0 || IsDash(text) || text.IndexOf('%') >= 0)
                return false;

            text = text.Replace(",", string.Empty).Replace(" ", string.Empty).Replace("\u00A0", string.Empty);
            return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out value);
        }

        public static object CellAt(object[,] grid, int worksheetRow, int worksheetColumn)
        {
            if (grid == null || worksheetRow < 1 || worksheetColumn < 1)
                return null;

            int row = grid.GetLowerBound(0) + worksheetRow - 1;
            int column = grid.GetLowerBound(1) + worksheetColumn - 1;
            if (row < grid.GetLowerBound(0) || row > grid.GetUpperBound(0))
                return null;
            if (column < grid.GetLowerBound(1) || column > grid.GetUpperBound(1))
                return null;
            return grid[row, column];
        }

        public static int FindExactHeader(object[,] grid, params string[] names)
        {
            if (grid == null || names == null || names.Length == 0)
                return -1;

            int headerRow = grid.GetLowerBound(0);
            for (int column = grid.GetLowerBound(1); column <= grid.GetUpperBound(1); column++)
            {
                string text = CellText(grid[headerRow, column]);
                if (text.Length == 0)
                    continue;
                foreach (string name in names)
                {
                    if (string.IsNullOrEmpty(name))
                        continue;
                    if (text.Equals(name, StringComparison.OrdinalIgnoreCase))
                        return column;
                }
            }

            return -1;
        }

        public static int FindChangedHeader(object[,] grid)
        {
            if (grid == null)
                return -1;

            int headerRow = grid.GetLowerBound(0);
            int bestColumn = -1;
            int bestScore = 0;
            for (int column = grid.GetLowerBound(1); column <= grid.GetUpperBound(1); column++)
            {
                string text = CellText(grid[headerRow, column]);
                if (text.Length == 0)
                    continue;

                int score = 0;
                if (text.Equals(ChangedPct, StringComparison.OrdinalIgnoreCase))
                    score = 3;
                else if (text.Equals(Changed, StringComparison.OrdinalIgnoreCase))
                    score = 2;
                else if (text.IndexOf(Changed, StringComparison.OrdinalIgnoreCase) >= 0)
                    score = 1;

                if (score > bestScore)
                {
                    bestScore = score;
                    bestColumn = column;
                }
            }

            return bestColumn;
        }

        public static bool TryValidateDetails(IList<object[,]> sheets, out string error)
        {
            error = null;
            if (sheets == null || sheets.Count < 7)
            {
                error = "Compare Result needs 7 sheets";
                return false;
            }

            for (int index = 1; index <= 6; index++)
            {
                bool requireChanged = index == 3 || index == 6;
                if (!TryValidateDetailSheet(sheets[index], index + 1, requireChanged, out error))
                    return false;
            }

            return true;
        }

        public static bool TryValidateDetailSheet(object[,] grid, int sheetNumber, bool requireChanged, out string error)
        {
            error = null;
            if (grid == null)
            {
                error = "Sheet " + sheetNumber + " is empty";
                return false;
            }

            if (FindExactHeader(grid, InstanceId) < 0)
            {
                error = "Sheet " + sheetNumber + " row 1 must contain Instance Id";
                return false;
            }

            if (requireChanged && FindChangedHeader(grid) < 0)
            {
                error = "Sheet " + sheetNumber + " row 1 must contain Changed";
                return false;
            }

            return true;
        }

        public static string DetectSchema(object[,] grid)
        {
            if (grid == null)
                return string.Empty;

            string a3 = CellText(CellAt(grid, 3, 1));
            string b6 = CellText(CellAt(grid, 6, 2));
            string b7 = CellText(CellAt(grid, 7, 2));

            if (Contains(a3, "By SDS JCS"))
                return LegacySchema;
            if (Contains(b6, "Instance") && Contains(b7, "Connector"))
                return LegacySchema;

            for (int row = 1; row <= 3; row++)
            {
                for (int column = 1; column <= 4; column++)
                {
                    if (Contains(CellText(CellAt(grid, row, column)), "Result REPORT"))
                        return LegacySchema;
                }
            }

            if (IsModernLabel(b6) && IsModernLabel(b7))
                return ModernSchema;

            for (int row = 1; row <= 3; row++)
            {
                for (int column = 1; column <= 4; column++)
                {
                    string text = CellText(CellAt(grid, row, column));
                    if (Contains(text, "BIM 비교 요약") || Contains(text, "BIM 对比摘要"))
                        return ModernSchema;
                }
            }

            return string.Empty;
        }

        public static bool TryReadSummary(object[,] grid, string schema,
            out int insCount, out int conCount,
            out int addIns, out int delIns, out int modIns,
            out int addCon, out int delCon, out int modCon)
        {
            if (ModernSchema.Equals(schema))
            {
                return TryReadModernSummary(grid,
                    out insCount, out conCount,
                    out addIns, out delIns, out modIns,
                    out addCon, out delCon, out modCon);
            }

            return TryReadLegacySummary(grid,
                out insCount, out conCount,
                out addIns, out delIns, out modIns,
                out addCon, out delCon, out modCon);
        }

        public static bool TryReadLegacySummary(object[,] grid,
            out int insCount, out int conCount,
            out int addIns, out int delIns, out int modIns,
            out int addCon, out int delCon, out int modCon)
        {
            // Result REPORT: 6=이전, 7=현재, 8=추가, 9=삭제, 10=변경. E열 변경률은 읽지 않는다.
            return TryReadQuantityRows(grid, 6, 7, 8, 9, 10,
                out insCount, out conCount,
                out addIns, out delIns, out modIns,
                out addCon, out delCon, out modCon);
        }

        public static List<CompareInstanceRow> ReadInstances(object[,] grid)
        {
            var list = new List<CompareInstanceRow>();
            if (grid == null)
                return list;

            int idColumn = FindExactHeader(grid, InstanceId);
            if (idColumn < 0)
                return list;

            int nameColumn = FindExactHeader(grid, InstanceName);
            int xColumn = FindExactHeader(grid, PositionX, CoordinateX);
            int yColumn = FindExactHeader(grid, PositionY, CoordinateY);
            int zColumn = FindExactHeader(grid, PositionZ, CoordinateZ);
            int outfitColumn = FindExactHeader(grid, Outfit);
            int lateralColumn = FindExactHeader(grid, LateralNumber);
            int tagColumn = FindExactHeader(grid, Tag);
            int utilityColumn = FindExactHeader(grid, Utility);
            int changedColumn = FindChangedHeader(grid);

            for (int row = grid.GetLowerBound(0) + 1; row <= grid.GetUpperBound(0); row++)
            {
                if (!TryReadId(CellOf(grid, row, idColumn), out long id, out string idText))
                    continue;

                list.Add(new CompareInstanceRow
                {
                    Id = id,
                    IdText = idText,
                    Name = CellText(CellOf(grid, row, nameColumn)),
                    X = CellText(CellOf(grid, row, xColumn)),
                    Y = CellText(CellOf(grid, row, yColumn)),
                    Z = CellText(CellOf(grid, row, zColumn)),
                    Outfit = CellText(CellOf(grid, row, outfitColumn)),
                    LateralNumber = CellText(CellOf(grid, row, lateralColumn)),
                    Tag = CellText(CellOf(grid, row, tagColumn)),
                    Utility = CellText(CellOf(grid, row, utilityColumn)),
                    Changed = CellText(CellOf(grid, row, changedColumn))
                });
            }

            return list;
        }

        public static List<CompareConnectorRow> ReadConnectors(object[,] grid)
        {
            var list = new List<CompareConnectorRow>();
            if (grid == null)
                return list;

            int idColumn = FindExactHeader(grid, InstanceId);
            if (idColumn < 0)
                return list;

            int nameColumn = FindExactHeader(grid, InstanceName);
            int diameterColumn = FindExactHeader(grid, Diameter);
            int bdiColumn = FindExactHeader(grid, BimNozzle);
            int infoColumn = FindExactHeader(grid, Information);
            int changedColumn = FindChangedHeader(grid);

            for (int row = grid.GetLowerBound(0) + 1; row <= grid.GetUpperBound(0); row++)
            {
                if (!TryReadId(CellOf(grid, row, idColumn), out long id, out string idText))
                    continue;

                list.Add(new CompareConnectorRow
                {
                    Id = id,
                    IdText = idText,
                    Name = CellText(CellOf(grid, row, nameColumn)),
                    Diameter = CellText(CellOf(grid, row, diameterColumn)),
                    Bdi = CellText(CellOf(grid, row, bdiColumn)),
                    Information = CellText(CellOf(grid, row, infoColumn)),
                    Changed = CellText(CellOf(grid, row, changedColumn))
                });
            }

            return list;
        }

        private static bool TryReadModernSummary(object[,] grid,
            out int insCount, out int conCount,
            out int addIns, out int delIns, out int modIns,
            out int addCon, out int delCon, out int modCon)
        {
            // 비교결과 요약이 객체/커넥터 전용 열일 때만 사용한다. Result REPORT 에는 쓰지 않는다.
            return TryReadQuantityRows(grid, 3, 4, 6, 7, 8,
                out insCount, out conCount,
                out addIns, out delIns, out modIns,
                out addCon, out delCon, out modCon);
        }

        private static bool TryReadQuantityRows(object[,] grid,
            int previousColumn, int currentColumn, int addColumn, int deleteColumn, int modifyColumn,
            out int insCount, out int conCount,
            out int addIns, out int delIns, out int modIns,
            out int addCon, out int delCon, out int modCon)
        {
            insCount = conCount = addIns = delIns = modIns = addCon = delCon = modCon = 0;
            if (grid == null)
                return false;

            bool any = false;
            insCount = Baseline(grid, 6, previousColumn, currentColumn, ref any);
            addIns = Change(grid, 6, addColumn, ref any);
            delIns = Change(grid, 6, deleteColumn, ref any);
            modIns = Change(grid, 6, modifyColumn, ref any);

            conCount = Baseline(grid, 7, previousColumn, currentColumn, ref any);
            addCon = Change(grid, 7, addColumn, ref any);
            delCon = Change(grid, 7, deleteColumn, ref any);
            modCon = Change(grid, 7, modifyColumn, ref any);

            int changes = addIns + delIns + modIns + addCon + delCon + modCon;
            return any && (insCount > 0 || conCount > 0 || changes > 0);
        }

        private static int Baseline(object[,] grid, int row, int previousColumn, int currentColumn, ref bool any)
        {
            bool hasCurrent = TryParseCount(CellAt(grid, row, currentColumn), out int current);
            bool hasPrevious = TryParseCount(CellAt(grid, row, previousColumn), out int previous);
            if (hasCurrent || hasPrevious)
                any = true;
            if (hasCurrent && current > 0)
                return current;
            if (hasPrevious && previous > 0)
                return previous;
            if (hasCurrent)
                return current;
            return 0;
        }

        private static int Change(object[,] grid, int row, int column, ref bool any)
        {
            if (!TryParseCount(CellAt(grid, row, column), out int value))
                return 0;
            any = true;
            return value;
        }

        private static object CellOf(object[,] grid, int row, int column)
        {
            if (column < grid.GetLowerBound(1) || column > grid.GetUpperBound(1))
                return null;
            if (row < grid.GetLowerBound(0) || row > grid.GetUpperBound(0))
                return null;
            return grid[row, column];
        }

        private static bool WholeId(double number, out long id, out string idText)
        {
            id = 0;
            idText = string.Empty;
            if (number <= 0 || number > long.MaxValue)
                return false;

            double rounded = Math.Round(number);
            if (Math.Abs(number - rounded) > 0.0001)
                return false;

            id = (long)rounded;
            idText = id.ToString(CultureInfo.InvariantCulture);
            return true;
        }

        private static string FormatDouble(double number)
        {
            double rounded = Math.Round(number);
            if (Math.Abs(number - rounded) < 1e-9 && Math.Abs(number) < 1e15)
                return ((long)rounded).ToString(CultureInfo.InvariantCulture);
            return number.ToString("G15", CultureInfo.InvariantCulture);
        }

        private static bool Contains(string text, string token)
        {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(token))
                return false;
            return text.IndexOf(token, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool IsModernLabel(string label)
        {
            if (string.IsNullOrWhiteSpace(label))
                return false;
            return label.IndexOf("객체", StringComparison.OrdinalIgnoreCase) >= 0
                || label.IndexOf("커넥터", StringComparison.OrdinalIgnoreCase) >= 0
                || label.IndexOf("构件", StringComparison.OrdinalIgnoreCase) >= 0
                || label.IndexOf("连接点", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool IsDash(string text)
        {
            return text == "-" || text == "\u2014" || text == "\u2013" || text == "\u2015" || text == "\u2212";
        }
    }

    public sealed class CompareInstanceRow
    {
        public long Id;
        public string IdText;
        public string Name;
        public string X;
        public string Y;
        public string Z;
        public string Outfit;
        public string LateralNumber;
        public string Tag;
        public string Utility;
        public string Changed;
    }

    public sealed class CompareConnectorRow
    {
        public long Id;
        public string IdText;
        public string Name;
        public string Diameter;
        public string Bdi;
        public string Information;
        public string Changed;
    }
}
