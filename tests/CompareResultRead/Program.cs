using System;
using System.Collections.Generic;
using MaterialSkinTemplate;

internal static class Program
{
    private static int failures;

    private static void Main()
    {
        NewChangedInstanceAcceptsBimGroupAtColumn7();
        OldChangedInstanceStillReadsColumn7();
        ChangedSheetWithoutChangedWordFails();
        LegacySummaryIgnoresRateColumn();
        ResultReportStaysLegacy();
        CoordinateAliasAndNumericId();
        ConnectorChangedColumnStaysSeven();
        BothLayoutsValidateTogether();

        if (failures > 0)
        {
            Console.Error.WriteLine("FAILED " + failures);
            Environment.Exit(1);
        }

        Console.WriteLine("OK");
    }

    private static void NewChangedInstanceAcceptsBimGroupAtColumn7()
    {
        object[,] sheet = Grid(4, 17);
        Set(sheet, 1,
            "Instance Id", "Instance Name", "Smart Lib Name", "Name", "Shape", "POC", "BIM Group Name",
            "POC_SIZE", "W x D x H", "Position X", "Position Y", "Position Z", "Changed(%)", "Details",
            "Lateral Number", "Tag", "Utility");
        Set(sheet, 2,
            "1001", "Pump-A", "LibA", "99", "Box", "2", "Group1",
            "50", "10 x 20 x 30", 1.5, 2.5, 3.5, "LN,PX", "detail",
            "LN-1", "TG-1", "N2");
        Set(sheet, 3, "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "");
        Set(sheet, 4, 1002d, "Valve-B", "LibB", "80", "Cyl", "1", "Group2",
            "25", "1 x 1 x 1", "4", "5", "6", "UT", "", "LN-2", "TG-2", "PW");

        string error;
        Check(CompareResultColumns.TryValidateDetailSheet(sheet, 4, true, out error), "new changed sheet validates");
        Check(error == null, "new changed sheet has no error");
        Check(CompareResultColumns.FindChangedHeader(sheet) == 13, "Changed(%) is column 13, not 7");
        Check(CompareResultColumns.CellText(sheet[1, 7]) == "BIM Group Name", "column 7 is BIM Group Name");

        List<CompareInstanceRow> rows = CompareResultColumns.ReadInstances(sheet);
        Check(rows.Count == 2, "two instance rows");
        Check(rows[0].IdText == "1001" && rows[0].Name == "Pump-A", "first id and name");
        Check(rows[0].Name != "99", "Smart Lib Name column is not Instance Name");
        Check(rows[0].X == "1.5" && rows[0].Y == "2.5" && rows[0].Z == "3.5", "position from columns 10-12");
        Check(rows[0].Outfit == "10 x 20 x 30", "outfit");
        Check(rows[0].LateralNumber == "LN-1" && rows[0].Tag == "TG-1" && rows[0].Utility == "N2", "ln tag utility");
        Check(rows[0].Changed == "LN,PX", "changed text from column 13");
        Check(rows[0].Changed != "Group1", "BIM Group Name is not the changed value");
        Check(rows[1].Id == 1002 && rows[1].IdText == "1002" && rows[1].Name == "Valve-B", "numeric id");
        Check(rows[1].Changed == "UT", "second changed text");
    }

    private static void OldChangedInstanceStillReadsColumn7()
    {
        object[,] sheet = Grid(2, 11);
        Set(sheet, 1,
            "Instance Id", "Instance Name", "Position X", "Position Y", "Position Z",
            "W x D x H", "Changed(%)", "Details", "Lateral Number", "Tag", "Utility");
        Set(sheet, 2, "2002", "Old-Pump", 4, 5, 6, "1 x 1 x 1", "UT", "d", "L9", "T9", "PW");

        string error;
        Check(CompareResultColumns.TryValidateDetailSheet(sheet, 4, true, out error), "old changed sheet validates");
        Check(CompareResultColumns.FindChangedHeader(sheet) == 7, "old Changed(%) stays at column 7");

        List<CompareInstanceRow> rows = CompareResultColumns.ReadInstances(sheet);
        Check(rows.Count == 1, "one old row");
        Check(rows[0].IdText == "2002" && rows[0].Name == "Old-Pump", "old id and name");
        Check(rows[0].X == "4" && rows[0].Y == "5" && rows[0].Z == "6", "old position");
        Check(rows[0].Outfit == "1 x 1 x 1" && rows[0].Changed == "UT", "old outfit and changed");
        Check(rows[0].LateralNumber == "L9" && rows[0].Tag == "T9" && rows[0].Utility == "PW", "old ln tag utility");
    }

    private static void ChangedSheetWithoutChangedWordFails()
    {
        object[,] sheet = Grid(1, 7);
        Set(sheet, 1, "Instance Id", "Instance Name", "Smart Lib Name", "Name", "Shape", "POC", "BIM Group Name");

        string error;
        Check(!CompareResultColumns.TryValidateDetailSheet(sheet, 4, true, out error), "missing Changed fails");
        Check(error != null && error.Contains("Sheet 4") && error.Contains("Changed"), "error names sheet 4 and Changed");
        Check(error.IndexOf("Col:", StringComparison.Ordinal) < 0, "error does not demand column 7");
    }

    private static void LegacySummaryIgnoresRateColumn()
    {
        object[,] summary = Grid(8, 12);
        summary[1, 1] = " Result REPORT ";
        summary[3, 1] = "By SDS JCS";
        summary[6, 2] = "Instances";
        summary[7, 2] = "Connectors";
        summary[6, 5] = "\u2014";
        summary[7, 5] = 0.064d;
        summary[6, 6] = "1,234";
        summary[6, 7] = "1,300";
        summary[6, 8] = "10";
        summary[6, 9] = "4";
        summary[6, 10] = "6";
        summary[7, 6] = 40;
        summary[7, 7] = 42;
        summary[7, 8] = 2;
        summary[7, 9] = 1;
        summary[7, 10] = 0;

        Check(CompareResultColumns.DetectSchema(summary) == CompareResultColumns.LegacySchema, "Result REPORT is legacy");

        int ins, con, addIns, delIns, modIns, addCon, delCon, modCon;
        bool ok = CompareResultColumns.TryReadLegacySummary(summary,
            out ins, out con, out addIns, out delIns, out modIns, out addCon, out delCon, out modCon);
        Check(ok, "legacy summary reads");
        Check(ins == 1300 && con == 42, "current counts, not previous and not the rate");
        Check(addIns == 10 && delIns == 4 && modIns == 6, "instance add del mod");
        Check(addCon == 2 && delCon == 1 && modCon == 0, "connector add del mod");

        object[,] zeroCurrent = Grid(8, 12);
        zeroCurrent[6, 2] = "Instances";
        zeroCurrent[7, 2] = "Connectors";
        zeroCurrent[3, 1] = "By SDS JCS";
        zeroCurrent[6, 6] = 80;
        zeroCurrent[6, 7] = 0;
        zeroCurrent[6, 8] = 3;
        zeroCurrent[7, 6] = 1;
        zeroCurrent[7, 7] = 1;
        ok = CompareResultColumns.TryReadLegacySummary(zeroCurrent,
            out ins, out con, out addIns, out delIns, out modIns, out addCon, out delCon, out modCon);
        Check(ok && ins == 80 && addIns == 3 && con == 1, "zero current falls back to previous");
    }

    private static void ResultReportStaysLegacy()
    {
        object[,] summary = Grid(7, 4);
        summary[1, 1] = " Result REPORT ";
        summary[3, 1] = "By SDS JCS";
        summary[6, 2] = "Instances";
        summary[7, 2] = "Connectors";
        Check(CompareResultColumns.DetectSchema(summary) == CompareResultColumns.LegacySchema,
            "By SDS JCS stays legacy");

        object[,] modern = Grid(7, 8);
        modern[1, 1] = "BIM 비교 요약";
        modern[6, 2] = "객체";
        modern[7, 2] = "커넥터";
        Check(CompareResultColumns.DetectSchema(modern) == CompareResultColumns.ModernSchema,
            "dedicated modern summary is still recognized");
    }

    private static void CoordinateAliasAndNumericId()
    {
        object[,] sheet = Grid(2, 5);
        Set(sheet, 1, "Instance Id", "Instance Name", "Coordinate X", "Coordinate Y", "Coordinate Z");
        Set(sheet, 2, 501d, "Coord-Pump", "8.25", "9", "10");

        string error;
        Check(CompareResultColumns.TryValidateDetailSheet(sheet, 2, false, out error), "add sheet without Changed passes");
        List<CompareInstanceRow> rows = CompareResultColumns.ReadInstances(sheet);
        Check(rows.Count == 1 && rows[0].IdText == "501" && rows[0].Name == "Coord-Pump", "coordinate sheet id");
        Check(rows[0].X == "8.25" && rows[0].Y == "9" && rows[0].Z == "10", "Coordinate X/Y/Z alias");
        Check(rows[0].Changed == string.Empty, "missing Changed column stays empty");
    }

    private static void ConnectorChangedColumnStaysSeven()
    {
        object[,] sheet = Grid(2, 11);
        Set(sheet, 1,
            "Instance Id", "Instance Name", "Position X", "Position Y", "Position Z",
            "Diameter", "Changed(%)", "Details", "No", "BIM Design Info(Nozzle)", "Information");
        Set(sheet, 2, "3003", "Con-A", 1, 2, 3, "25", "PX", "d", "1", "NOZ001", "nozzle info");

        string error;
        Check(CompareResultColumns.TryValidateDetailSheet(sheet, 7, true, out error), "changed connector validates");
        Check(CompareResultColumns.FindChangedHeader(sheet) == 7, "connector Changed(%) remains column 7");

        List<CompareConnectorRow> rows = CompareResultColumns.ReadConnectors(sheet);
        Check(rows.Count == 1, "one connector");
        Check(rows[0].IdText == "3003" && rows[0].Name == "Con-A", "connector id and name");
        Check(rows[0].Diameter == "25" && rows[0].Bdi == "NOZ001" && rows[0].Information == "nozzle info", "connector fields");
        Check(rows[0].Changed == "PX", "connector changed text");
    }

    private static void BothLayoutsValidateTogether()
    {
        var sheets = new List<object[,]>();
        sheets.Add(Grid(1, 1));
        sheets.Add(Detail("Instance Id", "Instance Name", "BIM Group Name"));
        sheets.Add(Detail("Instance Id", "Instance Name", "Name"));
        sheets.Add(NewChangedSheet());
        sheets.Add(Detail("Instance Id", "Instance Name", "Position X"));
        sheets.Add(Detail("Instance Id", "Instance Name", "Position Y"));
        sheets.Add(OldChangedSheet());

        string error;
        Check(CompareResultColumns.TryValidateDetails(sheets, out error), "old and new changed sheets both pass");

        sheets[3] = Detail("Instance Id", "Instance Name", "BIM Group Name");
        Check(!CompareResultColumns.TryValidateDetails(sheets, out error), "changed instance sheet still requires Changed");
        Check(error != null && error.StartsWith("Sheet 4", StringComparison.Ordinal), "failure is sheet 4");
    }

    private static object[,] NewChangedSheet()
    {
        object[,] sheet = Grid(1, 13);
        Set(sheet, 1,
            "Instance Id", "Instance Name", "Smart Lib Name", "Name", "Shape", "POC", "BIM Group Name",
            "POC_SIZE", "W x D x H", "Position X", "Position Y", "Position Z", "Changed(%)");
        return sheet;
    }

    private static object[,] OldChangedSheet()
    {
        object[,] sheet = Grid(1, 7);
        Set(sheet, 1, "Instance Id", "Instance Name", "Position X", "Position Y", "Position Z", "W x D x H", "Changed(%)");
        return sheet;
    }

    private static object[,] Detail(params string[] headers)
    {
        object[,] sheet = Grid(1, headers.Length);
        for (int i = 0; i < headers.Length; i++)
            sheet[1, i + 1] = headers[i];
        return sheet;
    }

    private static object[,] Grid(int rows, int columns)
    {
        return (object[,])Array.CreateInstance(typeof(object), new[] { rows, columns }, new[] { 1, 1 });
    }

    private static void Set(object[,] grid, int row, params object[] values)
    {
        for (int i = 0; i < values.Length; i++)
            grid[row, i + 1] = values[i];
    }

    private static void Check(bool condition, string name)
    {
        if (condition)
            return;
        failures++;
        Console.Error.WriteLine("FAIL " + name);
    }
}
