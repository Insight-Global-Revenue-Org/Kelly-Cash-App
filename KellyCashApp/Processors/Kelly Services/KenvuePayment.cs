using ClosedXML.Excel;
using KellyCashApp.Configuration;
using KellyCashApp.Models;
using KellyCashApp.Services;
using System.Globalization;
using System.Text.RegularExpressions;

namespace KellyCashApp.Processors.Kelly_Services
{
    internal static class KenvuePayment
    {
        private const int HeaderRow = 1;
        private const int FirstDataRow = 2;

        // Detects a Johnson & Johnson payment based on its fixed row-1 headers.
        public static bool IsKenvueFormat(
            IXLWorksheet worksheet)
        {
            string identifier =
                worksheet.Cell("A1")
                    .GetString()
                    .Trim();

            return identifier.Contains(
                "Kenvue",
                StringComparison.OrdinalIgnoreCase);
        }

        public static string Process(
            XLWorkbook workbook,
            IXLWorksheet worksheet,
            string inputPath,
            Dictionary<string, List<OirMatch>> openInvoiceMatches,
            Dictionary<string, KenvueVmsMatch>? vmsMatches = null)
        {
            // ---------------------------------------------------------
            // Find required Kenvue payment columns.
            // Headers are always on row 1.
            // ---------------------------------------------------------

            int invoiceCol = FindColumn(
                worksheet,
                HeaderRow,
                "Invoice");

            int weekEndingCol = FindColumn(
                worksheet,
                HeaderRow,
                "Week Ending Date");

            int itemCol = FindColumn(
                worksheet,
                HeaderRow,
                "User Char 1");

            int taxCol = FindColumn(
                worksheet,
                HeaderRow,
                "Tax");

            int lineTotalCol = FindColumn(
                worksheet,
                HeaderRow,
                "Line Total");

            if (invoiceCol == -1 ||
                weekEndingCol == -1 ||
                itemCol == -1 ||
                taxCol == -1 ||
                lineTotalCol == -1)
            {
                throw new Exception(
                    "Missing one or more required Kenvue payment columns.");
            }

            // Convert the OIR dictionary into individual rows
            // so we can search by name/date/amount.
            var oirRows = BuildOirRows(openInvoiceMatches);

            // Track OIR invoices that have already been matched.
            var usedInvoices = new HashSet<string>(
                StringComparer.OrdinalIgnoreCase);

            var outputRows = new List<KenvueOutputRow>();

            int lastRow =
                worksheet.LastRowUsed()?.RowNumber()
                ?? FirstDataRow;

            // Reuse your existing contractor name-change system.
            var nameChanges = Rename.LoadNameChanges();

            // ---------------------------------------------------------
            // Process each Kenvue payment row.
            // ---------------------------------------------------------

            for (int row = FirstDataRow;
                 row <= lastRow;
                 row++)
            {
                string invoiceNumber =
                worksheet.Cell(row, invoiceCol)
                    .GetString()
                    .Trim();

                if (string.IsNullOrWhiteSpace(invoiceNumber))
                    continue;

                // Ignore completely blank rows.
                if (string.IsNullOrWhiteSpace(invoiceNumber))
                    continue;

                DateTime weekEndingDate =
                    GetDateValue(
                        worksheet.Cell(row, weekEndingCol));

                if (weekEndingDate == DateTime.MinValue)
                    continue;

                string formattedWeekEndingDate =
                    weekEndingDate.ToString(
                        "MM/dd/yyyy",
                        CultureInfo.InvariantCulture);

                string item =
                    worksheet.Cell(row, itemCol)
                        .GetString()
                        .Trim();

                decimal tax =
                    GetDecimalValue(
                        worksheet.Cell(row, taxCol));

                decimal aggregateAmountPaid =
                    GetDecimalValue(
                        worksheet.Cell(row, lineTotalCol));

                // -----------------------------------------------------
                // Find contractor name through the J&J VMS report.
                //
                // Payment:
                // InvoiceID
                //
                //          ↓
                //
                // VMS:
                // Invoice ID -> Fee Description -> WorkerName
                // -----------------------------------------------------

                string name = "";
                string feeDescription = "";
                DateTime? feeMonth = null;

                if (vmsMatches != null &&
                    vmsMatches.TryGetValue(
                     invoiceNumber,
                        out KenvueVmsMatch? vmsMatch))
                {
                    name = vmsMatch.WorkerName;

                    feeDescription = vmsMatch.FeeDescription;

                    feeMonth = vmsMatch.FeeMonth;

                    name = Rename.ApplyNameChange(
                        name,
                        nameChanges);
                }

                string concat =
                    string.IsNullOrWhiteSpace(name)
                        ? ""
                        : $"{name} {formattedWeekEndingDate}";

                // -----------------------------------------------------
                // Build the possible OIR invoice pool.
                //
                // WeekEndingDate does NOT affect invoice matching.
                //
                // Once the contractor name is recovered from the
                // Johnson & Johnson VMS report, consider every OIR
                // invoice belonging to that contractor.
                // -----------------------------------------------------

                // -----------------------------------------------------
                // KENVUE INVOICE MATCHING HIERARCHY
                //
                // Priority 1: Fixed Fee Milestone name + embedded month.
                // Priority 2: Exact OIR Week Ending month.
                // Priority 3: First 7 days of the following month.
                // -----------------------------------------------------

                OirLookupRow? bestMatch = null;

                if (!string.IsNullOrWhiteSpace(name) &&
                    feeMonth.HasValue)
                {
                    DateTime targetMonth = new DateTime(
                        feeMonth.Value.Year,
                        feeMonth.Value.Month,
                        1);

                    DateTime nextMonth =
                        targetMonth.AddMonths(1);

                    DateTime nextMonthCutoff =
                        nextMonth.AddDays(7);

                    string normalizedName = Regex.Replace(
                        name.Trim(),
                        @"\s+",
                        " ");

                    // -------------------------------------------------
                    // PRIORITY 1:
                    // Fixed Fee Milestone matching.
                    //
                    // Search all OIR rows using the embedded contractor
                    // name and billing month instead of Week Ending Date.
                    // -------------------------------------------------

                    var fixedFeeMatches = oirRows
                        .Where(x =>
                            !string.IsNullOrWhiteSpace(x.Invoice) &&
                            !usedInvoices.Contains(x.Invoice.Trim()))
                        .Where(x =>
                        {
                            if (!TryParseFixedFeeMilestone(
                                x.Name,
                                out string milestoneName,
                                out DateTime milestoneMonth))
                            {
                                return false;
                            }

                            return milestoneName.Equals(
                                       normalizedName,
                                       StringComparison.OrdinalIgnoreCase)
                                   && milestoneMonth == targetMonth;
                        })
                        .ToList();

                    bestMatch = FindClosestInvoiceMatch(
                        fixedFeeMatches,
                        aggregateAmountPaid);

                    // -------------------------------------------------
                    // If no valid Fixed Fee Milestone match was found,
                    // fall back to standard contractor matching.
                    // -------------------------------------------------

                    if (bestMatch == null)
                    {
                        var possibleMatches = oirRows
                            .Where(x =>
                                x.Name.Equals(
                                    name,
                                    StringComparison.OrdinalIgnoreCase))
                            .ToList();

                        // ---------------------------------------------
                        // PRIORITY 2:
                        // Exact OIR Week Ending month and year.
                        // ---------------------------------------------

                        var exactMonthMatches = possibleMatches
                            .Where(x =>
                                x.WeekEndingDate >= targetMonth &&
                                x.WeekEndingDate < nextMonth)
                            .ToList();

                        bestMatch = FindClosestInvoiceMatch(
                            exactMonthMatches,
                            aggregateAmountPaid);

                        // ---------------------------------------------
                        // PRIORITY 3:
                        // First 7 days of the following month.
                        // ---------------------------------------------

                        if (bestMatch == null)
                        {
                            var nextMonthMatches = possibleMatches
                                .Where(x =>
                                    x.WeekEndingDate >= nextMonth &&
                                    x.WeekEndingDate < nextMonthCutoff)
                                .ToList();

                            bestMatch = FindClosestInvoiceMatch(
                                nextMonthMatches,
                                aggregateAmountPaid);
                        }
                    }
                }

                if (bestMatch != null)
                {
                    // Prevent this invoice from being matched again.
                    usedInvoices.Add(bestMatch.Invoice.Trim());

                    outputRows.Add(
                        new KenvueOutputRow
                        {
                            WeekEndingDate =
                                formattedWeekEndingDate,

                            Name =
                                name,

                            Invoice =
                                bestMatch.Invoice,

                            AmountDue =
                                bestMatch.AmountDue,

                            AggregateAmountPaid =
                                aggregateAmountPaid,

                            Tax =
                                tax,

                            // Always preserve the complete VMS Fee Description.
                            Notes =
                                feeDescription,

                            Item =
                                item,

                            Concat =
                                concat,

                            InvoiceNumber =
                                invoiceNumber
                        });
                }
                else
                {
                    outputRows.Add(
                        new KenvueOutputRow
                        {
                            WeekEndingDate =
                                formattedWeekEndingDate,

                            Name =
                                name,

                            Invoice =
                                "",

                            AmountDue =
                                0,

                            AggregateAmountPaid =
                                aggregateAmountPaid,

                            Tax =
                                tax,

                            // If the VMS lookup succeeded, always retain
                            // whatever Fee Description was present —
                            // even if no contractor name could be parsed.
                            Notes =
                                feeDescription,

                            Item =
                                item,

                            Concat =
                                concat,

                            InvoiceNumber =
                                invoiceNumber
                        });
                }
            }

            // ---------------------------------------------------------
            // Capture total before clearing the original worksheet.
            // ---------------------------------------------------------

            decimal total =
                outputRows.Sum(
                    x => x.AggregateAmountPaid);

            // Remove pictures/shapes before rebuilding the worksheet.
            foreach (var picture in worksheet.Pictures.ToList())
            {
                picture.Delete();
            }

            worksheet.Clear(XLClearOptions.All);

            worksheet.Style.Fill
                .SetBackgroundColor(
                    XLColor.NoColor);

            // ---------------------------------------------------------
            // Final Johnson & Johnson output columns.
            // ---------------------------------------------------------

            string[] headers =
            {
                "Week Ending Date",
                "Name",
                "Invoice",
                "Amount Due",
                "Aggregate Amount Paid",
                "Tax",
                "Notes",
                "Item",
                "Concat",
                "Invoice Number"
            };

            for (int col = 1;
                 col <= headers.Length;
                 col++)
            {
                worksheet.Cell(1, col).Value =
                    headers[col - 1];
            }

            // ---------------------------------------------------------
            // Write output rows.
            // ---------------------------------------------------------

            for (int i = 0;
                 i < outputRows.Count;
                 i++)
            {
                int outputRow = i + 2;

                var item = outputRows[i];

                worksheet.Cell(outputRow, 1).Value =
                    item.WeekEndingDate;

                worksheet.Cell(outputRow, 2).Value =
                    item.Name;

                worksheet.Cell(outputRow, 3).Value =
                    item.Invoice;

                worksheet.Cell(outputRow, 4).Value =
                    item.AmountDue;

                worksheet.Cell(outputRow, 5).Value =
                    item.AggregateAmountPaid;

                worksheet.Cell(outputRow, 6).Value =
                    item.Tax;

                worksheet.Cell(outputRow, 7).Value =
                    item.Notes;

                worksheet.Cell(outputRow, 8).Value =
                    item.Item;

                worksheet.Cell(outputRow, 9).Value =
                    item.Concat;

                worksheet.Cell(outputRow, 10).Value =
                    item.InvoiceNumber;
            }

            ApplyFormatting(
                worksheet,
                outputRows.Count + 1,
                headers.Length);

            // ---------------------------------------------------------
            // Save final file.
            // ---------------------------------------------------------

            string downloadsPath =
                Settings.GetRemittanceSavePath();

            string formattedTotal =
                total.ToString(
                    "$#,##0.00;($#,##0.00)",
                    CultureInfo.InvariantCulture);

            string processedDate =
                DateTime.Now.ToString(
                    "M.d.yyyy",
                    CultureInfo.InvariantCulture);

            string outputPath =
                    GetUniqueOutputPath(
                        downloadsPath,
                        $"Kenvue {processedDate} - {formattedTotal}.xlsx");

            workbook.SaveAs(outputPath);

            Analytics.LogRemittanceRun(
                $"Kenvue - {formattedTotal}");

            return outputPath;
        }

        private static bool TryParseFixedFeeMilestone(
    string consultant,
    out string workerName,
    out DateTime feeMonth)
        {
            workerName = "";
            feeMonth = DateTime.MinValue;

            if (string.IsNullOrWhiteSpace(consultant))
                return false;

            Match milestoneMatch = Regex.Match(
                consultant,
                @"^\s*Fixed\s+Fee\s+Milestone\s*\((?<content>.+)\)\s*$",
                RegexOptions.IgnoreCase);

            if (!milestoneMatch.Success)
                return false;

            string content = milestoneMatch
                .Groups["content"]
                .Value
                .Trim();

            string months =
                @"January|February|March|April|May|June|" +
                @"July|August|September|October|November|December|" +
                @"Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec";

            string datePattern =
                $@"\b(?<month>{months})\.?\s+['‘’]?\s*" +
                @"(?<year>\d{4}|\d{2})(?!\w)\s*['‘’]?";

            MatchCollection dateMatches = Regex.Matches(
                content,
                datePattern,
                RegexOptions.IgnoreCase);

            if (dateMatches.Count != 1)
                return false;

            Match dateMatch = dateMatches[0];

            string monthText =
                dateMatch.Groups["month"].Value;

            string yearText =
                dateMatch.Groups["year"].Value;

            if (!int.TryParse(yearText, out int year))
                return false;

            // Convert two-digit years into four-digit years.
            if (yearText.Length == 2)
                year += 2000;

            string monthAbbreviation =
                monthText.Substring(0, 3);

            if (!DateTime.TryParseExact(
                monthAbbreviation,
                "MMM",
                CultureInfo.InvariantCulture,
                DateTimeStyles.None,
                out DateTime parsedMonth))
            {
                return false;
            }

            if (year < 1 || year > 9999)
                return false;

            feeMonth = new DateTime(
                year,
                parsedMonth.Month,
                1);

            // Remove the embedded month and year.
            workerName = content.Remove(
                dateMatch.Index,
                dateMatch.Length);

            // Remove surrounding separators.
            workerName = workerName.Trim(
                ' ', '-', '–', '—', ',', ':', ';');

            // Normalize whitespace.
            workerName = Regex.Replace(
                workerName,
                @"\s+",
                " ").Trim();

            return !string.IsNullOrWhiteSpace(workerName);
        }

        // =============================================================
        // OIR HELPERS
        // =============================================================

        private static List<OirLookupRow> BuildOirRows(
            Dictionary<string, List<OirMatch>> openInvoiceMatches)
        {
            var rows = new List<OirLookupRow>();

            foreach (var item in openInvoiceMatches)
            {
                // OIR dictionary keys look like:
                // John Smith 08/15/2026
                //
                // Separate the contractor name from the date.
                Match match = Regex.Match(
                    item.Key,
                    @"^(?<name>.+)\s(?<date>\d{1,2}/\d{1,2}/\d{2,4})$");

                if (!match.Success)
                    continue;

                string name =
                    match.Groups["name"]
                        .Value
                        .Trim();

                if (!DateTime.TryParse(
                    match.Groups["date"].Value,
                    out DateTime weekEnding))
                {
                    continue;
                }

                foreach (var oirMatch in item.Value)
                {
                    rows.Add(
                        new OirLookupRow
                        {
                            Name = name,
                            WeekEndingDate = weekEnding,
                            Invoice = oirMatch.DocumentNumber,
                            AmountDue = oirMatch.RemainingAmount,
                            Concat = item.Key
                        });
                }
            }

            return rows;
        }

        // =============================================================
        // SINGLE INVOICE AMOUNT MATCHING
        // =============================================================

        private static OirLookupRow? FindClosestInvoiceMatch(
            List<OirLookupRow> possibleMatches,
            decimal targetAmount)
        {
            const decimal allowedPercentDifference = 0.40m;

            if (possibleMatches.Count == 0)
                return null;

            if (targetAmount == 0)
                return null;

            // Find the ONE OIR invoice whose Amount Due
            // is closest to the Kenvue LineTotal.
            OirLookupRow? bestMatch =
                possibleMatches
                    .OrderBy(x =>
                        Math.Abs(
                            x.AmountDue - targetAmount))
                    .FirstOrDefault();

            if (bestMatch == null)
                return null;

            decimal difference =
                Math.Abs(
                    bestMatch.AmountDue -
                    targetAmount);

            decimal allowedDifference =
                Math.Abs(
                    targetAmount *
                    allowedPercentDifference);

            // Closest invoice still has to fall inside 40%.
            if (difference > allowedDifference)
                return null;

            return bestMatch;
        }

        // =============================================================
        // EXCEL HELPERS
        // =============================================================

        private static int FindColumn(
            IXLWorksheet worksheet,
            int headerRow,
            string headerName)
        {
            int lastColumn =
                worksheet.LastColumnUsed()
                    ?.ColumnNumber()
                ?? 100;

            for (int col = 1;
                 col <= lastColumn;
                 col++)
            {
                string headerText =
                    worksheet
                        .Cell(headerRow, col)
                        .GetString()
                        .Trim();

                if (headerText.Equals(
                    headerName,
                    StringComparison.OrdinalIgnoreCase))
                {
                    return col;
                }
            }

            return -1;
        }

        private static DateTime GetDateValue(
            IXLCell cell)
        {
            if (cell.Value.IsDateTime)
            {
                return cell.GetDateTime();
            }

            string raw =
                cell.GetString()
                    .Trim();

            if (DateTime.TryParse(
                raw,
                out DateTime parsed))
            {
                return parsed;
            }

            return DateTime.MinValue;
        }

        private static decimal GetDecimalValue(
            IXLCell cell)
        {
            string raw =
                cell.Value
                    .ToString()
                    .Replace("$", "")
                    .Replace(",", "")
                    .Replace("(", "-")
                    .Replace(")", "")
                    .Trim();

            return decimal.TryParse(
                raw,
                NumberStyles.Any,
                CultureInfo.InvariantCulture,
                out decimal result)
                    ? result
                    : 0;
        }

        // =============================================================
        // FORMATTING
        // =============================================================

        private static void ApplyFormatting(
            IXLWorksheet worksheet,
            int lastRow,
            int lastColumn)
        {
            var range =
                worksheet.Range(
                    1,
                    1,
                    lastRow,
                    lastColumn);

            range.Style.Font.FontName =
                "Aptos Narrow";

            range.Style.Font.FontSize =
                9;

            range.Style.Border.OutsideBorder =
                XLBorderStyleValues.Thin;

            range.Style.Border.InsideBorder =
                XLBorderStyleValues.Thin;

            range.Style.Alignment.Vertical =
                XLAlignmentVerticalValues.Center;

            worksheet.Row(1)
                .Style.Font.Bold = true;

            worksheet.Row(1)
                .Style.Fill.BackgroundColor =
                XLColor.FromHtml("#FCE4D6");

            worksheet.Row(1).Height = 15;

            // Currency formatting.
            worksheet.Column(4)
                .Style.NumberFormat.Format =
                "$#,##0.00;($#,##0.00)";

            worksheet.Column(5)
                .Style.NumberFormat.Format =
                "$#,##0.00;($#,##0.00)";

            worksheet.Column(6)
                .Style.NumberFormat.Format =
                "$#,##0.00;($#,##0.00)";

            for (int row = 2;
                 row <= lastRow;
                 row++)
            {
                worksheet.Row(row).Height = 13;
            }

            worksheet.Columns()
                .AdjustToContents();

            // Fixed widths similar to Microsoft.
            worksheet.Column(1).Width = 18;
            worksheet.Column(2).Width = 24;
            worksheet.Column(3).Width = 18;
            worksheet.Column(4).Width = 18;
            worksheet.Column(5).Width = 24;
            worksheet.Column(6).Width = 14;
            worksheet.Column(7).Width = 38;
            worksheet.Column(8).Width = 24;
            worksheet.Column(9).Width = 32;
            worksheet.Column(10).Width = 20;

            // Don't let Notes become ridiculously tall.
            worksheet.Column(7)
                .Style.Alignment.WrapText = false;

            // ---------------------------------------------------------
            // Highlight anything that did not successfully match.
            // ---------------------------------------------------------

            for (int row = 2;
      row <= lastRow;
      row++)
            {
                string name =
                    worksheet.Cell(row, 2)
                        .GetString()
                        .Trim();

                string invoice =
                    worksheet.Cell(row, 3)
                        .GetString()
                        .Trim();

                string item =
                    worksheet.Cell(row, 8)
                        .GetString()
                        .Trim();

                decimal amountDue =
                    GetDecimalValue(
                        worksheet.Cell(row, 4));

                // ---------------------------------------------------------
                // RULE 2:
                // If no contractor name could be parsed from the VMS
                // Fee Description, highlight the entire row very light red.
                //
                // Red takes priority over blue.
                // ---------------------------------------------------------

                if (string.IsNullOrWhiteSpace(name))
                {
                    worksheet.Range(
                        row,
                        1,
                        row,
                        lastColumn)
                        .Style.Fill.BackgroundColor =
                        XLColor.FromHtml("#F4CCCC");
                }

                // ---------------------------------------------------------
                // RULE 3:
                // Contractor exists, but no OIR invoice was within 5%.
                // Keep your gray unmatched-row behavior.
                // ---------------------------------------------------------

                else if (string.IsNullOrWhiteSpace(invoice))
                {
                    worksheet.Range(
                        row,
                        1,
                        row,
                        lastColumn)
                        .Style.Fill.BackgroundColor =
                        XLColor.FromHtml("#F2F2F2");
                }

                // Amount Due of zero stays red text.
                if (amountDue <= 0)
                {
                    worksheet.Cell(row, 4)
                        .Style.Font.FontColor =
                        XLColor.Red;
                }
            }

            worksheet.Range(
                1,
                1,
                lastRow,
                lastColumn)
                .SetAutoFilter();
        }

        // =============================================================
        // FILE SAVE HELPER
        // =============================================================

        private static string GetUniqueOutputPath(
            string folderPath,
            string fileName)
        {
            string name =
                Path.GetFileNameWithoutExtension(
                    fileName);

            string extension =
                Path.GetExtension(
                    fileName);

            string path =
                Path.Combine(
                    folderPath,
                    fileName);

            int counter = 1;

            while (File.Exists(path))
            {
                path =
                    Path.Combine(
                        folderPath,
                        $"{name} ({counter}){extension}");

                counter++;
            }

            return path;
        }

        // =============================================================
        // INTERNAL OUTPUT MODELS
        // =============================================================

        private class KenvueOutputRow
        {
            public string WeekEndingDate { get; set; } = "";

            public string Name { get; set; } = "";

            public string Invoice { get; set; } = "";

            public decimal AmountDue { get; set; }

            public decimal AggregateAmountPaid { get; set; }

            public decimal Tax { get; set; }

            public string Notes { get; set; } = "";

            public string Item { get; set; } = "";

            public string Concat { get; set; } = "";

            public string InvoiceNumber { get; set; } = "";
        }

        private class OirLookupRow
        {
            public string Name { get; set; } = "";

            public DateTime WeekEndingDate { get; set; }

            public string Invoice { get; set; } = "";

            public decimal AmountDue { get; set; }

            public string Concat { get; set; } = "";
        }
    }
}