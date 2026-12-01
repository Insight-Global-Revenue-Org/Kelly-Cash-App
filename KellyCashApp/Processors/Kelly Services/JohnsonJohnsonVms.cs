using ClosedXML.Excel;
using KellyCashApp.Models;
using System.Text.RegularExpressions;

namespace KellyCashApp.Processors.Kelly_Services
{
    internal static class JohnsonJohnsonVms
    {
        public static Dictionary<string, JohnsonJohnsonVmsMatch> Import(
            string filePath)
        {
            using var stream = new FileStream(
                filePath,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite);

            using var workbook = new XLWorkbook(stream);

            var worksheet = workbook.Worksheet(1);

            int headerRow = FindHeaderRow(worksheet);

            int invoiceIdCol =
                FindColumn(worksheet, headerRow, "Invoice ID");

            int feeDescriptionCol =
                FindColumn(worksheet, headerRow, "Fee Description");

            var matches =
                new Dictionary<string, JohnsonJohnsonVmsMatch>(
                    StringComparer.OrdinalIgnoreCase);

            int lastRow =
                worksheet.LastRowUsed()?.RowNumber() ?? headerRow;

            for (int row = headerRow + 1; row <= lastRow; row++)
            {
                string invoiceId =
                    worksheet.Cell(row, invoiceIdCol)
                        .GetString()
                        .Trim();

                string feeDescription =
                    worksheet.Cell(row, feeDescriptionCol)
                        .GetString()
                        .Trim();

                if (string.IsNullOrWhiteSpace(invoiceId) ||
                    string.IsNullOrWhiteSpace(feeDescription))
                {
                    continue;
                }

                string workerName =
                    ExtractWorkerName(feeDescription);

                DateTime? feeMonth =
                    ExtractFeeMonth(feeDescription);



                // IMPORTANT:
                // Even if we could not parse a contractor name,
                // still keep the VMS record so Fee Description
                // can be written to Notes.
                matches[invoiceId] =
                    new JohnsonJohnsonVmsMatch(
                        InvoiceId: invoiceId,
                        WorkerName: workerName,
                        FeeDescription: feeDescription,
                        FeeMonth: feeMonth
                    );
            }

            return matches;
        }

        private static int FindHeaderRow(
            IXLWorksheet worksheet)
        {
            // First try row 1.
            if (FindColumn(
                worksheet,
                1,
                "Invoice ID",
                throwIfMissing: false) != -1)
            {
                return 1;
            }

            // If Invoice ID was not on row 1,
            // try row 2.
            if (FindColumn(
                worksheet,
                2,
                "Invoice ID",
                throwIfMissing: false) != -1)
            {
                return 2;
            }

            throw new Exception(
                "Could not find the 'Invoice ID' header " +
                "on row 1 or row 2 of the Johnson & Johnson VMS report.");
        }

        private static int FindColumn(
            IXLWorksheet worksheet,
            int headerRow,
            string headerName,
            bool throwIfMissing = true)
        {
            int lastColumn =
                worksheet.LastColumnUsed()?.ColumnNumber() ?? 100;

            for (int col = 1; col <= lastColumn; col++)
            {
                string value =
                    worksheet.Cell(headerRow, col)
                        .GetString()
                        .Trim();

                if (value.Equals(
                    headerName,
                    StringComparison.OrdinalIgnoreCase))
                {
                    return col;
                }
            }

            if (throwIfMissing)
            {
                throw new Exception(
                    $"Could not find required J&J VMS column: {headerName}");
            }

            return -1;
        }

        private static string ExtractWorkerName(
            string feeDescription)
        {
            if (string.IsNullOrWhiteSpace(feeDescription))
                return "";

            string value = Regex.Replace(
                feeDescription.Trim(),
                @"\s+",
                " ");

            string months =
                @"January|February|March|April|May|June|" +
                @"July|August|September|October|November|December|" +
                @"Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec";

            string pattern =
                $@"^(?<name>.+?)" +
                $@"(?=" +

                    // John Smith Bonus Dec. 2025
                    // John Smith Bonus
                    $@"\s+Bonus\b" +

                    // John Smith worked 40 hours
                    $@"|\s+worked\s+\d+(?:\.\d+)?\s+hours?\b" +

                    // John Smith 4 OT hours
                    // John Smith 167.49/184 ST Hours
                    $@"|\s+\d+(?:\.\d+)?(?:\s*/\s*\d+(?:\.\d+)?)?\s+(?:OT|ST|Straight\s+Time)\s+hours?\b" +

                    // John Smith 35.33 Hours OT
                    $@"|\s+\d+(?:\.\d+)?(?:\s*/\s*\d+(?:\.\d+)?)?\s+hours?\s+(?:OT|ST)\b" +

                    // John Smith 176 Hours
                    // John Smith 180/184 Hours
                    $@"|\s+\d+(?:\.\d+)?(?:\s*/\s*\d+(?:\.\d+)?)?\s+hours?\b" +

                    // John Smith Expense
                    $@"|\s+Expenses?\b" +

                    // John Smith Jan Expenses
                    $@"|\s+(?:{months})\.?\s+Expenses?\b" +

                    // John Smith December 2025
                    // John Smith December 2025 ...
                    $@"|\s+(?:{months})\.?\s+\d{{4}}\b" +

                    // John Smith June 26'
                    // John Smith April '26
                    $@"|\s+(?:{months})\.?\s*(?:['‘’]\s*\d{{2}}|\d{{2}}\s*['‘’])(?!\w)" +

                    // John Smith $167.48 expense WE 8/8/2026
                    // John Smith $1,234.50
                    $@"|\s+\$\s*\d[\d,]*(?:\.\d+)?" +

                    // John Smith WE 10/4/26
                    // John Smith W.E. 2.28.26
                    $@"|\s+(?:WE|W\.E\.)\s+\d{{1,2}}[./-]\d{{1,2}}[./-]\d{{2,4}}\b" +

                    // John Smith 10.11.26
                    $@"|\s+\d{{1,2}}[./-]\d{{1,2}}[./-]\d{{2,4}}\b" +

                $@")";

            Match match = Regex.Match(
                value,
                pattern,
                RegexOptions.IgnoreCase);

            if (!match.Success)
                return "";

            string workerName = match.Groups["name"].Value.Trim();

            workerName = Regex.Replace(
                workerName,
                @"\s*[-–—]\s*$",
                "");

            return ToTitleCase(workerName.Trim());
        }

        private static DateTime? ExtractFeeMonth(
    string feeDescription)
        {
            if (string.IsNullOrWhiteSpace(feeDescription))
                return null;

            string value = Regex.Replace(
                feeDescription.Trim(),
                @"\s+",
                " ");

            string months =
                @"January|February|March|April|May|June|" +
                @"July|August|September|October|November|December|" +
                @"Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec";

            Match namedMonthMatch = Regex.Match(
                value,
                $@"\b(?<month>{months})\.?\s+(?<year>\d{{4}})\b",
                RegexOptions.IgnoreCase);

            if (namedMonthMatch.Success)
            {
                string monthText =
                    namedMonthMatch.Groups["month"].Value;

                string yearText =
                    namedMonthMatch.Groups["year"].Value;

                string combined =
                    $"{monthText} 1 {yearText}";

                if (DateTime.TryParse(
                    combined,
                    out DateTime parsedMonth))
                {
                    return new DateTime(
                        parsedMonth.Year,
                        parsedMonth.Month,
                        1);
                }
            }


            Match dateMatch = Regex.Match(
                value,
                @"\b(?<month>\d{1,2})[./-](?<day>\d{1,2})[./-](?<year>\d{2,4})\b");

            if (dateMatch.Success)
            {
                int month =
                    int.Parse(
                        dateMatch.Groups["month"].Value);

                int year =
                    int.Parse(
                        dateMatch.Groups["year"].Value);

                if (year < 100)
                {
                    year += 2000;
                }

                if (month >= 1 &&
                    month <= 12)
                {
                    return new DateTime(
                        year,
                        month,
                        1);
                }
            }

            // No usable month/year existed.
            return null;
        }

        private static string ToTitleCase(string value)
        {
            return System.Globalization.CultureInfo
                .CurrentCulture
                .TextInfo
                .ToTitleCase(value.ToLower());
        }
    }
}