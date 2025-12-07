using System;
using System.Data;
// ...existing using directives...

public partial class Form1 : Form
{
    // ...existing code...

    private void btnLoadData_Click(object sender, EventArgs e)
    {
        // ...existing code before loading/iterating DsPdf...

        // Ensure DsPdf exists and is a DataTable
        if (DsPdf == null)
        {
            // ...existing fallback/notification...
            return;
        }

        // Iterate rows in DsPdf and process rows whose column 2 == "Mới"
        foreach (DataRow row in DsPdf.Rows)
        {
            // Safely read column 2 (index 1)
            string col2 = row.Table.Columns.Count > 1 ? (row[1]?.ToString() ?? string.Empty) : string.Empty;
            if (!string.Equals(col2, "Mới", StringComparison.OrdinalIgnoreCase))
                continue;

            // Before processing, set column 1 (index 0) from "Mới" => "Đang xử lý"
            if (row.Table.Columns.Count > 0)
                row[0] = "Đang xử lý";

            // Process this row (reads column 4 for path and runs existing logic)
            bool success = ProcessPdfEntry(row);

            // Update final status
            if (row.Table.Columns.Count > 0)
                row[0] = success ? "Xong" : "Lỗi";
        }

        // ...existing code after processing DsPdf (e.g., refresh UI)...
    }

    // Helper: process a single DataRow from DsPdf
    private bool ProcessPdfEntry(DataRow row)
    {
        // Read full PDF path from column 4 (index 3)
        string pdfPath = row.Table.Columns.Count > 3 ? (row[3]?.ToString() ?? string.Empty) : string.Empty;
        if (string.IsNullOrWhiteSpace(pdfPath))
            return false;

        try
        {
            // --- Begin: existing processing logic for this PDF ---
            // Insert your existing PDF processing code here. Example:
            //    ProcessPdfFile(pdfPath, row);
            //
            // If your processing requires returning success/failure, adapt accordingly.
            // --- End: existing processing logic ---

            return true;
        }
        catch (Exception)
        {
            // ...existing error logging (e.g., log ex.Message) ...
            return false;
        }
    }

    // ...existing code...
}
