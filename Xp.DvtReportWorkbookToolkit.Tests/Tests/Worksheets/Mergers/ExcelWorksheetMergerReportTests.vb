Imports System.Windows.Forms

Public NotInheritable Class ExcelWorksheetMergerReportTests

    Public Shared Sub MergeReportWorkbook()
        Dim destinationFile As String
        Dim sourceFile As String

        Using dialog As New OpenFileDialog()
            dialog.Title = "Select Destination Workbook"
            dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx"

            If dialog.ShowDialog() <> DialogResult.OK Then
                Console.WriteLine("Operation cancelled.")
                Return
            End If

            destinationFile = dialog.FileName
        End Using

        Using dialog As New OpenFileDialog()
            dialog.Title = "Select Source Report Workbook"
            dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx"

            If dialog.ShowDialog() <> DialogResult.OK Then
                Console.WriteLine("Operation cancelled.")
                Return
            End If

            sourceFile = dialog.FileName
        End Using

        If String.Equals(destinationFile, sourceFile, StringComparison.OrdinalIgnoreCase) Then
            Console.WriteLine("The source and destination workbooks must be different.")
            Return
        End If

        Dim reportProgress As Action(Of Integer) =
            Sub(value)
                Console.WriteLine("Progress: " & value & "%")
            End Sub

        Dim reportStatus As Action(Of String) =
            Sub(value)
                Console.WriteLine(value)
            End Sub

        ExcelWorksheetMergerReport.MergeReportWorkbook(
            destinationFile,
            sourceFile,
            reportProgress,
            reportStatus)

        Console.WriteLine("Report workbook merged successfully.")
    End Sub

End Class