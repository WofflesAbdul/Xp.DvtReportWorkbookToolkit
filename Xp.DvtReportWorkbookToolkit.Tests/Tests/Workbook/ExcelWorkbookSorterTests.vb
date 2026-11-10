Imports System.IO
Imports System.Windows.Forms
Imports Xp.DvtReportWorkbookToolkit

Public NotInheritable Class ExcelWorkbookSorterTests

    Public Shared Sub SortSheets()
        Using dialog As New OpenFileDialog()
            dialog.Title = "Select Workbook to Sort"
            dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
            dialog.Multiselect = False

            If dialog.ShowDialog() <> DialogResult.OK Then
                Console.WriteLine("Operation cancelled.")
                Return
            End If

            Dim workbookPath As String = dialog.FileName
            Dim sorter As New ExcelWorkbookSorter()

            sorter.SortSheets(workbookPath)

            Console.WriteLine("Workbook sorted successfully: " & workbookPath)
        End Using
    End Sub

End Class