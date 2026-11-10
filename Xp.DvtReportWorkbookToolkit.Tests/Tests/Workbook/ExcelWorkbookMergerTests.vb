Imports System.Windows.Forms

Public NotInheritable Class ExcelWorkbookMergerTests

    Public Shared Sub MergeFiles()
        RunMergeOperation(sortAfterMerge:=False)
    End Sub

    Public Shared Sub MergeAndSortFiles()
        RunMergeOperation(sortAfterMerge:=True)
    End Sub

    Private Shared Sub RunMergeOperation(sortAfterMerge As Boolean)
        Dim baseFile As String

        Using dialog As New OpenFileDialog()
            dialog.Title = "Select Base Workbook"
            dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
            dialog.Multiselect = False

            If dialog.ShowDialog() <> DialogResult.OK Then
                Console.WriteLine("Operation cancelled.")
                Return
            End If

            baseFile = dialog.FileName
        End Using

        Dim targetFiles As String()

        Using dialog As New OpenFileDialog()
            dialog.Title = "Select Workbooks to Merge"
            dialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
            dialog.Multiselect = True

            If dialog.ShowDialog() <> DialogResult.OK Then
                Console.WriteLine("Operation cancelled.")
                Return
            End If

            targetFiles = dialog.FileNames
        End Using

        If targetFiles.Any(Function(file) String.Equals(file, baseFile, StringComparison.OrdinalIgnoreCase)) Then
            Console.WriteLine("The base workbook cannot also be selected as a target.")
            Return
        End If

        Dim merger As New ExcelWorkbookMerger()

        Dim reportProgress As Action(Of Integer) =
            Sub(value)
                Console.WriteLine("Progress: " & value & "%")
            End Sub

        Dim reportStatus As Action(Of String) =
            Sub(value)
                Console.WriteLine(value)
            End Sub

        If sortAfterMerge Then
            merger.MergeAndSortFiles(baseFile, targetFiles, reportProgress, reportStatus)
        Else
            merger.MergeFiles(baseFile, targetFiles, reportProgress, reportStatus)
        End If

        Console.WriteLine("Operation completed successfully.")
    End Sub

End Class