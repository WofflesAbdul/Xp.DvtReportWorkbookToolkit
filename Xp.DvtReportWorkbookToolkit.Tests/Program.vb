
Module Program

    <STAThread()>
    Sub Main()
        Dim choice As String

        Do
            Console.Clear()
            DisplayMenu()

            Console.Write("  Select an operation: ")
            choice = Console.ReadLine()

            Console.WriteLine()

            Select Case choice
                Case "1"
                    ExcelTemplateTests.ExportTemplate()

                Case "2"
                    ExcelWorkbookCreatorTests.CreateNewExcel()

                Case "3"
                    ExcelWorkbookMergerTests.MergeFiles()

                Case "4"
                    ExcelWorkbookMergerTests.MergeAndSortFiles()

                Case "5"
                    ExcelWorkbookSorterTests.SortSheets()

                Case "6"
                    ExcelWorksheetAdderCoverPageTests.AddCoverPage()

                Case "7"
                    ExcelWorksheetAdderSummaryPageTests.AddSummaryPage()

                Case "8"
                    ExcelWorksheetMergerCoverPageTests.MergeCoverPage()

                Case "9"
                    ExcelWorksheetMergerSummaryPageTests.MergeSummaryPage()

                Case "10"
                    ExcelWorksheetMergerReportTests.MergeReportWorkbook()

                Case "0"
                    Exit Do

                Case Else
                    Console.WriteLine("  Invalid selection.")
            End Select

            If choice <> "0" Then
                Console.WriteLine()
                Console.Write("  Press any key to return to the menu...")
                Console.ReadKey()
            End If

        Loop
    End Sub

    Private Sub DisplayMenu()
        Console.WriteLine("==============================================================")
        Console.WriteLine("          XP.DVTREPORTWORKBOOKTOOLKIT - TEST RUNNER")
        Console.WriteLine("==============================================================")
        Console.WriteLine()

        Console.WriteLine("  TEMPLATE")
        Console.WriteLine("  ------------------------------------------------------------")
        DisplayMenuItem("1", "Export DVT Report Template")

        Console.WriteLine()
        Console.WriteLine("  WORKBOOK")
        Console.WriteLine("  ------------------------------------------------------------")
        DisplayMenuItem("2", "Create New DVT Workbook")
        DisplayMenuItem("3", "Merge Workbooks")
        DisplayMenuItem("4", "Merge and Sort Workbooks")
        DisplayMenuItem("5", "Sort Workbook")

        Console.WriteLine()
        Console.WriteLine("  WORKSHEETS")
        Console.WriteLine("  ------------------------------------------------------------")
        DisplayMenuItem("6", "Add Cover Page")
        DisplayMenuItem("7", "Add Summary Page")
        DisplayMenuItem("8", "Merge Cover Page")
        DisplayMenuItem("9", "Merge Summary Page")
        DisplayMenuItem("10", "Merge Report Workbook")

        Console.WriteLine()
        Console.WriteLine("==============================================================")
        DisplayMenuItem("0", "Exit")
        Console.WriteLine("==============================================================")
        Console.WriteLine()
    End Sub

    Private Sub DisplayMenuItem(number As String, description As String)
        Console.WriteLine("  {0,-5} | {1}", number, description)
    End Sub

End Module
