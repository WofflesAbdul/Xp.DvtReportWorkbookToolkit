
Imports System.Text.RegularExpressions

''' <summary>
''' Converts worksheet suffixes containing VPSU percentages into sortable indices.
''' </summary>
Public Module VpsuSequence

    ''' <summary>
    ''' Returns a sortable index for a VPSU percentage.
    ''' Prioritizes 100%, followed by higher percentages in ascending order,
    ''' then lower percentages in descending order.
    ''' </summary>
    ''' <param name="suffix">The part of the worksheet name after the base test name.</param>
    ''' <returns>An integer index; smaller values have higher priority.</returns>
    Public Function GetVpsuIndex(suffix As String) As Integer
        If String.IsNullOrWhiteSpace(suffix) Then Return Integer.MaxValue

        Dim match As Match = Regex.Match(suffix, "(\d+)%V\b", RegexOptions.IgnoreCase)
        If Not match.Success Then Return Integer.MaxValue

        Dim percentage As Integer = Integer.Parse(match.Groups(1).Value)

        If percentage >= 100 Then Return percentage - 100

        Return 100 + (100 - percentage)
    End Function

End Module
