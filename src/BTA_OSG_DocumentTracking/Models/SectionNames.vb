Option Explicit On
Option Strict On

Namespace BTA_OSG
    ''' <summary>
    ''' Section desk names are one fact: filter combos list them, analytics seeds one
    ''' stat row per desk, the default-section mapper returns them, and the release
    ''' guard compares against the records desk.
    ''' </summary>
    Public Class SectionNames
        Public Const All As String = "All Sections"
        Public Const Records As String = "Records Section"
        Public Const Secretariat As String = "Secretariat"
        Public Const Legislative As String = "Legislative Section"
        Public Const Finance As String = "Finance Section"
        Public Const Travel As String = "Travel Section"
        Public Const SGOffice As String = "Office of the Secretary-General"
        Public Const Archival As String = "Central Archival"

        Public Shared ReadOnly DeskNames As String() = {Records, Secretariat, Legislative, Finance, Travel}
    End Class
End Namespace
