Option Explicit On
Option Strict On

Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    ''' <summary>
    ''' EmbeddedDB.SanitizeCardUid is the one card-UID sanitizer: login lookup, claim
    ''' enrolment, and card issue all depend on it, so its strip-trim-upper contract
    ''' and its null safety are pinned here.
    ''' </summary>
    <TestClass>
    Public Class EmbeddedDBSanitizerTests
        <TestMethod>
        Public Sub SanitizeCardUid_StripsControlCharactersAndNormalizes()
            ' The wedge reader pads a swipe with STX/ETX; a pasted UID can carry tabs.
            Dim cleaned = EmbeddedDB.SanitizeCardUid(Chr(2) & "  ab12 " & Chr(3) & vbTab)
            Assert.AreEqual("AB12", cleaned, "Control padding and surrounding spaces must go; the result is uppercase.")
        End Sub

        <TestMethod>
        Public Sub SanitizeCardUid_HandlesNullAndEmpty()
            Assert.AreEqual("", EmbeddedDB.SanitizeCardUid(Nothing), "A null dump sanitizes to empty, never throws.")
            Assert.AreEqual("", EmbeddedDB.SanitizeCardUid(""), "An empty dump sanitizes to empty.")
        End Sub
    End Class
End Namespace
