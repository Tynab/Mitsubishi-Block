Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class InputParserTests
    <DataTestMethod>
    <DataRow("1500", "1500")>
    <DataRow("1,500", "1500")>
    <DataRow("１，５００", "1500")>
    <DataRow(" 1500 ", "1500")>
    <DataRow("1,500.5", "1500.5")>
    <DataRow("25mm", "25")>
    <DataRow("25 mm", "25")>
    <DataRow("２５ｍｍ", "25")>
    <DataRow("2.5", "2275")>
    <DataRow("8.3", "7553")>
    <DataRow("3", "2730")>
    <DataRow("29", "26390")>
    <DataRow("30", "30")>
    Public Sub ParseLength_Valid(text As String, expected As String)
        Dim mm As Decimal
        Assert.AreEqual(LengthInput.Valid, ParseLength(text, mm))
        Assert.AreEqual(Decimal.Parse(expected, Globalization.CultureInfo.InvariantCulture), mm)
    End Sub

    <DataTestMethod>
    <DataRow("")>
    <DataRow("   ")>
    <DataRow("0")>
    <DataRow("0.0")>
    <DataRow("0mm")>
    Public Sub ParseLength_Done(text As String)
        Dim mm As Decimal
        Assert.AreEqual(LengthInput.Done, ParseLength(text, mm))
        Assert.AreEqual(0D, mm)
    End Sub

    <TestMethod>
    Public Sub ParseLength_Nothing_IsDone()
        Dim mm As Decimal
        Assert.AreEqual(LengthInput.Done, ParseLength(Nothing, mm))
    End Sub

    <DataTestMethod>
    <DataRow("1,5")>
    <DataRow("1,50")>
    <DataRow("15,00")>
    <DataRow("abc")>
    <DataRow("-5")>
    <DataRow("1.2.3")>
    <DataRow("1e3")>
    <DataRow("1e30")>
    <DataRow("2000000")>
    <DataRow("mm")>
    Public Sub ParseLength_Invalid(text As String)
        Dim mm As Decimal
        Assert.AreEqual(LengthInput.Invalid, ParseLength(text, mm))
        Assert.AreEqual(0D, mm)
    End Sub

    <TestMethod>
    Public Sub FmtNum_Formats()
        Assert.AreEqual("2275", FmtNum(2275D))
        Assert.AreEqual("1820.5", FmtNum(1820.5D))
        Assert.AreEqual("0", FmtNum(0D))
        Assert.AreEqual("1000000", FmtNum(1000000D))
    End Sub
End Class
