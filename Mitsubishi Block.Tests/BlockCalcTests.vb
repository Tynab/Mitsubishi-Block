Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class BlockCalcTests
    <TestMethod>
    Public Sub ToMillimetres_ModulesBelow30()
        Assert.AreEqual(910D, ToMillimetres(1D))
        Assert.AreEqual(2275D, ToMillimetres(2.5D))
        Assert.AreEqual(7553D, ToMillimetres(8.3D))
        Assert.AreEqual(30D, ToMillimetres(30D))
        Assert.AreEqual(1500D, ToMillimetres(1500D))
    End Sub

    <TestMethod>
    Public Sub PerimeterAndSurface_RoundUpToWholeUnits()
        Assert.AreEqual(13D, PerimeterM(3640D, 2730D)) ' (3.64 + 2.73) * 2 = 12.74 m
        Assert.AreEqual(10D, SurfaceM2(3640D, 2730D)) ' 9.9372 m²
    End Sub

    <TestMethod>
    Public Sub PerimeterAndSurface_ExactValuesDoNotRoundUp()
        Assert.AreEqual(6D, PerimeterM(1000D, 2000D))
        Assert.AreEqual(2D, SurfaceM2(1000D, 2000D))
    End Sub

    <TestMethod>
    Public Sub BlockCount_KeepsCurrentRule()
        ' P + S plus at least 10 spare, rounded up to a lot of 30 (as the old loop did)
        Assert.AreEqual(30D, BlockCount(1D, 0D))
        Assert.AreEqual(30D, BlockCount(10D, 10D))
        Assert.AreEqual(60D, BlockCount(11D, 10D))
        Assert.AreEqual(60D, BlockCount(20D, 10D))
        Assert.AreEqual(60D, BlockCount(30D, 20D))
        Assert.AreEqual(90D, BlockCount(30D, 21D))
    End Sub

    <TestMethod>
    Public Sub BlockCount_MatchesOldLoopForEveryTotal()
        For total = 0 To 1000
            Dim expected = 0
            For i = 10 To 100
                If (total + i) Mod 30 = 0 Then
                    expected = total + i
                    Exit For
                End If
            Next
            Assert.AreEqual(CDec(expected), BlockCount(CDec(total), 0D), $"total {total}")
        Next
    End Sub

    <TestMethod>
    Public Sub Example_4x3Modules()
        Dim w = ToMillimetres(4D) ' 3640
        Dim h = ToMillimetres(3D) ' 2730
        Dim p = PerimeterM(w, h)
        Dim s = SurfaceM2(w, h)
        Assert.AreEqual(13D, p)
        Assert.AreEqual(10D, s)
        Assert.AreEqual(60D, BlockCount(p, s))
    End Sub
End Class
