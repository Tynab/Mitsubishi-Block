Imports System.Math

''' <summary>
''' Calculation rules with no UI, so they can be unit-tested.
''' </summary>
Public Module BlockCalc
    ''' <summary>
    ''' One module in millimetres. Inputs below MODULE_LIMIT are counted in modules.
    ''' </summary>
    Public Const MODULE_MM As Decimal = 910D

    ''' <summary>
    ''' Inputs below this value are modules, inputs from this value up are millimetres.
    ''' </summary>
    Public Const MODULE_LIMIT As Decimal = 30D

    ''' <summary>
    ''' Blocks are ordered in lots of this many.
    ''' </summary>
    Public Const BLOCKS_PER_LOT As Integer = 30

    ''' <summary>
    ''' The order always keeps at least this many spare blocks.
    ''' </summary>
    Public Const MIN_SPARE As Integer = 10

    ''' <summary>
    ''' Convert an input to millimetres: values below 30 are modules of 910 mm.
    ''' </summary>
    ''' <param name="value">Input value.</param>
    ''' <returns>Millimetres.</returns>
    Public Function ToMillimetres(value As Decimal) As Decimal
        Return If(value < MODULE_LIMIT, value * MODULE_MM, value)
    End Function

    ''' <summary>
    ''' Perimeter of the W x H rectangle in metres, rounded up to a whole metre.
    ''' </summary>
    ''' <param name="w">Width in mm.</param>
    ''' <param name="h">Height in mm.</param>
    ''' <returns>Metres.</returns>
    Public Function PerimeterM(w As Decimal, h As Decimal) As Decimal
        Return Ceiling((w + h) * 2D / 1000D)
    End Function

    ''' <summary>
    ''' Surface of the W x H rectangle in m², rounded up to a whole m².
    ''' </summary>
    ''' <param name="w">Width in mm.</param>
    ''' <param name="h">Height in mm.</param>
    ''' <returns>Square metres.</returns>
    Public Function SurfaceM2(w As Decimal, h As Decimal) As Decimal
        Return Ceiling(w * h / 1000000D)
    End Function

    ''' <summary>
    ''' Number of blocks, unchanged from the original rule:
    ''' P (m) + S (m²), plus at least MIN_SPARE spare blocks, rounded up to a whole lot of 30.
    ''' So 20 gives 30, 21 gives 60 and 30 gives 60.
    ''' </summary>
    ''' <param name="perimeterM">Perimeter in metres (already rounded up).</param>
    ''' <param name="surfaceM2">Surface in m² (already rounded up).</param>
    ''' <returns>Blocks.</returns>
    Public Function BlockCount(perimeterM As Decimal, surfaceM2 As Decimal) As Decimal
        Return Ceiling((perimeterM + surfaceM2 + MIN_SPARE) / BLOCKS_PER_LOT) * BLOCKS_PER_LOT
    End Function
End Module
