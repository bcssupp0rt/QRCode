Attribute VB_Name = "Barcodesoft"

Option Explicit

Public Function Code39(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code39 = obj.Code39(strToEncode)
Set obj = Nothing
End Function

Public Function Code39Check(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code39Check = obj.Code39Check(strToEncode)
Set obj = Nothing
End Function

Public Function Code39Ext(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code39Ext = obj.Code39Ext(strToEncode)
Set obj = Nothing
End Function

Public Function USSCode39(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
USSCode39 = obj.USSCode39(strToEncode)
Set obj = Nothing
End Function


Public Function UPCA(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
UPCA = obj.UPCA(strToEncode)
Set obj = Nothing
End Function

Public Function UPCE(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
UPCE = obj.UPCE(strToEncode)
Set obj = Nothing
End Function

Public Function Ean_13(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Ean_13 = obj.EAN13(strToEncode)
Set obj = Nothing
End Function

Public Function Ean_8(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Ean_8 = obj.EAN8(strToEncode)
Set obj = Nothing
End Function

Public Function Bookland(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Bookland = obj.Bookland(strToEncode)
Set obj = Nothing
End Function

Public Function Code11(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code11 = obj.Code11(strToEncode)
Set obj = Nothing
End Function

Public Function Code25(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code25 = obj.Code25(strToEncode)
Set obj = Nothing
End Function

Public Function Code25Check(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code25Check = obj.Code25Check(strToEncode)
Set obj = Nothing
End Function

Public Function ITF25(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
ITF25 = obj.I25(strToEncode)
Set obj = Nothing
End Function

Public Function ITF25Check(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
ITF25Check = obj.I25Check(strToEncode)
Set obj = Nothing
End Function

Public Function MSI(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
MSI = obj.MSI(strToEncode)
Set obj = Nothing
End Function

Public Function Code93(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code93 = obj.Code93(strToEncode)
Set obj = Nothing
End Function

Public Function Codabar(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Codabar = obj.Codabar(strToEncode)
Set obj = Nothing
End Function

Public Function IM(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
IM = obj.IM(strToEncode)
Set obj = Nothing
End Function

Public Function RoyalMail(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
RoyalMail = obj.RoyalMail(strToEncode)
Set obj = Nothing
End Function

Public Function MasterCarton(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
MasterCarton = obj.MasterCarton(strToEncode)
Set obj = Nothing
End Function

Public Function Telepen(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Telepen = obj.Telepen(strToEncode)
Set obj = Nothing
End Function

Public Function TelepenNumeric(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
TelepenNumeric = obj.TelepenNumeric(strToEncode)
Set obj = Nothing
End Function

Public Function GS1128(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
GS1128 = obj.GS1128(strToEncode)
Set obj = Nothing
End Function

Public Function Code128A(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code128A = obj.Code128A(strToEncode)
Set obj = Nothing
End Function

Public Function Code128B(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code128B = obj.Code128B(strToEncode)
Set obj = Nothing
End Function

Public Function Code128C(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code128C = obj.Code128C(strToEncode)
Set obj = Nothing
End Function

Public Function Code128AWCheck(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code128A = obj.Code128AWCheck(strToEncode)
Set obj = Nothing
End Function

Public Function Code128BWCheck(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code128B = obj.Code128BWCheck(strToEncode)
Set obj = Nothing
End Function

Public Function Code128CWCheck(strToEncode As String) As String
Dim obj As cruflBCS.CLinear
Set obj = New cruflBCS.CLinear
Code128C = obj.Code128CWCheck(strToEncode)
Set obj = Nothing
End Function

Public Function PDF417(strToEncode As String) As String
Dim obj As cruflBCS.CPDF417
Set obj = New cruflBCS.CPDF417
PDF417 = obj.Encode(strToEncode)
Set obj = Nothing
End Function

Public Function MicroPDF417(strToEncode As String) As String
Dim obj As cruflBCS.CMicroPDF417
Set obj = New cruflBCS.CMicroPDF417
MicroPDF417 = obj.Encode(strToEncode)
Set obj = Nothing
End Function

Public Function DataMatrix(strToEncode As String) As String
Dim obj As cruflBCS.CDatamatrix
Set obj = New cruflBCS.CDatamatrix
DataMatrix = obj.Encode(strToEncode)
Set obj = Nothing
End Function

Public Function DataMatrixOption(strToEncode As String, nFormat As Integer) As String
Dim obj As cruflBCS.CDatamatrix
Set obj = New cruflBCS.CDatamatrix
DataMatrix = obj.EncodeCR(strToEncode, 0, nFormat, 0, 0)
Set obj = Nothing
End Function


Public Function GS1DataMatrix(strToEncode As String) As String
Dim obj As cruflBCS.CDataMatrix
Set obj = New cruflBCS.CDataMatrix
GS1DataMatrix = obj.EncodeCR(strToEncode, 0, 0, 0, 1)
Set obj = Nothing
End Function


Public Function QRCode(strToEncode As String) As String
Dim obj As cruflBCS.CQRCode
Set obj = New cruflBCS.CQRCode
QRCode = obj.Encode(strToEncode)
Set obj = Nothing
End Function

Public Function QRCodeOption(strToEncode As String, ErrorLevel As Integer, Format As Integer, SwissFlag As Integer) As String
Dim obj As cruflBCS.CQRCode
Set obj = New cruflBCS.CQRCode
QRCodeOption = obj.EncodeCR(strToEncode, 0, ErrorLevel, Format, SwissFlag)
Set obj = Nothing
End Function


Public Function MicroQRCode(strToEncode As String) As String
Dim obj As cruflBCS.CMicroQRCode
Set obj = New cruflBCS.CMicroQRCode
MicroQRCode = obj.Encode(strToEncode)
Set obj = Nothing
End Function

Public Function Aztec(strToEncode As String) As String
Dim obj As cruflBCS.CAztec
Set obj = New cruflBCS.CAztec
Aztec = obj.Encode(strToEncode)
Set obj = Nothing
End Function

Public Function MaxiCode(strToEncode As String) As String
Dim obj As cruflBCS.CMaxicode
Set obj = New cruflBCS.CMaxicode
MaxiCode = obj.EncodeCR(strToEncode, 0, 4)
Set obj = Nothing
End Function

Public Function Databar14(strToEncode As String) As String
Dim obj As cruflBCS.CDatabar
Set obj = New cruflBCS.CDatabar
Databar14 = obj.Databar14(strToEncode)
Set obj = Nothing
End Function

Public Function DatabarStk(strToEncode As String) As String
Dim obj As cruflBCS.CDatabar
Set obj = New cruflBCS.CDatabar
DatabarStk = obj.DatabarStack(strToEncode)
Set obj = Nothing
End Function

Public Function DatabarStkOmni(strToEncode As String) As String
Dim obj As cruflBCS.CDatabar
Set obj = New cruflBCS.CDatabar
DatabarStkOmni = obj.DatabarStkOmni(strToEncode)
Set obj = Nothing
End Function

Public Function DatabarLtd(strToEncode As String) As String
Dim obj As cruflBCS.CDatabar
Set obj = New cruflBCS.CDatabar
DatabarLtd = obj.DatabarLtd(strToEncode)
Set obj = Nothing
End Function

Public Function DatabarExp(strToEncode As String) As String
Dim obj As cruflBCS.CDatabar
Set obj = New cruflBCS.CDatabar
DatabarExp = obj.DatabarExp(strToEncode)
Set obj = Nothing
End Function

Public Function DatabarExpStk(strToEncode As String) As String
Dim obj As cruflBCS.CDatabar
Set obj = New cruflBCS.CDatabar
DatabarExpStk = obj.DatabarExpStk(strToEncode)
Set obj = Nothing
End Function

