VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LayoutInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mFieldCol(1 To 14) As Long

Public FirstRow As Long
Public LastRow As Long
Public BlockHeight As Long

Public Property Get FieldCol(ByVal index As Long) As Long
    FieldCol = mFieldCol(index)
End Property

Public Property Let FieldCol(ByVal index As Long, ByVal value As Long)
    mFieldCol(index) = value
End Property
