VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cGDIPlusDockRenderer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : cGDIPlusDockRenderer.cls
' Author    : beededea
' Date      : 05/11/2026
' Purpose   : Implements the contract using GDI+, in Visual Basic 6.0 (VB6), interfaces are created using regular Class Modules (.cls) that contain only declarations without any implementation code.
'             Because VB6 does not feature an explicit Interface keyword like modern VB.NET, a normal class acts as an abstract contract or blueprint. Other classes
'             then adopt this contract using the Implements keyword. The subroutines, functions, and properties inside an interface class contain absolutely no executable code. They are essentially just empty shell definitions.
'             The background is that VB6 does not support traditional class inheritance (inheriting code from a base class), interface classes are the primary tool used to achieve polymorphism—allowing different objects to be
'             treated interchangeably through a common interface
'---------------------------------------------------------------------------------------

Option Explicit

'Any class implementing IDockRenderer must provide all three methods with matching signatures.
Implements IDockRenderer

Private mIconCount As Long

Private mFrameActive As Boolean

'---------------------------------------------------------------------------------------
' Procedure : IDockRenderer_BeginFrame
' Author    : beededea
' Date      : 29/11/2026
' Purpose   : GDI+ initialisation creating a bitmap in memory that our VB6/GDIP application writes to directly. Called each animation interval. This is the entire drawing area for everything.
'---------------------------------------------------------------------------------------
'
Private Sub IDockRenderer_BeginFrame()

   On Error GoTo IDockRenderer_BeginFrame_Error

    If mFrameActive Then Exit Sub
    
    mIconCount = 0

'    Debug.Print "----- BEGIN FRAME -----"
        
    ' 1. create a device independent bitmap (the backbuffer) and return a handle, hBmpMemory, providing it a handle to device context allocated memory previously created with CreateCompatibleDC,
    '     providing size information and setting any attributes to the new bitmap
    ' 2. Make the device context dcMemory use the bitmap (obtain the GDI+ graphics context)
    ' 3. Create a GDIP graphic object and provide a pointer 'gdipFullScreenBitmap' using a handle to the bitmap graphic section assigned to the device context
    
    Call createNewGDIPBitmap

    mFrameActive = True

   On Error GoTo 0
   Exit Sub

IDockRenderer_BeginFrame_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure IDockRenderer_BeginFrame of Class Module cGDIPlusDockRenderer"
    
End Sub

'---------------------------------------------------------------------------------------
' Procedure : IDockRenderer_DrawIcon
' Author    : beededea
' Date      : 28/11/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub IDockRenderer_DrawIcon(ByVal Icon As cwMainIcon, ByVal showSmall As Boolean)

    On Error GoTo IDockRenderer_DrawIcon_Error

    If Not mFrameActive Then Exit Sub
    
    mIconCount = mIconCount + 1

'    Debug.Print "Icon: " & Icon.FileName
'    Debug.Print "Position: "; Icon.X; ","; Icon.Y
'    Debug.Print "Size: "; Icon.Width; "x"; Icon.Height

    ' pass the values to the icon properties
'    Icon.Height = iconWidthPxls
'    Icon.Width = iconWidthPxls
'    Icon.X = iconPosLeftPxls
'    Icon.Y = iconCurrentTopYPxls

    ' display the icon in the dock
    If showSmall = True Then ' display the small size icon or the red X if icon missing
        Call newUpdateDisplayUsingSmallIcon(Icon, mIconCount)
    Else
        If IconIndex = mIconCount Then
            Call newUpdateDisplayUsingLargeIcon(Icon, True, mIconCount)
        Else
            Call newUpdateDisplayUsingLargeIcon(Icon, False, mIconCount)
        End If
    End If

    'now draw the icon text above the selected icon
    Call newDrawTextAboveIcon(Icon, mIconCount)
    
    On Error GoTo 0
    Exit Sub

IDockRenderer_DrawIcon_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure IDockRenderer_DrawIcon of Class Module cGDIPlusDockRenderer"
            Resume Next
          End If
    End With
    
End Sub

Private Sub IDockRenderer_EndFrame()

    ' Complete GDI+ rendering

    If Not mFrameActive Then Exit Sub

'    Debug.Print "Icons drawn: "; mIconCount
'    Debug.Print "----- END FRAME -----"

    ' Release temporary resources, iconBitmap and gdipFullScreenBitmap
    ' now update the screen image using win32 API to update the all the placed GDiP elements
    Call updateScreenUsingGDIPBitmap

    mFrameActive = False

End Sub
