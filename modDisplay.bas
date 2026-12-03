Attribute VB_Name = "modDisplayDock"
'---------------------------------------------------------------------------------------
' Module    : modDisplay
' Author    : beededea
' Date      : 05/11/2026
' Purpose   :
'---------------------------------------------------------------------------------------

Option Explicit

Public bumpFactor As Single
Public IconIndex As Single
Public dynamicSizeModifierPxls As Double
Public saveStartLeftPxls As Long

Private lngFont As Long
Private lngBrush As Long
Private lngFontFamily As Long
Private lngCurrentFont As Long
Private lngFormat As Long

'---------------------------------------------------------------------------------------
' Procedure : updateDisplayFromIconCollection
' Author    : beededea
' Date      : 05/11/2026
' Purpose   : updateDisplayFromIconCollection is the main animator. Called by a fast timer it sizes and positions the
'             icons for animation ultimately using GDI+ to select the correct icon image (small/large and transparent/opaque)
'             placing the icons from left to right, the previous drawDockByCursorEntryPosition places all the icons according to the position
'             they find themselves in when the cursor enters the dock.
'             This routine simply takes those stored positions and then animates them sequentially from a to z
'---------------------------------------------------------------------------------------
'
Public Sub updateDisplayFromIconCollection()

    Dim showSmall As Boolean ' passed around byRef
    Dim thiskey As String
    Dim thiskey2 As String
    Dim textWidth As Integer
    Dim leftGrpMember As Integer
    Dim iconCount As Integer
    Dim leftmostResizedIcon As Integer
    Dim rightmostResizedIcon As Integer

    Dim Icon As cwMainIcon

    ' Check that the collection exists.
    If sDockIcons Is Nothing Then Exit Sub

    ' Check that a renderer has been assigned.
    If gDockRenderer Is Nothing Then Exit Sub

    On Error GoTo updateDisplayFromIconCollection_Error
    
    ' Tell the renderer that a new frame is starting, clears the whole previously drawn image section and the animation continues
    gDockRenderer.BeginFrame
   
    'iconPosLeftPxls = saveStartLeftPxls

    'draw the theme or skin behind the icons
    If rDtheme <> vbNullString And rDtheme <> "Blank" Then Call applyThemeSkinToDock
        
    Call determineDynamicIconRangeToAnimate(leftmostResizedIcon, rightmostResizedIcon)
    
    bumpFactor = 1.2 ' this determines the 'bumpiness' of the transition of switching from one icon to the next
    If usedMenuFlag = False Then ' only recalculate dynamicSizeModifierPxls for the bump animation when the menu has not recently been used
        
        ' this is the actual line that calculates the animated icon size to the function that does the main animation
        dynamicSizeModifierPxls = ((apiMouse.X) - iconStoreLeftPixels(IconIndex)) / (bumpFactor)
    
    Else
        usedMenuFlag = False ' the menu causes the mouse to move far away from the icon centre and so icon sizing was massive
    End If
    
    'stage 1 * migrate the routines to mdlSdMain below, changed supporting private vars to public and ensure each works.
    'stage 2 * animate using this routine instead of the sequential bubble animation
    'stage 3 * duplicate each routine, modify the usage of global vars to use local icon properties and test
    'stage 4 wip move the positioning code out of the GDI+ routines
    'stage 5 comment out the old code

    iconCount = 0

    ' For Each Icon In sDockIcons ' we cannot use this foreach as dragging to the dock needs to complete and the new icon added to the collection
        ' iconCount = iconCount + 1
        
    ' resize all the icons as we run through each in the loop, display them just before the end of the loop, pass each icon to the renderer.
    For iconCount = iconArrayLowerBound To rdIconUpperBound ' loop through all the icons one by one
                
        ' the routines that follow size the icons one by one
        
        ' set this icon to the icon in the collection (later passed to each subroutine byVal which allows a change to icon properties but not replacement or removal of the icon object)
        Set Icon = sDockIcons(iconCount)
        
        ' size all small icons to the left of the main icons, each sized as per small mode, do it just ONCE, all the other icons will take that same size without recalculating
        If iconCount = iconArrayLowerBound Then Call newSizeEachSmallIconToLeft(Icon, iconCount, leftmostResizedIcon, False)

        ' test to see if this icon is the main fullsize icon
        Call newSizeFullSizeIcon(Icon, iconCount, showSmall)
        
        ' test to see if this icon is within the group of icons immediately to the left of the main icon, resized dynamically
        Call newSizeEachResizedIconToLeft(Icon, iconCount, leftmostResizedIcon, showSmall) ' <- working on this routine

        ' test to see if this icon is within the group of icons to the right of the main icon, resized dynamically
        Call newSizeEachResizedIconToRight(Icon, iconCount, rightmostResizedIcon, showSmall)

        ' test to see if this icon is within the small icons to the right shown in small mode, do it just once, all the other icons will take that same size without recalculating
        If iconCount = rightmostResizedIcon + 1 Then Call newSizeEachSmallIconToRight(Icon, iconCount, rightmostResizedIcon, showSmall)
                
        ' display the icon in the dock using GDI+
        gDockRenderer.DrawIcon Icon, showSmall
        
        ' store the icon current position in the array
        Call newStoreCurrentIconPositions(Icon, iconCount)

        iconPosLeftPxls = Icon.X + Icon.Width
   
    Next ' iconCount

    ' Displays a copy of the icon that is being dragged at the cursor position when a drag from the dock is underway.
    If dragFromDockOperating = True Then
        updateDisplayFromIconClass dragImageToDisplayKey, (apiMouse.X - iconSizeLargePxls / 2), (apiMouse.Y - iconSizeLargePxls / 2), (iconSizeLargePxls * 0.75), (iconSizeLargePxls * 0.75), 5, selectedIconIndex
    End If
    
            
'    If IsUserAnAdmin() = 1 Then
'        DrawTheText "Administrator Mode ", dockDrawingYPositionPxls, leftMostIconXPositionPxls - 100, 300, rDFontName, Val(Abs(rDFontSize))
'    End If
        
    ' Tell the renderer that the frame is complete.
    gDockRenderer.EndFrame

    On Error GoTo 0
    Exit Sub

updateDisplayFromIconCollection_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure updateDisplayFromIconCollection of Module modDisplay"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : determineDynamicIconRangeToAnimate
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub determineDynamicIconRangeToAnimate(ByRef leftmostResizedIcon As Integer, ByRef rightmostResizedIcon As Integer)
    
   On Error GoTo determineDynamicIconRangeToAnimate_Error

    rDZoomWidth = 2 'override until the animation takes this into account
    If CBool(rDZoomWidth And 1) = False Then
        rDZoomWidth = rDZoomWidth + 1  ' must be 3,5,7,9 so convert to an odd number
    End If
     
    ' what is the group size? extract the index of the group and calculate the leftmost member
    leftmostResizedIcon = IconIndex - (rDZoomWidth - 1) / 2 '
    rightmostResizedIcon = IconIndex + (rDZoomWidth - 1) / 2

   On Error GoTo 0
   Exit Sub

determineDynamicIconRangeToAnimate_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure determineDynamicIconRangeToAnimate of Form dock"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : sizeEachSmallIconToLeft
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub sizeEachSmallIconToLeft(ByVal useloop As Integer, ByVal leftmostAnimatedIcon As Integer, ByRef showSmall As Boolean)
   On Error GoTo sizeEachSmallIconToLeft_Error

        If useloop < leftmostAnimatedIcon Then  'small icons to the left shown in small mode
            iconHeightPxls = iconSizeSmallPxls
            iconWidthPxls = iconSizeSmallPxls
            
            If dockPosition = vbBottom Then
                
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + yAxisModifier
                    ' iconCurrentBottomPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls)) + yAxisModifier ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - yAxisModifier
                    ' iconCurrentBottomPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls)) - yAxisModifier ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
                Else
                    ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopYPxls now that autoSlideMode is now undefined at startup
                    iconCurrentTopYPxls = dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
                    ' iconCurrentBottomPxls = dockDrawingYPositionPxls + iconSizeLargePxls ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
                End If
            End If
            
            If dockPosition = vbtop Then
                
                ' NOTE: everything is inverted...
                
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier '.nn added the slidein/out
                    ' iconCurrentBottomPxls = ((dockDrawingYPositionPxls)) + yAxisModifier  ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
                    ' iconCurrentBottomPxls = ((dockDrawingYPositionPxls)) + yAxisModifier  ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
                Else
                    iconCurrentTopYPxls = dockDrawingYPositionPxls '.48 DAEB 01/04/2021 frmMain.frm  removed the vertical adjustment already applied to iconCurrentTopYPxls
                End If
            End If

            'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
            showSmall = True
            expandedDockWidth = expandedDockWidth + iconWidthPxls
        End If

   On Error GoTo 0
   Exit Sub

sizeEachSmallIconToLeft_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeEachSmallIconToLeft of Form dock"
End Sub



'---------------------------------------------------------------------------------------
' Procedure : newSizeEachSmallIconToLeft
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub newSizeEachSmallIconToLeft(ByVal Icon As cwMainIcon, ByVal iconCount As Integer, ByVal leftmostAnimatedIcon As Integer, ByRef showSmall As Boolean)
   On Error GoTo newSizeEachSmallIconToLeft_Error

        If iconCount < leftmostAnimatedIcon Then  'small icons to the left shown in small mode
            iconHeightPxls = iconSizeSmallPxls
            iconWidthPxls = iconSizeSmallPxls
            
            Icon.Height = iconSizeSmallPxls
            Icon.Width = iconSizeSmallPxls
            
            If dockPosition = vbBottom Then
                
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + yAxisModifier
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + yAxisModifier
                    
                    ' iconCurrentBottomPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls)) + yAxisModifier ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - yAxisModifier
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - yAxisModifier
                    
                    ' iconCurrentBottomPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls)) - yAxisModifier ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
                Else
                    ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopYPxls now that autoSlideMode is now undefined at startup
                    iconCurrentTopYPxls = dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
                    Icon.Y = dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
                    
                    ' iconCurrentBottomPxls = dockDrawingYPositionPxls + iconSizeLargePxls ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
                End If
            End If
            
            If dockPosition = vbtop Then
                
                ' NOTE: everything is inverted...
                
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier '.nn added the slidein/out
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier '.nn added the slidein/out
                    ' iconCurrentBottomPxls = ((dockDrawingYPositionPxls)) + yAxisModifier  ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
                    ' iconCurrentBottomPxls = ((dockDrawingYPositionPxls)) + yAxisModifier  ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
                Else
                    iconCurrentTopYPxls = dockDrawingYPositionPxls '.48 DAEB 01/04/2021 frmMain.frm  removed the vertical adjustment already applied to iconCurrentTopYPxls
                    Icon.Y = dockDrawingYPositionPxls '.48 DAEB 01/04/2021 frmMain.frm  removed the vertical adjustment already applied to iconCurrentTopYPxls
                End If
            End If

            'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
            showSmall = True
            expandedDockWidth = expandedDockWidth + iconWidthPxls
        End If

   On Error GoTo 0
   Exit Sub

newSizeEachSmallIconToLeft_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure newSizeEachSmallIconToLeft of Form dock"
End Sub




'---------------------------------------------------------------------------------------
' Procedure : sizeFullSizeIcon, see newSizeFullSizeIcon the new replacement
' Author    : beededea
' Date      : 19/07/2025
' Purpose   : the main fullsize icon
'---------------------------------------------------------------------------------------
'
Public Sub sizeFullSizeIcon(ByVal useloop As Integer, ByRef showSmall As Boolean)
                     
   On Error GoTo sizeFullSizeIcon_Error

        If useloop = IconIndex Then

            iconHeightPxls = iconSizeLargePxls
            iconWidthPxls = iconSizeLargePxls
            
            If dockPosition = vbBottom Then
                
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = dockDrawingYPositionPxls + yAxisModifier
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = dockDrawingYPositionPxls - yAxisModifier
                Else
                    ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopYPxls now that autoSlideMode is now undefined at startup
                    iconCurrentTopYPxls = dockDrawingYPositionPxls
                End If
                
                If selectedIconIndex = IconIndex Then
                    iconCurrentTopYPxls = iconCurrentTopYPxls - bounceHeight
                End If
            End If
            
            If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopYPxls
                
                ' the slidein/out
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
                Else
                    iconCurrentTopYPxls = dockDrawingYPositionPxls
                End If
                
                If selectedIconIndex = IconIndex Then iconCurrentTopYPxls = dockDrawingYPositionPxls + bounceHeight
            End If

            'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - iconSizeLargePxls
'            If useloop = 0 Then
                showSmall = False
'            Else
'                showsmall = False
'            End If
            
            ' pass the values to the icon properties
            'sIcon.IconIndex = useloop
'            sIcon.Height = iconSizeLargePxls
'            sIcon.Width = iconSizeLargePxls
'            sIcon.Y = iconCurrentTopYPxls

            expandedDockWidth = expandedDockWidth + (iconWidthPxls)
    End If

   On Error GoTo 0
   Exit Sub

sizeFullSizeIcon_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeFullSizeIcon of Form dock"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : newSizeFullSizeIcon
' Author    : beededea
' Date      : 19/07/2025
' Purpose   : the main fullsize icon - it adjusts dynamically, the icon's Y position from the top of the screen
'             effectively the size in the Y axis.
'---------------------------------------------------------------------------------------
'
Public Sub newSizeFullSizeIcon(ByVal Icon As cwMainIcon, ByVal useloop As Integer, ByRef showSmall As Boolean)
                     
   On Error GoTo newSizeFullSizeIcon_Error

        If useloop = IconIndex Then

            iconHeightPxls = iconSizeLargePxls
            iconWidthPxls = iconSizeLargePxls
            
            If dockPosition = vbBottom Then
                
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = dockDrawingYPositionPxls + yAxisModifier ' to be removed
                    Icon.Y = dockDrawingYPositionPxls + yAxisModifier
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = dockDrawingYPositionPxls - yAxisModifier  ' to be removed
                    Icon.Y = dockDrawingYPositionPxls - yAxisModifier
                Else
                    ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopYPxls now that autoSlideMode is now undefined at startup
                    iconCurrentTopYPxls = dockDrawingYPositionPxls ' to be removed
                    Icon.Y = dockDrawingYPositionPxls
                End If
                
                If selectedIconIndex = IconIndex Then
                    iconCurrentTopYPxls = iconCurrentTopYPxls - bounceHeight ' to be removed
                    Icon.Y = iconCurrentTopYPxls - bounceHeight
                End If
            End If
            
            If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopYPxls
                
                ' the slidein/out
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier ' to be removed
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier ' to be removed
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
                Else
                    iconCurrentTopYPxls = dockDrawingYPositionPxls ' to be removed
                    Icon.Y = dockDrawingYPositionPxls
                End If
                
                If selectedIconIndex = IconIndex Then
                    iconCurrentTopYPxls = dockDrawingYPositionPxls + bounceHeight ' to be removed
                    Icon.Y = dockDrawingYPositionPxls + bounceHeight
                End If
            End If

            'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - iconSizeLargePxls
            
            showSmall = False

            expandedDockWidth = expandedDockWidth + (iconWidthPxls)
    End If

   On Error GoTo 0
   Exit Sub

newSizeFullSizeIcon_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure newSizeFullSizeIcon of Form dock"
End Sub



'---------------------------------------------------------------------------------------
' Procedure : sizeEachResizedIconToLeft
' Author    : beededea
' Date      : 23/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub sizeEachResizedIconToLeft(ByVal useloop As Integer, ByVal leftmostResizedIcon As Integer, ByRef showSmall As Boolean)

    Dim useloop2 As Integer: useloop2 = 0
'    Dim resizeProportion As Double: resizeProportion = 0

    Dim a As Long
    On Error GoTo sizeEachResizedIconToLeft_Error

    If iconHeightPxls > 18 Then
        a = iconHeightPxls
    End If

    ' the group of icons to the left of the main icon, resized dynamically
    If useloop < IconIndex And useloop >= leftmostResizedIcon Then
       For useloop2 = leftmostResizedIcon To (IconIndex - 1)

            iconHeightPxls = iconSizeLargePxls - (dynamicSizeModifierPxls) '* resizeProportion) 'dynamicSizeModifierPxls is the difference from the midpoint of the current icon in the x axis
              
            If dockPosition = vbBottom Then
               If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                   iconCurrentTopYPxls = (dockDrawingYPositionPxls + dynamicSizeModifierPxls) + yAxisModifier '.nn
               ElseIf autoSlideMode = "slidein" Then
                   iconCurrentTopYPxls = (dockDrawingYPositionPxls + dynamicSizeModifierPxls) - yAxisModifier '.nn
               Else
                   iconCurrentTopYPxls = (dockDrawingYPositionPxls + dynamicSizeModifierPxls) '.nn
               End If
            End If
             
            If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopYPxls
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
                Else
                    iconCurrentTopYPxls = dockDrawingYPositionPxls
                End If
            End If
            
            'debug location no.2
            'DrawTheText "Debug Watch 2 ", dockDrawingYPositionPxls, 50, 300, rDFontName, Val(Abs(rDFontSize))
'            If IsUserAnAdmin() = 1 Then
'                DrawTheText "Administrator Mode ", dockDrawingYPositionPxls, leftMostIconXPositionPxls - 100, 300, rDFontName, Val(Abs(rDFontSize))
'            End If
            
            If iconHeightPxls < iconSizeSmallPxls Then
                iconHeightPxls = iconSizeSmallPxls
                iconCurrentTopYPxls = dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
            End If
            iconWidthPxls = iconHeightPxls
            
             'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - (iconSizeLargePxls - dynamicSizeModifierPxls)
            
             expandedDockWidth = expandedDockWidth + iconWidthPxls
             showSmall = False

        Next useloop2
    End If

   On Error GoTo 0
   Exit Sub

sizeEachResizedIconToLeft_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeEachResizedIconToLeft of Form dock"
End Sub




'---------------------------------------------------------------------------------------
' Procedure : newSizeEachResizedIconToLeft
' Author    : beededea
' Date      : 23/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub newSizeEachResizedIconToLeft(ByVal Icon As cwMainIcon, ByVal useloop As Integer, ByVal leftmostResizedIcon As Integer, ByRef showSmall As Boolean)

    Dim useloop2 As Integer: useloop2 = 0

'    Dim a As Long
    On Error GoTo newSizeEachResizedIconToLeft_Error

'    If iconHeightPxls > 18 Then
'        a = iconHeightPxls
'    End If

    ' the group of icons to the left of the main icon, resized dynamically
    If useloop < IconIndex And useloop >= leftmostResizedIcon Then
       For useloop2 = leftmostResizedIcon To (IconIndex - 1)

            iconHeightPxls = iconSizeLargePxls - (dynamicSizeModifierPxls) '* resizeProportion) 'dynamicSizeModifierPxls is the difference from the midpoint of the current icon in the x axis
            Icon.Height = iconSizeLargePxls - (dynamicSizeModifierPxls)
            
            If dockPosition = vbBottom Then
               If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                   iconCurrentTopYPxls = (dockDrawingYPositionPxls + dynamicSizeModifierPxls) + yAxisModifier ' to be removed
                   Icon.Y = (dockDrawingYPositionPxls + dynamicSizeModifierPxls) + yAxisModifier '.nn
               ElseIf autoSlideMode = "slidein" Then
                   iconCurrentTopYPxls = (dockDrawingYPositionPxls + dynamicSizeModifierPxls) - yAxisModifier ' to be removed
                   Icon.Y = (dockDrawingYPositionPxls + dynamicSizeModifierPxls) - yAxisModifier '.nn
               Else
                   iconCurrentTopYPxls = (dockDrawingYPositionPxls + dynamicSizeModifierPxls) ' to be removed
                   Icon.Y = (dockDrawingYPositionPxls + dynamicSizeModifierPxls) '.nn
               End If
            End If
             
            If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopYPxls
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
                Else
                    iconCurrentTopYPxls = dockDrawingYPositionPxls
                    Icon.Y = dockDrawingYPositionPxls
                End If
            End If
            
            'debug location no.2
            'DrawTheText "Debug Watch 2 ", dockDrawingYPositionPxls, 50, 300, rDFontName, Val(Abs(rDFontSize))
'            If IsUserAnAdmin() = 1 Then
'                DrawTheText "Administrator Mode ", dockDrawingYPositionPxls, leftMostIconXPositionPxls - 100, 300, rDFontName, Val(Abs(rDFontSize))
'            End If
            
            If iconHeightPxls < iconSizeSmallPxls Then
                iconHeightPxls = iconSizeSmallPxls
                Icon.Height = iconSizeSmallPxls
                
                iconCurrentTopYPxls = dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
                Icon.Y = dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
            End If
            
            iconWidthPxls = iconHeightPxls
            Icon.Width = Icon.Height
            
             'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - (iconSizeLargePxls - dynamicSizeModifierPxls)
            
             expandedDockWidth = expandedDockWidth + iconWidthPxls
             showSmall = False

        Next useloop2
    End If

   On Error GoTo 0
   Exit Sub

newSizeEachResizedIconToLeft_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure newSizeEachResizedIconToLeft of Form dock"
End Sub




'---------------------------------------------------------------------------------------
' Procedure : newSizeEachResizedIconToRight
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub newSizeEachResizedIconToRight(ByVal Icon As cwMainIcon, ByVal useloop As Integer, ByVal rightmostResizedIcon As Integer, ByRef showSmall As Boolean)
   On Error GoTo newSizeEachResizedIconToRight_Error

    If useloop > IconIndex And useloop <= rightmostResizedIcon Then

        iconHeightPxls = iconSizeSmallPxls + dynamicSizeModifierPxls
        iconWidthPxls = iconSizeSmallPxls + dynamicSizeModifierPxls
    
        Icon.Height = iconSizeSmallPxls + dynamicSizeModifierPxls
        Icon.Width = Icon.Height
    
        If dockPosition = vbBottom Then
            
            If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                iconCurrentTopYPxls = (dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls)) + yAxisModifier
                Icon.Y = (dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls)) + yAxisModifier
            ElseIf autoSlideMode = "slidein" Then
                iconCurrentTopYPxls = (dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls)) - yAxisModifier
                Icon.Y = (dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls)) - yAxisModifier
            Else
                ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopYPxls now that autoSlideMode is now undefined at startup
                iconCurrentTopYPxls = (dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls))
                Icon.Y = (dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls))
            End If
            'If selectedIconIndex = iconIndex + 1 Then iconCurrentTopYPxls = iconCurrentTopYPxls - bounceHeight
        End If
        
        If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopYPxls
            
            '.nn added the slidein/out
            If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier
                Icon.Y = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier
            ElseIf autoSlideMode = "slidein" Then
                iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
                Icon.Y = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
            Else
                iconCurrentTopYPxls = dockDrawingYPositionPxls
                Icon.Y = dockDrawingYPositionPxls
            End If
        End If
        
        
        'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls)
        expandedDockWidth = expandedDockWidth + iconWidthPxls
        showSmall = False
    End If

   On Error GoTo 0
   Exit Sub

newSizeEachResizedIconToRight_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure newSizeEachResizedIconToRight of Form dock"
End Sub



'---------------------------------------------------------------------------------------
' Procedure : sizeEachResizedIconToRight
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub sizeEachResizedIconToRight(ByVal useloop As Integer, ByVal rightmostResizedIcon As Integer, ByRef showSmall As Boolean)
   On Error GoTo sizeEachResizedIconToRight_Error

    If useloop > IconIndex And useloop <= rightmostResizedIcon Then

    
        iconHeightPxls = iconSizeSmallPxls + dynamicSizeModifierPxls
        iconWidthPxls = iconSizeSmallPxls + dynamicSizeModifierPxls
    
        If dockPosition = vbBottom Then
            
            If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                iconCurrentTopYPxls = (dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls)) + yAxisModifier
            ElseIf autoSlideMode = "slidein" Then
                iconCurrentTopYPxls = (dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls)) - yAxisModifier
            Else
                ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopYPxls now that autoSlideMode is now undefined at startup
                iconCurrentTopYPxls = (dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls))
            End If
            'If selectedIconIndex = iconIndex + 1 Then iconCurrentTopYPxls = iconCurrentTopYPxls - bounceHeight
        End If
        
        If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopYPxls
            
            '.nn added the slidein/out
            If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier
            ElseIf autoSlideMode = "slidein" Then
                iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
            Else
                iconCurrentTopYPxls = dockDrawingYPositionPxls
            End If
        End If
        
        
        'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls)
        expandedDockWidth = expandedDockWidth + iconWidthPxls
        showSmall = False
    End If

   On Error GoTo 0
   Exit Sub

sizeEachResizedIconToRight_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeEachResizedIconToRight of Form dock"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : sizeEachSmallIconToRight
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub sizeEachSmallIconToRight(ByVal useloop As Integer, ByVal rightmostResizedIcon As Integer, ByRef showSmall As Boolean)
            
   On Error GoTo sizeEachSmallIconToRight_Error

        If useloop > rightmostResizedIcon Then 'small icons to the right

            iconHeightPxls = iconSizeSmallPxls
            iconWidthPxls = iconSizeSmallPxls

            If dockPosition = vbBottom Then
                
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + yAxisModifier
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - yAxisModifier
                Else
                    ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopYPxls now that autoSlideMode is now undefined at startup
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls))
                End If
            End If
            
            If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopYPxls
                
                '.nn added the slidein/out
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
                Else
                    iconCurrentTopYPxls = dockDrawingYPositionPxls
                End If
            End If

            'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
            expandedDockWidth = expandedDockWidth + iconWidthPxls
            showSmall = True
        End If

   On Error GoTo 0
   Exit Sub

sizeEachSmallIconToRight_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeEachSmallIconToRight of Form dock"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : newSizeEachSmallIconToRight
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub newSizeEachSmallIconToRight(ByVal Icon As cwMainIcon, ByVal iconCount As Integer, ByVal rightmostResizedIcon As Integer, ByRef showSmall As Boolean)
            
   On Error GoTo newSizeEachSmallIconToRight_Error

        If iconCount > rightmostResizedIcon Then 'small icons to the right

            iconHeightPxls = iconSizeSmallPxls
            iconWidthPxls = iconSizeSmallPxls

            Icon.Height = iconSizeSmallPxls
            Icon.Width = iconSizeSmallPxls

            If dockPosition = vbBottom Then
                
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + yAxisModifier
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + yAxisModifier
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - yAxisModifier
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - yAxisModifier
                Else
                    ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopYPxls now that autoSlideMode is now undefined at startup
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls))
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls))
                End If
            End If
            
            If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopYPxls
                
                '.nn added the slidein/out
                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then yAxisModifier = 0
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - yAxisModifier
                ElseIf autoSlideMode = "slidein" Then
                    iconCurrentTopYPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
                    Icon.Y = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + yAxisModifier
                Else
                    iconCurrentTopYPxls = dockDrawingYPositionPxls
                    Icon.Y = dockDrawingYPositionPxls
                End If
            End If

            'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
            expandedDockWidth = expandedDockWidth + iconWidthPxls
            showSmall = True
        End If

   On Error GoTo 0
   Exit Sub

newSizeEachSmallIconToRight_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure newSizeEachSmallIconToRight of Form dock"
End Sub






'
'---------------------------------------------------------------------------------------
' Procedure : updateDisplayUsingSmallIcon
' Author    : beededea
' Date      : 27/07/2025
' Purpose   : old code
'---------------------------------------------------------------------------------------
'
Public Sub updateDisplayUsingSmallIcon(ByVal useloop As Integer)
    Dim thiskey As String: thiskey = ""
    Dim thisDisabled As String: thisDisabled = ""
    
    On Error GoTo updateDisplayUsingSmallIcon_Error
        
    ' next line is a temporary bug fix to issue where the scripting dictionary allows for a useloop value of 0 resulting in a malformed key but Cristian Buse'
    ' dictionary replacement does not allow it as it based upon arrays. I don't want to alter the calling code  as that had unforessen effects
    ' so, for the moment a workaround.
    
    If useloop = 0 Then Exit Sub
    
    ' check the recently disabled flag and display the transparent version instead
    If sDockIcons(useloop).Disabled = 1 Then
        updateDisplayFromIconClass thiskey, (iconPosLeftPxls), (iconCurrentTopYPxls), (iconWidthPxls), (iconHeightPxls), 0, useloop
    Else
        updateDisplayFromIconClass thiskey, (iconPosLeftPxls), (iconCurrentTopYPxls), (iconWidthPxls), (iconHeightPxls), 2, useloop
    End If
    
    'show cogs above running processes
    If rDShowRunning = "1" Then
        If (sDockIcons(useloop).ProcessRunning = "True" Or sDockIcons(useloop).ExplorerRunning = "True") Then
            thiskey = "tinycircleResizedImg128"
            If dockPosition = vbBottom Then updateDisplayFromIconClass thiskey, (iconPosLeftPxls + (iconSizeSmallPxls / 2) - 3), (iconCurrentTopYPxls - (iconSizeSmallPxls / 5)), (iconSizeSmallPxls), (iconSizeSmallPxls), 4  '.69 DAEB 06/05/2021 frmMain.frm Draw the small cog in the right place for the vbtop position
            If dockPosition = vbtop Then updateDisplayFromIconClass thiskey, (iconPosLeftPxls + (iconSizeSmallPxls / 2) - 3), (iconCurrentTopYPxls - (iconSizeSmallPxls / 5)), (iconSizeSmallPxls), (iconSizeSmallPxls), 4
         End If
    End If
    ' target command validity test flag places a red X on the icon
    If sDockIcons(useloop).TargetExists = "1" Then
        thiskey = "redxResizedImg64"
        If dockPosition = vbBottom Then updateDisplayFromIconClass thiskey, (iconPosLeftPxls + (iconSizeSmallPxls / 2) - 3), (iconCurrentTopYPxls - (iconSizeSmallPxls / 5)), (iconSizeSmallPxls / 2), (iconSizeSmallPxls / 2), 4  '.69 DAEB 06/05/2021 frmMain.frm Draw the small cog in the right place for the vbtop position
        If dockPosition = vbtop Then updateDisplayFromIconClass thiskey, (iconPosLeftPxls + (iconSizeSmallPxls / 2) - 3), (iconCurrentTopYPxls + (iconSizeSmallPxls / 5)), (iconSizeSmallPxls / 2), (iconSizeSmallPxls / 2), 4
    End If

   On Error GoTo 0
   Exit Sub

updateDisplayUsingSmallIcon_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure updateDisplayUsingSmallIcon of Form dock"
End Sub



'
'---------------------------------------------------------------------------------------
' Procedure : newUpdateDisplayUsingSmallIcon
' Author    : beededea
' Date      : 27/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub newUpdateDisplayUsingSmallIcon(ByVal Icon As cwMainIcon)
    Dim thiskey As String
    Dim ancillaryIconX As Long
    Dim ancillaryIconY As Long
    Dim ancillaryIconWidth As Long
    Dim ancillaryIconHeight As Long
    
    On Error GoTo newUpdateDisplayUsingSmallIcon_Error

    ' check the recently disabled flag and display the transparent version instead
    If Icon.Disabled = 1 Then
        newUpdateDisplayFromIconClass Icon, thiskey, 0
    Else
        newUpdateDisplayFromIconClass Icon, thiskey, 2
    End If
    
    'show cogs above running processes
    If rDShowRunning = "1" Then
        If (Icon.ProcessRunning = "True" Or Icon.ExplorerRunning = "True") Then
            thiskey = "tinycircleResizedImg128"
            If dockPosition = vbBottom Then
                ancillaryIconX = (Icon.X + (Icon.Width / 2) - 3)
                ancillaryIconY = (Icon.Height - (Icon.Height / 5))
                ancillaryIconWidth = Icon.Width
                ancillaryIconHeight = Icon.Height
            End If
            If dockPosition = vbtop Then
                ancillaryIconX = (Icon.X + (Icon.Width / 2) - 3)
                ancillaryIconY = (Icon.Height - (Icon.Height / 5))
                ancillaryIconWidth = Icon.Width
                ancillaryIconHeight = Icon.Height
            End If
            newUpdateDisplayFromAncilliaryCollection thiskey, ancillaryIconX, ancillaryIconY, ancillaryIconWidth, ancillaryIconHeight
         End If
    End If
    ' target command validity test flag places a red X on the icon
    If Icon.TargetExists = "1" Then
        thiskey = "redxResizedImg64"
        If dockPosition = vbBottom Then
            ancillaryIconX = (Icon.X + (Icon.Width / 2) - 3)
            ancillaryIconY = (Icon.Height - (Icon.Height / 5))
            ancillaryIconWidth = (Icon.Width / 2)
            ancillaryIconHeight = (Icon.Height / 2)
            '.69 DAEB 06/05/2021 frmMain.frm Draw the small cog in the right place for the vbtop position
        End If
        If dockPosition = vbtop Then
            ancillaryIconX = (Icon.X + (Icon.Width / 2) - 3)
            ancillaryIconY = (Icon.Height + (Icon.Height / 5))
            ancillaryIconWidth = (Icon.Width / 2)
            ancillaryIconHeight = (Icon.Height / 2)
        End If
        newUpdateDisplayFromAncilliaryCollection thiskey, ancillaryIconX, ancillaryIconY, ancillaryIconWidth, ancillaryIconHeight
    End If

   On Error GoTo 0
   Exit Sub

newUpdateDisplayUsingSmallIcon_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure newUpdateDisplayUsingSmallIcon of Form dock"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : newUpdateDisplayUsingLargeIcon
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub newUpdateDisplayUsingLargeIcon(ByVal Icon As cwMainIcon, ByVal displayUnderlyingBlank As Boolean, Optional ByVal useloop As Integer)
    Dim thiskey As String
    Dim ancillaryIconX As Long
    Dim ancillaryIconY As Long
    Dim ancillaryIconWidth As Long
    Dim ancillaryIconHeight As Long
    
    On Error GoTo newUpdateDisplayUsingLargeIcon_Error

'    If thisIconXOffset <> 0 Then
'        Icon.x = iconPosLeftPxls - (thisIconXOffset / 5)
'        'Icon.X = iconPosLeftPxls
'    End If
'    If Icon.X = 0 Then
'        Icon.X = Int(iconPosLeftPxls) ' default positioning code used for updates below
'        Icon.Y = Int(iconCurrentTopYPxls)
'        Icon.Width = Int(iconWidthPxls)
'        Icon.Height = Int(iconHeightPxls)
'    End If
    
    ancillaryIconX = Icon.X
    ancillaryIconY = Icon.Y
    ancillaryIconWidth = Icon.Width
    ancillaryIconHeight = ancillaryIconWidth 'square
    
    newUpdateDisplayFromAncilliaryCollection "blankresizedImg128", ancillaryIconX, ancillaryIconY, ancillaryIconWidth, ancillaryIconHeight

    ' Added a faded red background when dragged .56 DAEB 19/04/2021 frmMain.frm Added a faded red background to the current image when the drag and drop is in operation.
    If dragToDockOperating = True And useloop = IconIndex Then
        newUpdateDisplayFromAncilliaryCollection "redresizedImg256", ancillaryIconX, ancillaryIconY, ancillaryIconWidth, ancillaryIconHeight
    End If
    
    '
    If selectedIconIndex = useloop And blankClickEvent = True Then
        'newUpdateDisplayFromIconClass Icon, "busycogResizedImg128", 4
        newUpdateDisplayFromAncilliaryCollection "busycogResizedImg128", ancillaryIconX, ancillaryIconY, ancillaryIconWidth, ancillaryIconHeight
    Else
        ' show the icon image itself or a brief glimpse of the low res smaller version on a click event
        If Icon.Disabled = 1 Then ' check the recently disabled flag and display the transparent version instead
            newUpdateDisplayFromIconClass Icon, thiskey, 1
        Else
            newUpdateDisplayFromIconClass Icon, thiskey, 3 ' 3 = show the main opaque icon, large
        End If
    End If
                         
    ' a small rotating hourglass for 'running' actions ' .63 DAEB 29/04/2021 frmMain.frm load a small rotating hourglass image into the collection, used to signify running actions
    If dragToDockOperating = True And useloop = IconIndex Then
        If hourglassimage = vbNullString Then hourglassimage = "hourglass1resizedImg128" ' initial image to start with, others set publically elsewhere in a timer
        newUpdateDisplayFromAncilliaryCollection hourglassimage, ancillaryIconX, ancillaryIconY, ancillaryIconWidth, ancillaryIconHeight
    End If
    
    ' add the small white cog to indicate a running process
    If rDShowRunning = "1" Then
        If (Icon.ProcessRunning = "True" Or Icon.ExplorerRunning = "True") Then
            If dockPosition = vbBottom Then
                ancillaryIconX = (Icon.X + (iconSizeLargePxls / 2) - 3)
                ancillaryIconY = (Icon.Y - (iconSizeLargePxls / 5))
                ancillaryIconWidth = Icon.Width
                ancillaryIconHeight = ancillaryIconWidth
                
                newUpdateDisplayFromAncilliaryCollection "tinycircleResizedImg128", ancillaryIconX, ancillaryIconY, ancillaryIconWidth, ancillaryIconHeight
                
            End If
            
            If dockPosition = vbtop Then
                ancillaryIconX = (Icon.X + (iconSizeLargePxls / 2) - 3)
                ancillaryIconY = (Icon.Y + (iconSizeLargePxls / 2))
                ancillaryIconWidth = Icon.Width
                ancillaryIconHeight = ancillaryIconWidth
                
                newUpdateDisplayFromAncilliaryCollection "tinycircleResizedImg128", ancillaryIconX, ancillaryIconY, ancillaryIconWidth, ancillaryIconHeight
               
            End If
        End If
    End If
    
    ' add a red X for invalid command ' .87 DAEB 08/12/2022 frmMain.frm Target command validity flag places a red X on the icon
    If Icon.TargetExists = "1" Then ' redxResizedImg64
            If dockPosition = vbBottom Then
                
                ancillaryIconX = (Icon.X + (iconSizeLargePxls / 2) - 3)
                ancillaryIconY = (Icon.Y - (iconSizeLargePxls / 5))
                ancillaryIconWidth = (iconWidthPxls / 2)
                ancillaryIconHeight = (iconHeightPxls / 2)
                
                newUpdateDisplayFromAncilliaryCollection "redxResizedImg64", ancillaryIconX, ancillaryIconY, ancillaryIconWidth, ancillaryIconHeight
                                
            End If
            If dockPosition = vbtop Then
                ancillaryIconX = (Icon.X + (iconSizeLargePxls / 2) - 3)
                ancillaryIconY = (Icon.Y + (iconSizeLargePxls / 5))
                ancillaryIconWidth = (iconWidthPxls / 2)
                ancillaryIconHeight = (iconHeightPxls / 2)
                
                newUpdateDisplayFromAncilliaryCollection "redxResizedImg64", ancillaryIconX, ancillaryIconY, ancillaryIconWidth, ancillaryIconHeight
            
            End If
    End If

   On Error GoTo 0
   Exit Sub

newUpdateDisplayUsingLargeIcon_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure newUpdateDisplayUsingLargeIcon of Form dock"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : updateDisplayUsingLargeIcon
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub updateDisplayUsingLargeIcon(ByVal displayUnderlyingBlank As Boolean, ByVal useloop As Integer, Optional ByVal thisIconXOffset As Integer)
    Dim thiskey As String: thiskey = ""
    ' Dim stringKeyValue As String
    
   On Error GoTo updateDisplayUsingLargeIcon_Error
   
   If useloop = 0 Then Exit Sub
   
    ' stringKeyValue =  CStr(useloop)

    If thisIconXOffset <> 0 Then
        'sDockIcons(useloop).X = sDockIcons(useloop).X - (thisIconXOffset / 5) ' new positioning code
        'sDockIcons(useloop).X = iconPosLeftPxls - (thisIconXOffset / 5) ' interim
        ' old
        iconPosLeftPxls = iconPosLeftPxls - (thisIconXOffset / 5)
    
    End If
    
    '   check the recently disabled flag and display the transparent version instead
'    If sDockIcons(useloop).Disabled = 1 Then
'        thiskey = dictionaryLocationArray(useloop) & "TransparentImg" & LTrim$(Str$(iconSizeLargePxls))
'    Else
'        thiskey = dictionaryLocationArray(useloop) & "ResizedImg" & LTrim$(Str$(iconSizeLargePxls))
'    End If
        
    ' add a 1% opaque background to the expanded image to catch click-throughs, blankresizedImg128 is the key name
    'If displayUnderlyingBlank = True Then
    
    updateDisplayFromIconClass "blankresizedImg128", (iconPosLeftPxls), (iconCurrentTopYPxls), (iconWidthPxls), (iconWidthPxls), 4

    ' Added a faded red background when dragged .56 DAEB 19/04/2021 frmMain.frm Added a faded red background to the current image when the drag and drop is in operation.
    If dragToDockOperating = True And useloop = IconIndex Then
        updateDisplayFromIconClass "redresizedImg256", (iconPosLeftPxls), (iconCurrentTopYPxls), (iconWidthPxls), (iconHeightPxls), 4
    End If
    
    ' show the icon image itself or a brief glimpse of the low res smaller version on a click event
    If selectedIconIndex = useloop And blankClickEvent = True Then
        updateDisplayFromIconClass "busycogResizedImg128", (iconPosLeftPxls), (iconCurrentTopYPxls), (iconWidthPxls), (iconHeightPxls), 4
    Else
        ' check the recently disabled flag and display the transparent version instead
        If sDockIcons(useloop).Disabled = 1 Then
            updateDisplayFromIconClass thiskey, (iconPosLeftPxls), (iconCurrentTopYPxls), (iconWidthPxls), (iconHeightPxls), 1, useloop
        Else
            updateDisplayFromIconClass thiskey, (iconPosLeftPxls), (iconCurrentTopYPxls), (iconWidthPxls), (iconHeightPxls), 3, useloop
        End If
    End If
                         
    ' a small rotating hourglass for 'running' actions ' .63 DAEB 29/04/2021 frmMain.frm load a small rotating hourglass image into the collection, used to signify running actions
    If dragToDockOperating = True And useloop = IconIndex Then
        If hourglassimage = vbNullString Then hourglassimage = "hourglass1resizedImg128"
        updateDisplayFromIconClass hourglassimage, (iconPosLeftPxls), (iconCurrentTopYPxls), (iconWidthPxls), (iconHeightPxls), 4
    End If
    
    ' add the small white cog to indicate a running process
    If rDShowRunning = "1" Then
        If (sDockIcons(useloop).ProcessRunning = "True" Or sDockIcons(useloop).ExplorerRunning = "True") Then
            If dockPosition = vbBottom Then updateDisplayFromIconClass "tinycircleResizedImg128", (iconPosLeftPxls + (iconSizeLargePxls / 2) - 3), (iconCurrentTopYPxls - (iconSizeLargePxls / 5)), (iconWidthPxls), (iconHeightPxls), 4  '.69 DAEB 06/05/2021 frmMain.frm Draw the small cog in the right place for the vbtop position
            If dockPosition = vbtop Then updateDisplayFromIconClass "tinycircleResizedImg128", (iconPosLeftPxls + (iconSizeLargePxls / 2) - 3), (iconCurrentTopYPxls + (iconSizeLargePxls / 2)), (iconWidthPxls), (iconHeightPxls), 4
        End If
    End If
    
    ' add a red X for invalid command ' .87 DAEB 08/12/2022 frmMain.frm Target command validity flag places a red X on the icon
    If sDockIcons(useloop).TargetExists = "1" Then ' redxResizedImg64
            If dockPosition = vbBottom Then updateDisplayFromIconClass "redxResizedImg64", (iconPosLeftPxls + (iconSizeLargePxls / 2) - 3), (iconCurrentTopYPxls - (iconSizeLargePxls / 5)), (iconWidthPxls / 2), (iconHeightPxls / 2), 4  '.69 DAEB 06/05/2021 frmMain.frm Draw the small cog in the right place for the vbtop position
            If dockPosition = vbtop Then updateDisplayFromIconClass "redxResizedImg64", (iconPosLeftPxls + (iconSizeLargePxls / 2) - 3), (iconCurrentTopYPxls + (iconSizeLargePxls / 5)), (iconWidthPxls / 2), (iconHeightPxls / 2), 4
    End If

   On Error GoTo 0
   Exit Sub

updateDisplayUsingLargeIcon_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure updateDisplayUsingLargeIcon of Form dock"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : drawTextAboveIcon
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub drawTextAboveIcon(ByVal useloop As Integer, Optional ByVal textWidth As Integer)
        
   ' Dim stringKeyValue As String
   
   On Error GoTo drawTextAboveIcon_Error

        If useloop = IconIndex Then ' this section is located here to ensure the text is above the icon image
            'now draw the icon text above the selected icon
            If rDHideLabels = "0" Then
                ' stringKeyValue =  CStr(IconIndex)
                If Not sDockIcons(useloop).Title = "Separator" Then
                    textWidth = iconSizeLargePxls
                    If dockPosition = vbtop Then
                        DrawTheText sDockIcons(useloop).Title, iconCurrentTopYPxls + iconSizeLargePxls, iconPosLeftPxls, textWidth, rDFontName, Val(Abs(rDFontSize))
                    ElseIf dockPosition = vbBottom Then
                        ' puts the text 10% +10 px above the icon
                        DrawTheText sDockIcons(useloop).Title, dockDrawingYPositionPxls - ((iconSizeLargePxls / 10) + 40), iconPosLeftPxls, textWidth, rDFontName, Val(Abs(rDFontSize))
                        'DrawTheText sTitleArray(iconIndex), (screenHorizontalEdge - ((iconSizeLargePxls / 10) + 40)) - iconSizeLargePxls, iconPosLeftPxls, textWidth, rDFontName, Val(Abs(rDFontSize))
                        'DrawTheText textToDisplay, (screenHorizontalEdge - ((iconSizeLargePxls / 10) + 40)) - iconSizeLargePxls, iconPosLeftPxls, textWidth, rDFontName, Val(Abs(rDFontSize))
                    End If
                End If
            End If
        End If

   On Error GoTo 0
   Exit Sub

drawTextAboveIcon_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure drawTextAboveIcon of Form dock"

End Sub

'---------------------------------------------------------------------------------------
' Procedure : newDrawTextAboveIcon
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub newDrawTextAboveIcon(ByVal Icon As cwMainIcon, ByVal useloop As Integer, Optional ByVal textWidth As Integer)
   
   On Error GoTo newDrawTextAboveIcon_Error

        If useloop = IconIndex Then ' this section is located here to ensure the text is above the icon image
            'now draw the icon text above the selected icon
            If rDHideLabels = "0" Then
                If Not Icon.Title = "Separator" Then
                    textWidth = Icon.Width
                    If dockPosition = vbtop Then
                        DrawTheText Icon.Title, Icon.Y + Icon.Width, Icon.X, textWidth, rDFontName, Val(Abs(rDFontSize))
                    ElseIf dockPosition = vbBottom Then
                        ' puts the text 10% +10 px above the icon
                        'DrawTheText Icon.Title, dockDrawingYPositionPxls - ((iconSizeLargePxls / 10) + 40), iconPosLeftPxls, textWidth, rDFontName, Val(Abs(rDFontSize))
                        DrawTheText Icon.Title, dockDrawingYPositionPxls - ((Icon.Width / 10) + 40), Icon.X, textWidth, rDFontName, Val(Abs(rDFontSize))
                    End If
                End If
            End If
        End If

   On Error GoTo 0
   Exit Sub

newDrawTextAboveIcon_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure newDrawTextAboveIcon of Form dock"

End Sub

'---------------------------------------------------------------------------------------
' Procedure : DrawTheText
' Author    : beededea
' Date      : 07/04/2020
' Purpose   : draws any text onto the device with the characteristics required
'---------------------------------------------------------------------------------------
'
Public Sub DrawTheText(ByVal strText As String, ByVal YTop As Single, ByVal XLeft As Single, ByVal textWidth As Integer, Optional ByVal strFont As String = "Tahoma", Optional ByVal bytFontSize As Byte, Optional ByVal bytBorderSize As Byte = 1)
    Dim borderRGBColour As Long: borderRGBColour = 0
    Dim borderARGBColour As Long: borderARGBColour = 0
    Dim borderOpacity As Integer: borderOpacity = 0
    Dim strFontRGBColour As String: strFontRGBColour = vbNullString
    Dim strBorderRGBColour As String: strBorderRGBColour = vbNullString
    Dim strShadowRGBColour As String: strShadowRGBColour = vbNullString
    Dim fontRGBColour As Long: fontRGBColour = 0
    Dim fontARGBColour As Long: fontARGBColour = 0
    Dim shadowRGBColour As Long: shadowRGBColour = 0
    Dim shadowARGBColour As Long: shadowARGBColour = 0
    Dim shadowOpacity As Integer: shadowOpacity = 0
    Dim fontOpacity As Integer: fontOpacity = 0
    Dim rctTextBottom As Integer: rctTextBottom = 0
    
    On Error GoTo DrawTheText_Error
    
    rctTextBottom = 64
        
    Call GdipCreateFromHDC(dcMemory, lngFont)
    Call GdipCreateFontFamilyFromName(StrConv(strFont, vbUnicode), 0, lngFontFamily)
    
    ' if the font has bold then we can handle that here
    Call GdipCreateFont(lngFontFamily, bytFontSize, FontStyleRegular, UnitPoint, lngCurrentFont)
    
    Call GdipCreateStringFormat(0, 0, lngFormat)
    Call GdipSetStringFormatAlign(lngFormat, StringAlignmentCenter)
    Call GdipSetStringFormatLineAlign(lngFormat, StringAlignmentNear)
    
     
    'do the shadow first
    ' convert decimal colour to ARGB (opacity then RGB)
    shadowRGBColour = rDFontShadowColor
    shadowOpacity = 255 * Val(rDFontShadowOpacity) / 100
    shadowARGBColour = Color_RGBtoARGB(shadowRGBColour, shadowOpacity) 'shadowOpacity)

    Call GdipCreateSolidFill(shadowARGBColour, lngBrush)
    rctText.Left = XLeft + 3
    rctText.Top = YTop + 3
    rctText.Right = textWidth ' Me.ScaleWidth
    rctText.Bottom = rctTextBottom
    Call GdipDrawString(lngFont, StrConv(strText, vbUnicode), Len(strText), lngCurrentFont, rctText, lngFormat, lngBrush) ' Cairo.DrawText


    ' Draw the border around the text

    ' set the colour for all the borders
    ' convert decimal colour to ARGB (opacity then RGB)
    borderRGBColour = rDFontOutlineColor ' an RGB long required by GDI conversion tools
    borderOpacity = 255 * Val(rDFontOutlineOpacity) / 100
    borderARGBColour = Color_RGBtoARGB(borderRGBColour, borderOpacity) ' borderOpacity)

    Call GdipCreateSolidFill(borderARGBColour, lngBrush)  ' This API requires ARGB format

    ' border to the left
    rctText.Left = XLeft - bytBorderSize
    rctText.Top = YTop
    rctText.Right = textWidth
    rctText.Bottom = rctTextBottom
    Call GdipDrawString(lngFont, StrConv(strText, vbUnicode), Len(strText), lngCurrentFont, rctText, lngFormat, lngBrush) ' Cairo.DrawText

    ' border to the right
    rctText.Left = XLeft + bytBorderSize
    rctText.Top = YTop
    rctText.Right = textWidth
    rctText.Bottom = rctTextBottom
    Call GdipDrawString(lngFont, StrConv(strText, vbUnicode), Len(strText), lngCurrentFont, rctText, lngFormat, lngBrush) ' Cairo.DrawText

    ' border to the top
    rctText.Left = XLeft
    rctText.Top = YTop - bytBorderSize
    rctText.Right = textWidth
    rctText.Bottom = rctTextBottom
    Call GdipDrawString(lngFont, StrConv(strText, vbUnicode), Len(strText), lngCurrentFont, rctText, lngFormat, lngBrush) ' Cairo.DrawText

    ' border to the bottom
    rctText.Left = XLeft
    rctText.Top = YTop + bytBorderSize
    rctText.Right = textWidth
    rctText.Bottom = rctTextBottom
    Call GdipDrawString(lngFont, StrConv(strText, vbUnicode), Len(strText), lngCurrentFont, rctText, lngFormat, lngBrush) ' Cairo.DrawText
    
    ' Now draw the text
    
    ' set the colour for the text itself
    ' convert RD decimal colour to ARGB (opacity followed by RGB)
                    
    fontRGBColour = rDFontColor ' an RGB long required by GDI conversion tools
    fontOpacity = 255 * Val(sDFontOpacity) / 100
    fontARGBColour = Color_RGBtoARGB(fontRGBColour, fontOpacity) ' wants a RGB long and gives a long.
        
    Call GdipCreateSolidFill(fontARGBColour, lngBrush)
    
    rctText.Left = XLeft
    rctText.Top = YTop
    rctText.Right = textWidth
    rctText.Bottom = rctTextBottom
    
    'legend =      graphic bitmap, StringToDraw, lengthOfTheStringToDraw, chosenFont, layoutRectangle, StringFormat As Long, brush As Long
    Call GdipDrawString(lngFont, StrConv(strText, vbUnicode), Len(strText), lngCurrentFont, rctText, lngFormat, lngBrush) ' Cairo.DrawText
    
    Call GdipDeleteStringFormat(lngFormat)
    Call GdipDeleteFont(lngCurrentFont)
    Call GdipDeleteFontFamily(lngFontFamily)
    Call GdipDeleteBrush(lngBrush)
    Call GdipDeleteGraphics(lngFont)

   On Error GoTo 0
   Exit Sub

DrawTheText_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure DrawTheText of Form dock"

End Sub

Public Sub applyThemeSkinToDock(Optional ByRef shortdock As Boolean = False)
    
    Dim thiskey As String: thiskey = vbNullString
    Dim bgThemeTopPxls As Long: bgThemeTopPxls = 0
    Dim themeSkinLeft  As Long: themeSkinLeft = 0
    Dim themeSkinWidth  As Long: themeSkinWidth = 0
    Dim themeSkinRight  As Long: themeSkinRight = 0
    Dim themeSkinTop  As Long: themeSkinTop = 0
    Dim dockSkinStart As Long: dockSkinStart = 0
    Dim dockSkinWidth As Long: dockSkinWidth = 0
    
    On Error GoTo applyThemeSkinToDock_Error
    
    dockSkinStart = iconPosLeftPxls - (sDSkinSize)
    If shortdock = False Then
        dockSkinWidth = (rdIconUpperBound * iconSizeSmallPxls) + iconSizeLargePxls * 2
    Else
        dockSkinWidth = (rdIconUpperBound * iconSizeSmallPxls)
    End If
    
    ' .49 DAEB 01/04/2021 frmMain.frm added the vertical adjustment for sliding in and out STARTS
    If autoSlideMode = "slideout" Then
        If dockPosition = vbtop Then
            ' set the skin to a position above the icons and modified in the Y axis by the slideTimer
            bgThemeTopPxls = (dockDrawingYPositionPxls) - yAxisModifier '.nn
        Else ' dockPosition = vbBottom
            ' set the skin to a position above the small icons and modified in the Y axis by the slideTimer if the slider timer is running
            bgThemeTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + yAxisModifier
        End If
    ElseIf autoSlideMode = "slidein" Then
        If dockPosition = vbtop Then
            ' set the skin to a position above the icons and modified in the Y axis by the slideTimer
            bgThemeTopPxls = (dockDrawingYPositionPxls) + yAxisModifier '.nn
        Else ' dockPosition = vbBottom
            ' set the skin to a position above the small icons and modified in the Y axis by the slideTimer if the slider timer is running
            bgThemeTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - yAxisModifier
        End If
    Else
        If dockPosition = vbtop Then
            ' set the skin to a position above the icons
            bgThemeTopPxls = (dockDrawingYPositionPxls)  '.nn
        Else ' dockPosition = vbBottom
            ' set the skin to a position above the small icons
            bgThemeTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls))
        End If
    End If
    ' .49 DAEB 01/04/2021 frmMain.frm added the vertical adjustment for sliding in and out ENDS
    
    themeSkinLeft = (dockSkinStart + sDSkinSize)
    themeSkinWidth = dockSkinWidth
    themeSkinRight = themeSkinLeft + dockSkinWidth
    themeSkinTop = ((bgThemeTopPxls + iconSizeSmallPxls / 2) - sDSkinSize / 2)

    ' display the start theme left hand
    thiskey = "sDSkinLeft" & "ResizedImg" & LTrim$(Str$(sDSkinSize))
    updateDisplayFromIconClass thiskey, (dockSkinStart), themeSkinTop, (sDSkinSize), (sDSkinSize), 4
    
    ' display the middle theme background
    thiskey = "sDSkinMid" & "ResizedImg" & LTrim$(Str$(sDSkinSize))
    updateDisplayFromIconClass thiskey, themeSkinLeft, themeSkinTop, dockSkinWidth, sDSkinSize, 4
 
    ' display the end theme background
    thiskey = "sDSkinRight" & "ResizedImg" & LTrim$(Str$(sDSkinSize))
    '                           thisCollection, strFilename ,  key,      Left          Top            Width,        Height
    updateDisplayFromIconClass thiskey, themeSkinRight, themeSkinTop, sDSkinSize, sDSkinSize, 4

    If IsUserAnAdmin() = 1 Then
        If dockPosition = vbBottom Then updateDisplayFromIconClass "smallGoldCoinResizedImg128", (themeSkinLeft), (themeSkinTop - 17), (128), (128), 4
        DrawTheText "Administrator Mode ", dockDrawingYPositionPxls, themeSkinLeft - 100, 300, rDFontName, Val(Abs(rDFontSize))
    End If
    
   On Error GoTo 0
   Exit Sub

applyThemeSkinToDock_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure applyThemeSkinToDock of Form dock"

End Sub

'---------------------------------------------------------------------------------------
' Procedure : updateScreenUsingGDIPBitmap
' Author    : beededea
' Date      : 08/07/2024
' Purpose   : now update the screen image using win32 to update the all the placed GDiP elements
'---------------------------------------------------------------------------------------
'
Public Sub updateScreenUsingGDIPBitmap()

   On Error GoTo updateScreenUsingGDIPBitmap_Error

    Call GdipDeleteGraphics(iconBitmap)  'The GDIP graphics are deleted first
    Call GdipDeleteGraphics(gdipFullScreenBitmap)  'The GDIP graphics are deleted first
    
    ' the third parameter is a pointer to a structure that specifies the new screen position of the layered window.
    ' If the current position is not changing, pptDst can be NULL. It is null. We can play with it to move the screen
    
    'Update the specified whole window using the window handle (me.hwnd) selecting a handle to the bitmap (dc) and passing all the required characteristics
    UpdateLayeredWindow dock.hWnd, hDCScreen, ByVal 0&, apiWindow, dcMemory, apiPoint, 0, funcBlend32bpp, ULW_ALPHA
    
'    ' delete temporary objects
'    Call SelectObject(dcMemory, hOldBmp)

   On Error GoTo 0
   Exit Sub

updateScreenUsingGDIPBitmap_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure updateScreenUsingGDIPBitmap of Form dock"

End Sub




'---------------------------------------------------------------------------------------
' Procedure : storeCurrentIconPositions
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub storeCurrentIconPositions(ByVal thisPosition As Integer)
           
   On Error GoTo storeCurrentIconPositions_Error

    iconStoreLeftPixels(thisPosition) = Int(iconPosLeftPxls)
    
    'iconStoreRightPixels(thisPosition) = sDockIcons(CStr(thisPosition)).X + sDockIcons(CStr(thisPosition)).Width ' test
    iconStoreRightPixels(thisPosition) = Int(iconStoreLeftPixels(thisPosition) + iconWidthPxls) ' 01/06/2021 DAEB frmMain.frm Added to capture the right X co-ords of each icon
    
    If thisPosition = 0 Or thisPosition > sDockIcons.Count Then Exit Sub
        
    sDockIcons(thisPosition).X = Int(iconPosLeftPxls) ' new positioning code
    sDockIcons(thisPosition).Y = Int(iconCurrentTopYPxls) ' new positioning code
    sDockIcons(thisPosition).Width = Int(iconWidthPxls) ' new positioning code
    sDockIcons(thisPosition).Height = Int(iconHeightPxls) ' new positioning code
    sDockIcons(thisPosition).IconIndex = Int(thisPosition) ' new positioning code

   On Error GoTo 0
   Exit Sub

storeCurrentIconPositions_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure storeCurrentIconPositions of Form dock " & thisPosition & " count " & sDockIcons.Count & " ubound " & UBound(iconStoreLeftPixels)
    
End Sub



'---------------------------------------------------------------------------------------
' Procedure : newStoreCurrentIconPositions
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub newStoreCurrentIconPositions(ByVal Icon As cwMainIcon, ByVal thisPosition As Integer)
           
   On Error GoTo newStoreCurrentIconPositions_Error

    iconStoreLeftPixels(thisPosition) = Int(iconPosLeftPxls)
    
    'iconStoreRightPixels(thisPosition) = sDockIcons(CStr(thisPosition)).X + sDockIcons(CStr(thisPosition)).Width ' test
    iconStoreRightPixels(thisPosition) = Int(iconStoreLeftPixels(thisPosition) + iconWidthPxls) ' 01/06/2021 DAEB frmMain.frm Added to capture the right X co-ords of each icon
    
    If thisPosition = 0 Or thisPosition > sDockIcons.Count Then Exit Sub
        
    Icon.X = Int(iconPosLeftPxls) ' new positioning code
    Icon.Y = Int(iconCurrentTopYPxls) ' new positioning code
    Icon.Width = Int(iconWidthPxls) ' new positioning code
    Icon.Height = Int(iconHeightPxls) ' new positioning code
    Icon.IconIndex = Int(thisPosition) ' new positioning code

   On Error GoTo 0
   Exit Sub

newStoreCurrentIconPositions_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure newStoreCurrentIconPositions of Form dock " & thisPosition & " count " & sDockIcons.Count & " ubound " & UBound(iconStoreLeftPixels)
    
End Sub

'---------------------------------------------------------------------------------------
' Procedure : newupdateDisplayFromIconClass
' Author    : beededea
' Date      : 07/04/2020
' Purpose   : This utility displays using GDI+, one of several icon images stored in a native collection by position in the collection.
'             some other images are still stored in a legacy collection via key
'---------------------------------------------------------------------------------------
'
Public Function newUpdateDisplayFromIconClass(ByVal Icon As cwMainIcon, ByVal Key As String, ByVal imageLocation As Integer) As Boolean

    On Error GoTo newupdateDisplayFromIconClass_Error

    iconBitmap = 0

    ' the key existence is no longer needed as we are now looping through a positional collection, this was carried over from a dictionary that is key-based
    'If iconExists(sDockIcons, CStr(indexPosition)) = True Then  ' using a function to determine existence of a key within a VB6 collection as this construct doesn't have an .Exists method
            
        
    Select Case imageLocation
        
        Case 0 '  load the small transparent icon from the icon instance
            iconBitmap = Icon.IconTransparentImageSmall
        
        Case 1 '  load the large transparent icon from the icon instance
            iconBitmap = Icon.IconTransparentImageLarge
            
        Case 2 '  load the small opaque image icon from the icon instance
            iconBitmap = Icon.IconImageSmall
        
        Case 3 '  load the large opaque image icon from the icon instance
            iconBitmap = Icon.IconImageLarge
            
        Case 4 '  load the other non-icon related images from the other older collections that are accessed solely by key and not by position
            iconBitmap = collAdditionalImages(Key)
            
        Case 5 '  load the drag icon, should be able to use the slected icon index (indexPosition)
            'indexPosition = CInt(Key)
            iconBitmap = Icon.IconImageLarge
            
    End Select
    
    ' draws the GDIP icon bitmap onto the screen bitmap
    Call GdipDrawImageRectI(gdipFullScreenBitmap, iconBitmap, Icon.X, Icon.Y, Icon.Width, Icon.Height)  ' shrinks the bitmap into the image object
    
    Exit Function

newupdateDisplayFromIconClass_Error:

    MsgBox "Key = " & Key & " " & "Error " & Err.Number & " (" & Err.Description & ") in procedure newupdateDisplayFromIconClass of Form dock"
End Function

'---------------------------------------------------------------------------------------
' Procedure : newUpdateDisplayFromAncilliaryCollection
' Author    : beededea
' Date      : 07/04/2020
' Purpose   : This utility displays using GDI+, one of several icon images stored in a native collection by position in the collection.
'             some other images are still stored in a legacy collection via key
'---------------------------------------------------------------------------------------
'
Public Function newUpdateDisplayFromAncilliaryCollection(ByVal Key As String, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long) As Boolean

    On Error GoTo newUpdateDisplayFromAncilliaryCollection_Error
        
    '  load the other non-icon related images from the other older collections that are accessed solely by key and not by position
    iconBitmap = collAdditionalImages(Key)

    ' draws the GDIP icon bitmap onto the screen bitmap
    Call GdipDrawImageRectI(gdipFullScreenBitmap, iconBitmap, Left, Top, Width, Height) ' shrinks the bitmap into the image object
    
    Exit Function

newUpdateDisplayFromAncilliaryCollection_Error:

    MsgBox "Key = " & Key & " " & "Error " & Err.Number & " (" & Err.Description & ") in procedure newUpdateDisplayFromAncilliaryCollection of Form dock"
End Function


