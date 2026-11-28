VERSION 5.00
Begin VB.Form dock 
   BorderStyle     =   0  'None
   Caption         =   " "
   ClientHeight    =   9675
   ClientLeft      =   45
   ClientTop       =   570
   ClientWidth     =   8190
   Icon            =   "frmMain.frx":0000
   LockControls    =   -1  'True
   OLEDropMode     =   1  'Manual
   ScaleHeight     =   645
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   546
   ShowInTaskbar   =   0   'False
   Begin VB.Timer tmrWriteDatabase 
      Enabled         =   0   'False
      Interval        =   1500
      Left            =   5430
      Top             =   2250
   End
   Begin VB.Timer tmrWriteCache 
      Enabled         =   0   'False
      Interval        =   1500
      Left            =   2835
      Top             =   7200
   End
   Begin VB.PictureBox picture1 
      AutoSize        =   -1  'True
      Height          =   2250
      Left            =   5625
      ScaleHeight     =   2190
      ScaleWidth      =   2040
      TabIndex        =   27
      Top             =   4485
      Width           =   2100
   End
   Begin VB.Timer wallpaperTimer 
      Enabled         =   0   'False
      Interval        =   60000
      Left            =   2835
      Top             =   6660
   End
   Begin VB.Timer explorerTimer 
      Enabled         =   0   'False
      Interval        =   10000
      Left            =   2895
      Tag             =   "this routine is used to identify an item in the dock as currently running even if not triggered by the dock"
      Top             =   1680
   End
   Begin VB.Timer initiatedExplorerTimer 
      Enabled         =   0   'False
      Interval        =   5000
      Left            =   2895
      Tag             =   "Provides regular checking of only explorer processes initiated by the dock itself"
      Top             =   1155
   End
   Begin VB.Timer iconGrowthTimer 
      Enabled         =   0   'False
      Interval        =   20
      Left            =   255
      Tag             =   "used to make the main icon grow"
      Top             =   3540
   End
   Begin VB.Timer clickBlankTimer 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   255
      Tag             =   "used to make the main icon invisible for a very brief period of 100ms or less"
      Top             =   3075
   End
   Begin VB.Timer delayRunTimer 
      Enabled         =   0   'False
      Interval        =   3000
      Left            =   240
      Tag             =   "This is the timer that causes any secondary command to run three seconds after the main"
      Top             =   4620
   End
   Begin VB.Timer targetExistsTimer 
      Enabled         =   0   'False
      Interval        =   8000
      Left            =   225
      Tag             =   "this routine is used to identify if the main target is valid"
      Top             =   7290
   End
   Begin VB.Timer forceHideRevealTimer 
      Enabled         =   0   'False
      Interval        =   1500
      Left            =   2835
      Top             =   3960
   End
   Begin VB.Timer ScreenResolutionTimer 
      Enabled         =   0   'False
      Interval        =   3000
      Left            =   255
      Top             =   2595
   End
   Begin VB.Timer bounceDownTimer 
      Enabled         =   0   'False
      Interval        =   20
      Left            =   270
      Tag             =   "controls the bounceDownward when the icon is clicked"
      Top             =   2100
   End
   Begin VB.Timer hourGlassTimer 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   2835
      Tag             =   "load a small rotating hourglass image into the collection, used to signify running actions"
      Top             =   4470
   End
   Begin VB.Timer sleepTimer 
      Enabled         =   0   'False
      Interval        =   2000
      Left            =   225
      Tag             =   "stores and compares the last time to see if the PC has slept"
      Top             =   6765
   End
   Begin VB.Timer positionZTimer 
      Enabled         =   0   'False
      Interval        =   10000
      Left            =   255
      Tag             =   "Places the dock back in the defined z-order"
      Top             =   1110
   End
   Begin VB.Timer autoSlideInTimer 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   2835
      Tag             =   "slide the dock in the Y axis"
      Top             =   6030
   End
   Begin VB.Timer nMinuteExposeTimer 
      Enabled         =   0   'False
      Interval        =   60000
      Left            =   2835
      Tag             =   "causes the dock to re-appear in its default state after N mins"
      Top             =   4995
   End
   Begin VB.Timer autoFadeInTimer 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   240
      Tag             =   "this routine simply gradually sets the opacity of the dock when triggered using funcBlend32bpp.SourceConstantAlpha"
      Top             =   6255
   End
   Begin VB.Timer autoSlideOutTimer 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   2835
      Tag             =   "slide the dock in the Y axis"
      Top             =   5505
   End
   Begin VB.Timer initiatedProcessTimer 
      Enabled         =   0   'False
      Interval        =   3000
      Left            =   2895
      Tag             =   "Provides regular checking of only processes initiated by the dock itself"
      Top             =   645
   End
   Begin VB.Timer autoHideChecker 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   255
      Tag             =   "checks to see if the dock needs to be hidden, if so, initiates one of the hider timers"
      Top             =   5190
   End
   Begin VB.Timer autoFadeOutTimer 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   240
      Tag             =   "this routine simply gradually sets the opacity of the dock when triggered using funcBlend32bpp.SourceConstantAlpha"
      Top             =   5715
   End
   Begin VB.Timer processTimer 
      Enabled         =   0   'False
      Interval        =   10000
      Left            =   2895
      Tag             =   "this routine is used to identify an item in the dock as currently running even if not triggered by the dock"
      Top             =   135
   End
   Begin VB.Timer runTimer 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   240
      Tag             =   "calls the subroutine that runs the actual command"
      Top             =   4155
   End
   Begin VB.Timer bounceUpTimer 
      Enabled         =   0   'False
      Interval        =   20
      Left            =   270
      Tag             =   "controls the bounceUpward when the icon is clicked"
      Top             =   1605
   End
   Begin VB.Timer tmrInsideDockTester 
      Interval        =   200
      Left            =   270
      Tag             =   "Determines whetherto turn on the animate timer"
      Top             =   600
   End
   Begin VB.Timer animateTimer 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   270
      Tag             =   "this is the X millisecond timer that does the animation for the dock icons"
      Top             =   150
   End
   Begin VB.Label Label26 
      Caption         =   "tmrWriteDatabase"
      Height          =   255
      Left            =   6000
      TabIndex        =   33
      Tag             =   "this routine is used to write the elements from the collection to the databse"
      Top             =   2340
      Width           =   1275
   End
   Begin VB.Label Label25 
      Caption         =   "Note: there are NO OTHER in-code timers used in this program"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   5190
      TabIndex        =   32
      Top             =   1260
      Width           =   2400
   End
   Begin VB.Label Label24 
      Caption         =   "tmrWriteCache"
      Height          =   255
      Left            =   3390
      TabIndex        =   31
      ToolTipText     =   "slides the dock in the Y axis"
      Top             =   7290
      Width           =   1410
   End
   Begin VB.Label Label23 
      Caption         =   "This form is invisible at runtime and none of the components here are visible at that point."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   240
      TabIndex        =   30
      ToolTipText     =   "slides the dock in the Y axis"
      Top             =   9210
      Width           =   7695
   End
   Begin VB.Label Label22 
      Caption         =   "hiddenThumbnailPicbox"
      Height          =   255
      Left            =   5820
      TabIndex        =   29
      ToolTipText     =   "slides the dock in the Y axis"
      Top             =   6915
      Width           =   1950
   End
   Begin VB.Label Label21 
      Caption         =   "wallpaperTimer"
      Height          =   255
      Left            =   3390
      TabIndex        =   28
      ToolTipText     =   "slides the dock in the Y axis"
      Top             =   6765
      Width           =   1410
   End
   Begin VB.Label Label20 
      Caption         =   "explorerTimer"
      Height          =   255
      Left            =   3420
      TabIndex        =   26
      Tag             =   "this routine is used to identify an item in the dock as currently running even if not triggered by the dock"
      Top             =   1755
      Width           =   1215
   End
   Begin VB.Label Label19 
      Caption         =   "initiatedExplorerTimer"
      Height          =   255
      Left            =   3420
      TabIndex        =   25
      Tag             =   "Provides regular checking of only explorer processes initiated by the dock itself"
      Top             =   1230
      Width           =   1815
   End
   Begin VB.Label lblIconGrowthTimer 
      Caption         =   "iconGrowthTimer"
      Height          =   255
      Left            =   930
      TabIndex        =   24
      ToolTipText     =   "used to make the main icon invisible for a very brief period of 100ms or less"
      Top             =   3585
      Width           =   1680
   End
   Begin VB.Label lblClickBlankTimer 
      Caption         =   "ClickBlankTimer"
      Height          =   255
      Left            =   945
      TabIndex        =   23
      ToolTipText     =   "used to make the main icon invisible for a very brief period of 100ms or less"
      Top             =   3120
      Width           =   1680
   End
   Begin VB.Label Label6 
      Caption         =   "delayRunTimer"
      Height          =   255
      Index           =   1
      Left            =   960
      TabIndex        =   22
      ToolTipText     =   "This is the timer that causes any secondary command to run three seconds after the main"
      Top             =   4695
      Width           =   1425
   End
   Begin VB.Label Label18 
      Caption         =   "targetExistsTimer"
      Height          =   255
      Left            =   945
      TabIndex        =   21
      Tag             =   "this routine is used to identify if the main target is valid"
      Top             =   7365
      Width           =   1665
   End
   Begin VB.Label Label 
      Caption         =   "forceHideRevealTimer"
      Height          =   255
      Index           =   1
      Left            =   3360
      TabIndex        =   20
      Top             =   4080
      Width           =   1935
   End
   Begin VB.Label Label17 
      Caption         =   "ScreenResolutionTimer"
      Height          =   255
      Left            =   960
      TabIndex        =   19
      Top             =   2670
      Width           =   1680
   End
   Begin VB.Label Label5 
      Caption         =   "bounceDownTimer"
      Height          =   255
      Left            =   960
      TabIndex        =   18
      Tag             =   "controls the bounceDownward when the icon is clicked"
      Top             =   2175
      Width           =   1485
   End
   Begin VB.Label Label16 
      Caption         =   "hourglassTimer"
      Height          =   255
      Left            =   3360
      TabIndex        =   17
      ToolTipText     =   "causes the dock to re-appear in its default state after 10 mins"
      Top             =   4590
      Width           =   1785
   End
   Begin VB.Label Label15 
      Caption         =   "sleepTimer"
      Height          =   255
      Left            =   945
      TabIndex        =   16
      Tag             =   "stores and compares the last time to see if the PC has slept"
      Top             =   6810
      Width           =   1665
   End
   Begin VB.Label Label14 
      Caption         =   "positionZTimer"
      Height          =   255
      Left            =   960
      TabIndex        =   15
      ToolTipText     =   "Placing the dock back in the defined z-order"
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label Label13 
      Caption         =   "autoSlideInTimer"
      Height          =   255
      Left            =   3375
      TabIndex        =   14
      ToolTipText     =   "slides the dock in the Y axis"
      Top             =   6150
      Width           =   1410
   End
   Begin VB.Label Label12 
      Caption         =   "Note: there are other VB6 timers on the splashform"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1065
      Left            =   5130
      TabIndex        =   13
      Top             =   330
      Width           =   2520
   End
   Begin VB.Label Label9 
      Caption         =   "nMinuteExposeTimer"
      Height          =   255
      Left            =   3375
      TabIndex        =   12
      ToolTipText     =   "causes the dock to re-appear in its default state after 10 mins"
      Top             =   5085
      Width           =   1785
   End
   Begin VB.Label Label2 
      Caption         =   "autoFadeInTimer"
      Height          =   255
      Left            =   960
      TabIndex        =   11
      ToolTipText     =   "this routine simply gradually increases the opacity of the dock when triggered using funcBlend32bpp.SourceConstantAlpha"
      Top             =   6360
      Width           =   1425
   End
   Begin VB.Label lblDockInfo2 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Caption         =   $"frmMain.frx":058A
      ForeColor       =   &H80000008&
      Height          =   990
      Left            =   435
      TabIndex        =   10
      Top             =   7935
      Width           =   4380
   End
   Begin VB.Label lblDockInfo 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      BorderStyle     =   1  'Fixed Single
      Caption         =   $"frmMain.frx":069D
      ForeColor       =   &H80000008&
      Height          =   1380
      Left            =   2715
      TabIndex        =   9
      Top             =   2295
      Width           =   2370
   End
   Begin VB.Label Label11 
      Caption         =   "autoSlideOutTimer"
      Height          =   255
      Left            =   3360
      TabIndex        =   8
      ToolTipText     =   "slides the dock in the Y axis"
      Top             =   5610
      Width           =   1410
   End
   Begin VB.Label Label10 
      Caption         =   "initiatedProcessTimer"
      Height          =   255
      Left            =   3435
      TabIndex        =   7
      Tag             =   "Provides regular checking of only processes initiated by the dock"
      Top             =   735
      Width           =   1815
   End
   Begin VB.Label Label8 
      Caption         =   "autoHideChecker"
      Height          =   255
      Left            =   960
      TabIndex        =   6
      Tag             =   "checks to see if the dock needs to be hidden, if so, initiates one of the hider timers, slide or fade"
      ToolTipText     =   "this routine simpl"
      Top             =   5295
      Width           =   1410
   End
   Begin VB.Label Label7 
      Caption         =   "autoFadeOutTimer"
      Height          =   255
      Left            =   945
      TabIndex        =   5
      ToolTipText     =   "this routine simply gradually sets decreased opacity of the dock when triggered using funcBlend32bpp.SourceConstantAlpha"
      Top             =   5835
      Width           =   1425
   End
   Begin VB.Label Label6 
      Caption         =   "runTimer"
      Height          =   255
      Index           =   0
      Left            =   975
      TabIndex        =   4
      ToolTipText     =   "This is the timer that causes any specified command to run"
      Top             =   4170
      Width           =   1425
   End
   Begin VB.Label Label4 
      Caption         =   "bounceUpTimer"
      Height          =   255
      Left            =   960
      TabIndex        =   3
      Tag             =   "controls the bounceUpward when the icon is clicked"
      Top             =   1665
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "processTimer"
      Height          =   255
      Left            =   3435
      TabIndex        =   2
      Tag             =   "this routine is used to identify an item in the dock as currently running even if not triggered by the dock"
      Top             =   225
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "tmrInsideDockTester"
      Height          =   255
      Left            =   960
      TabIndex        =   1
      Tag             =   "Determines whetherto turn on the animate timer"
      Top             =   720
      Width           =   2250
   End
   Begin VB.Label Label 
      Caption         =   "animateTimer"
      Height          =   255
      Index           =   0
      Left            =   960
      TabIndex        =   0
      Tag             =   "this is the X millisecond timer that does the animation for the dock icons"
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "dock"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'========================================================================================================
' SteamyDock
'
' A VB6 GDI+ dock for Reactos, XP, Win7, 8 and 10.
' SteamyDock is a functional reproduction of the dock we all know and love - Rocketdock for Windows from Punklabs.
'
' Built using: VB6, MZ-TOOLS 3.0, VBAdvance, CodeHelp Core IDE Extender Framework 2.2 & Rubberduck 2.4.1
'
'           MZ-TOOLS https://www.mztools.com/
'           CodeHelp http://www.planetsourcecode.com/vb/scripts/ShowCode.asp?txtCodeId=62468&lngWId=1
'           Rubberduck http://rubberduckvba.com/
'           Rocketdock https://punklabs.com/
'           Registry code ALLAPI.COM
'           La Volpe  http://www.planet-source-code.com/vb/scripts/ShowCode.asp?txtCodeId=67466&lngWId=1
'           PrivateExtractIcons code http://www.activevb.de/rubriken/
'           Persistent debug code http://www.vbforums.com/member.php?234143-Elroy
'           Open File common dialog code without dependent OCX - http://forums.codeguru.com/member.php?92278-rxbagain
'           VBAdvance
'           Fafalone for the enumerate Explorer windows code
'
'   Tested on :
'           ReactOS 0.4.14 32bit on virtualBox
'           Windows 7 Professional 32bit on Intel
'           Windows 7 Ultimate 64bit on Intel
'           Windows 7 Professional 64bit on Intel
'           Windows XP SP3 32bit on Intel
'           Windows 10 Home 64bit on Intel
'           Windows 10 Home 64bit on AMD
'           Windows 11 64bit on Intel
'
' Dependencies:
'           GDI+
'           A windows-alike o/s such as Windows 7-11 or ReactOS
'           OLEEXP.TLB placed in sysWoW64 - required to obtain the explorer paths only during development.
'
'
' Project References:
'           VisualBasic for Applications
'           VisualBasic Runtime Objects and Procedures
'           VisualBasic Objects and Procedures
'           OLE Automation - drag and drop
'           Microsoft Shell Controls and Automation
'           Microsoft scripting runtime - for the scripting dictionary usage
'           OLEEXP Modern Shell Interfaces for VB6, v5.1
'           VBSQLLite12.DLL for VB6 wrapper for sqlite3win32.dll for database testing that has not yet been fully implemented.
'
'
'========================================================================================================
'
' Credits
'
' I have really tried to maintain the credits as the project has progressed. If I have made a mistake and left someone out then
' do forgive me. I will make amends if anyone points out my mistake in leaving someone out.
'
' Peacemaker2000    Original idea for a GDI+ dock came from here:
' http://www.planetsourcecode.com/vb/scripts/ShowCode.asp?txtCodeId=55352&lngWId=1&fbclid=IwAR2FeR12CdaxyOoY-muw-b6_oDW-_19oLrt8syEL6BQSX4PMEfHyWpfqpzM
'
' Olaf Schmidt    - used some of Olaf's code as examples of how to implement the handling of images using GDI+
'                   and specifically used two routines, createScaledImg & ReadBytesFromFile.
'
'                   Also critically, the idea of using the scripting dictionary as a repository for a collection of
'                   image bitmaps.
'
'                   In addition, the easeing functions to do the bounce animation, I initially used a converted .js
'                   implementation but Olaf's was better.
'
' Spider Harper     Is64bit() function.
'
' Wayne Phillips    Used a heavily modified version of his code to bring an external application window to the foreground
' https://www.everythingaccess.com/tutorials.asp?ID=Bring-an-external-application-window-to-the-foreground
'
' www.thescarms.com Provided the code to enumerate through windows using a callback routine
'
' dee-u Candon City, Ilocos   Used a modified version of his code to obtain a window handle from a PID.
' https://www.vbforums.com/showthread.php?561413-getting-hwnd-from-process
'
' Shuja Ali @ codeguru for his settings.ini code.
'
' An unknown, untraceable source, possibly on MSN - for the KillApp code
'
' ALLAPI.COM        For the registry reading code.
'
' Elroy on VB forums for his Persistent debug window - no longer used but thanks anyway!
' http://www.vbforums.com/member.php?234143-Elroy
'
' Rxbagain on codeguru for his Open File common dialog code without a dependent OCX
' http://forums.codeguru.com/member.php?92278-rxbagain
'
' si_the_geek       for his special folder code
'
' Aaron Young       for his code for registering a keypress system wide
'
'                   Lots of GDI+ examples gleaned from here:
' http://read.pudn.com/downloads29/sourcecode/windows/control/93919/Use_GDI+_(1627568102003/frmMain.frm__.htm
'
' La Volpe          Routine to check return value from any GDI++ function

' Jacques Lebrun    Function to Provide resolution of shortcuts
' https://www.vbforums.com/showthread.php?445574-Reading-shortcut-information

' Fafalone for the enumerate Explorer windows code:
' https://www.vbforums.com/showthread.php?818959-VB6-Get-extended-details-about-Explorer-windows-by-getting-their-IFolderView

' Dragokas systray code

' Isladogs - APIfilecopy
'
'
'========================================================================================================
'

' Program Operation:

' The background form is transparent. No VB6 controls are used except timers. The X,Y position of the mouse event, on a non-transparent part
' of the form (the icons), is captured using an API and compared to stored icon X locations to determine which icon is selected.
' Click-through on transparent parts of the icons are captured & prevented by drawing a 1% opacity background of a white square that is in
' itself 50% transparent.

' The core of this program are the routines from Olaf Schmidt that open the image files as an ADO stream of bytes and feed
' those into GDI+ for rendering on the screen. These images are then converted to bitmaps and fed into icon classes and collection objects for storage.
'
' Fundamentally, the icon images are read using GDI+ and loaded into a native VB6 collection.

' The icons are resized to two sizes and two further corresponding forms, the small size for an idle dock and the large maximum size images
' to which size the icons in the dock will animate. For each 'solid' icon there is a corresponding transparent icon. These icon images are attached
' to an icon class that contains references to all the icon's properties.

' All the icons are loaded into an icon collection. Each icon image is loaded at startup, and the icon position is held within the icon's properties.
'
' Animation
'
' There is a response timer and an animate timer.
'
' The responseTimer draws the small icons once, monitors the mouse position an d determines the frequency of the animateTimer that runs at a
' high frequency and draws the whole dock multiple times per second providing the animation effect. The relationship of the timers is found
' in an Impress or Powerpoint type document in the documentation folder. There are several timers and they really control the operation of everything.
'
' Before those timers start, the program reads all the icon locations from an SQLite database and loads the icons into memory using a native VB6 collection
' object to hold the data. The location of the objects is loosely keyed but the key is secondary as the indexed position is the primary
' location. During runtime, the various images are recalled from memory and drawn to the screen using a for...loop. The icons are positioned
' side by side, the rightmost position incremented to position from the subsequent icon, basically sequential positioning.
'
' Only the central (n) icons are resized, currently three, according to cursor position, They are extracted from the 'large' collection. The other tiny icons
' are all extracted from the 'small' collection. In this way CPU usage is minimised. Memory usage is also minimal but
' all the icons must be stored in memory so there is a natural overhead.

' The dock is compatible with different icon types, PNGs, JPGs, BMPs and embedded icons. The latter are extracted from
' binaries and DLLs using the PrivateExtractEx API and written to a temporary images folder in the user appdata steamydock location.
'
' Menu
'
' The right-click menu sits upon an invisible form as GDI+ does not seem to like a menu on the same form as the GDI+ graphic form.
'
' Settings
'
' The configuration/settings data for the whole dock is stored in a settings.ini file that is accessed using the readfile/writefile APIs.

' The data related to the icons themselves are stored in a iconSettings.db SQLite database file.
'
' Arrays
'
' All important arrays are handled as if they are Option Base 1

' Globals
'
' All important icon and configuration variables are currently read and stored using globals as a fast cache of data. I will experiment to changing these to properties later  but I
' don't want to slow things down, so this may not happen.
'
' Skins
'
' For the background image, we do NOT retain skin compatibility with Rocketdock. This is due to Punklabs overly-complex use of GDI+ in
' RD to stretch and manipulate the single small theme image into something wider that fits the whole dock.
' Instead, we have two small right/left image and one centre image that is sized in Photoshop -
' to 2000px, then we crop the image to size as required using GDI+. This cropping occurs when the image is loaded into the dictionary
' rather than when it is displayed. As SD is FOSS, a future developer can implement Rocketdock's themeing if it is really required.
'
' Running Processes
'
' NOTE: Running processes have 'cogs'. A cog is placed above the icon triggered at process initiation.
' The continued presence of these cogs are determined using two timers, the first only analyses processes
' that have been initiated by the dock so that the running 'cog' can be quickly removed when the process ends
' (initiatedProcessTimer). The iniated process timer runs on a short timer. The second timer loops through ALL processes to see which
' are active at any time and runs on a longer interval defined by the user, adding a cog above any icon that has a matching process name
' (processTimer). The isRunning function is used
' to achieve a match. There is a very similar procedure for determining running explorer windows, described next.
'
' Explorer Windows
'
' With Explorer windows, we identify which of the icon entries is a folder, but only at runtime within runCommand.
' At that point we add the specific folder to an initiatedFolderArray and then immediately add a cog to the icon.
' A timer runs frequently and just loops through this array to monitor the state of recently initiated explorer
' instances so that the running 'cog' can be quickly removed when the Explorer window is closed, a separate timer
' loops less frequently through all open explorer windows and checks to see if any matching icon deserves a 'cog'.
' It will match CLSID entries too. It uses the enumerateExplorerWindows function to achieve a match.
'
' History
'
' This program was a learning task. At the point I started I knew nothing about GDI+, collections nor classes - nor really how to code, the program reflects this. The program is still
' being hacked into shape as I increase my knowledge and find time to back-fill that knowledge into my code.
'
' BUILD - VB6

' NOTE - I do not suggest developing VB6 programs using Windows 11, it can be a painful experience. A modern Windows 7 system
' with an SSD and 16gb RAM is the perfect platform. Windows 10 can be made into a decent development platform but Win 11 is a pain.
' You may have to run VB6 elevated to avoid the annoying registry errors on startup. Disabling UAC allows you to compile directly to
' your app beneath the program files folder which otherwise Win 11 will prevent you from doing.
'
' NOTE - On the running steamydock binary, if set as compatibility mode and run as admin - causes problems on autostart on Win10, avoid that!
' Avoid setting any sort of compatibility mode - for example, when set as compatible for Win7 the dock was unable
' to obtain the processID from running binaries such as everything.exe, cpuid.exe - unless the dock ran in administrator mode. Just remove any compatibility settings
' and run without elevation.
'
' NOTE - Do not end this program within the IDE by RUN/END, do that a few times and GDI+ will consume all your memory until the IDE falls over. When this happens
' just close the IDE and re-open it. Instead, ALWAYS use the QUIT option on Steamydock's right click menu.
'
' NOTE - The keyboard capture for F11 key to hide the dock, is disabled during a debug run in the IDE.
'
' NOTE - Calls to subroutines are generally (not always) made using the obsolete CALL statement making them more obvious. I also work with
' other languages where the the use of brackets is required, it makes shifting from one language to another slightly less jarring.
' Functions are just referenced in the usual fashion, returning a value.
' Exception - Even though the GDI+ APIs are "Functions" they are run using the CALL statement. GDIP functions only return a zero or an error
' code whilst any returned pointers &c are provided as passed arguments and not as the function's return value. Having the call statement in
' place merely allows easy substitution for some error handling during debugging.
'
' The program runs without any Microsoft plugins.
' It requires a single typelib to be present. OLEEXP.TLB placed in sysWoW64 - required to obtain the explorer
' paths.

' For development oleexp.tlb should typically be located in SysWow64 (or System32 on a 32-bit Windows install). You can register it
' manually using regtlib.exe on Win 7-10 systems or the newer utility on Win 11.
'
' but it should be sufficient to let VB6 register it for you. When you first try to run or compile it will come up with the
' project references utility. Point OLEEXP to the correct location (SysWoW64). You should only have one copy installed.
' Only needed during development as the types are compiled in. Once your project is compiled, the TLB is no longer used.
' It does not need to be present on end user machines.

' Requires a project reference VBSQLLite12.DLL for the SQLite database that holds the icon data.
'
' https://github.com/Kr00l/VBSQLite
' The 32bit DLL can be found here: https://github.com/VBForumsCommunity/sqlite3win32/tree/master/Bin
' It will need to be registered at design time.

' At the moment the

' Detail regarding data sources:
' C:\Users\<username>\AppData\Roaming\steamyDock\
'
'    dockSettingsDir = SpecialFolder(SpecialFolder_AppData) & "\steamyDock" ' just for this user alone
'    dockSettingsFile = dockSettingsDir & "\docksettings.ini" ' the third config option for steamydock alone
'
' docksettings.ini is partitioned as follows:
'
' [Software\SteamyDock\DockSettings] - the dockSettings tool writes here

' re: toolSettingsFile - The utilities read their own config files for their own personal set up in their own folders in appdata
' Settings.ini, this is just for local settings that concern only the utility, look and feel, fonts &c
'
' eg.
' C:\Users\<username>\AppData\Roaming\dockSettings\settings.ini
'
' toolSettingsFile - Dock - the following items are currently inserted into the toolSettingsFile for the dockSettings utility
'
' [Software\SteamyDockSettings]
' defaultStrength = 400
' defaultStyle = False
' defaultFont=Centurion Light SF

' toolSettingsFile - Icons - the following items are currently inserted into the toolSettingsFile for the iconSettings utility

' [Software\SteamyDockSettings]
' defaultFolderNodeKey=C:\Program Files (x86)\SteamyDock\iconSettings\my collection ' this could be moved to the docksettings.ini later
' rdMapState = Visible ' as could this
' defaultSize = 8
' defaultStrength = False
' defaultStyle = False
' Quality = 1
' defaultFont=Centurion Light SF

' The icon data is stored in the iconsettings.dat`within the user special folder.
'
' C:\Users\<username>\AppData\Roaming\steamyDock\
'
'    dockSettingsDir = SpecialFolder(SpecialFolder_AppData) & "\steamyDock" ' just for this user alone
'    iconDataFile = dockSettingsDir & "\iconsettings.dat" ' the random access dat file for the icon data alone
'
'
' BUILD - TWINBASIC
'
' The code seamlessly compiles using TwinBasic producing 32bit code. I have not yet converted it to 64bit operation.
' The VB6 build information applies.
'
'========================================================================================================
'
'    LICENCE AGREEMENTS:
'
'    Copyright © 2019 Dean Beedell
'
'    Using this program implies you have accepted the licence. The GPL licence applies to the code
'    this software Is provided 'as-is', without any express or implied warranty. In no event will the
'    author be held liable for any damages arising from the use of this software. Permission is granted to
'    anyone to use this software for any purpose, including commercial applications, and to alter it and
'    redistribute it freely, subject to the following restrictions:
'
'    1. The origin of this software must not be misrepresented; you must not claim that you wrote the original software. If you use this software in a product, an acknowledgment in the product documentation is required.
'    2. Altered source versions must be plainly marked as such, and must not be misrepresented as being the original software.
'    3. This notice may not be removed or altered from any source distribution.
'
'    This program is free software; you can redistribute it and/or modify it under the terms of the
'    GNU General Public Licence as published by the Free Software Foundation; either version 2 of the
'    Licence, or (at your option) any later version.
'
'    This program is distributed in the hope that it will be useful, but WITHOUT ANY WARRANTY; without
'    even the implied warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the GNU
'    General Public Licence for more details.
'
'    You should have received a copy of the GNU General Public Licence along with this program; if not,
'    write to the Free Software Foundation, Inc., 51 Franklin St, Fifth Floor, Boston, MA  02110-1301
'    USA
'
'    If you use this software in any way whatsoever then that implies acceptance of the licence. If you
'    do not wish to comply with the licence terms then please remove the download, binary and source code
'    from your systems immediately.
'
'--------------------------------------------------------------------------------------------------------------


Option Explicit



    ' Change the exported name from OleCreatePictureIndirect to Ole_CreatePic for historical purposes
    ' olepro32.dll is an older OLE Automation support DLL associated with the OLE picture functionality replaced by oleaut32.dll in WDL's OleCreatePictureIndirect
    ' riid is a pointer/reference to a UUID/GUID, in VB6 that is a 32bit long, in TB it will be a 64bit address
    ' fPictureOwnsHandle is a "BOOL" value represented using a 4byte/32bit long value, still the same 32bit value even in 64bit mode. NOT a 2byte VB6 boolean.
    
'    Private Declare Function Ole_CreatePic Lib "olepro32" _
'                    Alias "OleCreatePictureIndirect" ( _
'                    ByRef lpPictDesc As PICTDESC, _
'                    ByVal riid As Long, _
'                    ByVal fPictureOwnsHandle As Long, _
'                    ByRef iPic As IPicture) As Long
                    
'Private Declare Function OleCreatePictureIndirect Lib "oleaut32" (ByRef pPictDesc As PICTDESC, ByRef riid As Any, ByVal fPictureOwnsHandle As Long, ByRef pIPicture As IPicture) As Long
                    
            
    
Private Enum OLE_ERROR_CODES
    S_OK = 0
    E_NOINTERFACE = &H80004002
    E_POINTER = &H80004003
    E_FAIL = &H80004005
    E_UNEXPECTED = &H8000FFFF
    E_INVALIDARG = &H80070057
End Enum


' vars to obtain correct screen width (to correct VB6 bug) STARTS
Private Const HORZRES = 8
Private Const VERTRES = 10

'Private lngHeight As Long
'Private lngWidth As Long
Private lngCursor As Long

Private iconProportion As Double
Private iconXOffset As Double


'Private dynamicSizeModifierPxls As Double
Private differenceFromLeftMostResizedIconPxls As Double
Private animateStep As Single
'Private dockDrawingYPositionPxls As Single
'Private dockTopPxls As Single '.nn

'Private lngFont As Long
'Private lngBrush As Long
'Private lngFontFamily As Long
'Private lngCurrentFont As Long
'Private lngFormat As Long
'Private iconHeightPxls As Single
'Private iconWidthPxls As Single
'Private iconPosLeftPxls As Single
'Private iconCurrentTopPxls As Long
'Private iconCurrentBottomPxls As Single ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
'Private screenHorizontalEdge As Single


Private bDrawn As Boolean
Private savApIMouseX As Long
Private savApIMouseY As Long

'general vars
Private normalDockWidthPxls As Long
'Private expandedDockWidth As Long
Private leftIconSize As Long
Private dockJustEntered As Boolean
Private rdDefaultYPos As Integer
'Private saveStartLeftTwps As Long
'Private saveStartLeftPxls As Long ' .59 DAEB 26/04/2021 frmMain.frm changed to use pixels alone, removed all unnecesary twip conversion



' bounce variables
Private sDBounceStep As Integer ' add to configuration later
Private sDBounceInterval As Integer
Private b1 As Double 'not all used yet
Private b2 As Double
Private B3 As Double
Private b4 As Double
Private b5 As Double
Private b6 As Double
Private b7 As Double
Private b8 As Double
Private b9 As Double
Private B0 As Double

' theme variables
Private rDThemeImage As String
Private rDThemeLeftMargin As Integer
Private rDThemeTopMargin  As Integer
Private rDThemeRightMargin  As Integer
Private rDThemeBottomMargin  As Integer
Private rDThemeOutsideLeftMargin  As Integer
Private rDThemeOutsideTopMargin  As Integer
Private rDThemeOutsideRightMargin  As Integer
Private rDThemeOutsideBottomMargin  As Integer

' Vars for

Private rDSeparatorImage As String
Private rDSeparatorTopMargin As Integer
Private rDSeparatorBottomMargin As Integer

'Private xAxisModifier As Integer ' .57 DAEB 19/04/2021 frmMain.frm modifedAmountToSlide renamed to xAxisModifier for clarity's sake
'Private yAxisModifier As Integer '.nn added for future Y axis animation
Private autoHideMode As String
'Private autoSlideMode As String
Private dockSlidOut As Boolean
Private nMinuteExposeTimerCount As Integer

' .13 DAEB frmMain.frm 27/01/2021 Added system wide keypress support
' .23 DAEB frmMain.frm 08/02/2021 Changed from an array to a single var
Public lPressed As Long '.nn


Private dockZorder As String '.nn
' .58 DAEB 21/04/2021 frmMain.frm added timer and vars to check to see if the system has just emerged from sleep
Private strTimeThen As Date

'' .63 DAEB 29/04/2021 frmMain.frm load a small rotating hourglass image into the collection, used to signify running actions
'Private hourglassimage As String
'Private hourglassTimerCount As Integer

' .63 DAEB 29/04/2021 frmMain.frm load a small rotating hourglass image into the collection, used to signify running actions
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private mouseDownTime As Long

' .84 DAEB 20/07/2021 frmMain.frm Added prevention of the dock returning until the hiding application is no longer running.
Private autoHideProcessName As String
Private soundtoplay As String
Private delayRunTimerCount As Integer

' We initialise all the above vars during the form_initialise phase
Private currentDockHeightPxls As Long

'Private blankClickEvent As Boolean
Private lastPositionRelativeToDock As Boolean

'Private iconGrowthModifier As Integer


'------------------------------------------------------ STARTS
' Private Types for determining whether the app is already DPI aware, most useful when operating within the IDE, stops "already DPI aware " messages.

#If Not WIN64 Then ' compiled using 32bit compiler Then ' VB6 only
    Private Declare Function IsProcessDPIAware Lib "user32.dll" () As Boolean
    
    Private Enum PROCESS_DPI_AWARENESS
        Process_DPI_Unaware = 0
        Process_System_DPI_Aware = 1
        Process_Per_Monitor_DPI_Aware = 2
    End Enum
    
    ' Because False is false, VB6's compiler completely excludes the following declarations. They have no effect on the compiled program.
    ' retained for reference only.
    
    #If False Then
        Dim Process_DPI_Unaware, Process_System_DPI_Aware, Process_Per_Monitor_DPI_Aware
    #End If
    
    ' this sets DPI awareness for the scope of this process, be it the binary or the IDE
    Private Declare Function SetProcessDpiAwareness Lib "shcore.dll" (ByVal Value As PROCESS_DPI_AWARENESS) As Long
#End If

'------------------------------------------------------ ENDS

#If Not WIN64 Then ' compiled using 32bit compiler
    Private Declare Function BitBlt Lib "gdi32" ( _
        ByVal hDestDC As Long, _
        ByVal X As Long, _
        ByVal Y As Long, _
        ByVal nWidth As Long, _
        ByVal nHeight As Long, _
        ByVal hSrcDC As Long, _
        ByVal XSrc As Long, _
        ByVal YSrc As Long, _
        ByVal dwRop As Long _
    ) As Long ' longptr hSrcDC
     
    Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" ( _
        ByVal lpClassName As String, _
        ByVal lpWindowName As String _
    ) As Long ' longptr return value
     
    Private Declare Function GetWindowDC Lib "user32" ( _
        ByVal hWnd As Long _
    ) As Long ' longptr hWnd, return value
     
    Private Declare Function GetWindowRect Lib "user32" ( _
        ByVal hWnd As Long, _
        ByRef lpRect As RECT _
    ) As Long
     
    Private Declare Function ReleaseDC Lib "user32" ( _
        ByVal hWnd As Long, _
        ByVal hDC As Long _
    ) As Long
     
    Private Type RECT
        Left    As Long
        Top     As Long
        Right   As Long
        Bottom  As Long
    End Type
#End If
'------------------------------------------------------ STARTS

' Type defined for testing a time difference used to initiate one of the hand-coded timers
#If Not WIN64 Then ' compiled using 32bit compiler
    Private Type LASTINPUTINFO
        cbSize As Long
        dwTime As Long
    End Type
    
    ' APIs defined for testing a time difference used to initiate one of the hand-coded timers
    'Private Declare Function GetTickCount Lib "kernel32" () As Long
    Private Declare Function GetLastInputInfo Lib "user32" (plii As Any) As Long
#End If
'------------------------------------------------------ ENDS


'------------------------------------------------------ STARTS
'#If (VBA7 = 0) Then
'    Private Enum LongPtr
'        [_]
'    End Enum
'#End If
'#If Win64 Then
'    Private Const NULL_PTR As LongPtr = 0 ' this may glow red but is NOT an error, suitable for 64bit TwinBasic
'    Private Const PTR_SIZE As Long = 8
'#Else
'    Private Const NULL_PTR As Long = 0
'    Private Const PTR_SIZE As Long = 4
'#End If

'Public DBConnection As SQLiteConnection  ' requires the SQLLite project reference VBSQLLite12.DLL

' The next line implements an Interface from an External COM DLL VBSQLite12.dll,
' accepting COM QueryInterface calls for the specified interface ISQLiteProgressHandler
' which is a COM/ActiveX DLL, referenced in project references that refers itself to a raw C DLL, winsqlite3.dll registered in sysWow64 using regsvr32
' The COM object exposes a dispatch interface in its type library.

Implements ISQLiteProgressHandler ' only allowed in classes and forms (classes)
'------------------------------------------------------ ENDS



'---------------------------------------------------------------------------------------
' Procedure : Form_Load
' Author    : beededea
' Date      : 30/01/2023
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub Form_Load()

     'Call initialiseGlobalVars ' we can call this routine from elsewhere whereas we can't easily call Form_Initialize during our program
    
    ' .06 DAEB 03/03/2021 mdlMain.bas  removed the appSystrayTypes feature, no longer needed to access the systray apps
    ' .05 DAEB frmMain.frm 10/02/2021 changes to handle invisible windows that exist in the known apps systray list
    'appSystrayTypes = "GPU-Z|XWidget|Lasso|Open Hardware Monitor|CintaNotes" ' systray apps list, add to the list those apps you find that can be minimised to the systray
    
    '=========================================
    ' program starts!
    '=========================================
    
    ' comment the following function back in only when debugging
    On Error GoTo Form_Load_Error
    
    strTimeThen = Now()
    
    ' Implements an interface to a graphics renderer be it GDI+ or Cairo or another.
    Set gDockRenderer = New cGDIPlusDockRenderer
    'Set gDockRenderer = New cDebugDockRenderer
'    Set gDockRenderer = New cCairoDockRenderer
        
    'if the steamydock process already exists then kill it
    Call testDockRunning
    
    ' set the application to be DPI aware using the 'forbidden' API.
    If IsProcessDPIAware() = False Then Call setDPIAware
    
    ' Clear all the message box "show again" entries in the registry
    Call clearAllMessageBoxRegistryEntries
    
    ' set some variable values ready for operation
    Call setSomeValues
    
    ' set debugging if required
    ' Call toggleDebugging
        
    ' write to the debuglog to log
    debugLog "*****************************"
    debugLog "% SteamyDock program started."
    debugLog "*****************************"
    
    ' checks whether the system is 32bit or 64bit
    sixtyFourBit = Is64bit()
    
    ' extracts all the known drive names using Windows APIs to a useful global var
    Call getAllDriveNames(sAllDrives)
    
    ' check the Windows version
    Call testWindowsVersion(classicThemeCapable)
    
    ' turn off the option to run as administrator
    Call disableAdmin  ' .17 DAEB frmMain.frm 27/01/2021 Moved disabling admin to a separate routine

    ' we check to see if rocketdock is installed in order to know the location of the settings.ini file used by Rocketdock
    'Call checkRocketdockInstallation ' also sets rdAppPath - obsolete, we no longer care if RD is installed
    
    ' check where steamyDock is installed, seems obvious but someone could be running the binary somewhere remote from its default location
    Call checkSteamyDockInstallation ' in any case it sets the sdPathPath

    ' validate all the components are in place for this program to run.
    If fValidateComponents = False Then
        ' at the moment if components are missing we do nothing, just let SD attempt to start,
    End If
    
    ' get the location of the dock's new settings file
    Call locateDockSettingsFiles
                    
    ' check the state of the licence
    Call checkLicenceState
    
    ' backup the database prior to using it.
    Call backupDatabase
    
    ' call the function to connect to or create the database
    Call connectSQLDatabase

    ' read the dock settings from INI
    Call readDockConfiguration
    
    'validate the relevant entries from the settings.ini file in user appdata
    Call validateInputs
    
    ' read the icon properties from random access file, we now use an SQL database - obsolete
    'Call readIconConfiguration
    
    ' set the hotkey toggle to the user's chosen function key
    Call setUserHotKey ' .13 DAEB frmMain.frm 27/01/2021 Added system wide keypress support
    
    ' working here!
    ' no need to determine which monitor we should use, we know this from rdMonitor gleaned from readDockConfiguration above.
    ' monitor validation, despite the value set in config, we need to check again as a monitor may have been disconnected.
    If Val(rDMonitor) + 1 > GetMonitorCount Then
        rDMonitor = "0" 'validate
    End If
        
    ' multi-monitor usage is yet to come
'    If Val(rDMonitor) > 0 Then
'        ' get screen bounds
'        ' position the dock onto the correct monitor using the current monitor left position plus 1
'        getDeviceHdc
'
'        ' set the device (screen) context default to primary monitor
'        If hdcScreen = 0 Then
            hDCScreen = Me.hDC
'        End If
'
'        'CenterFormOnMonitorTwo dock
'    End If
        
    ' check the selected monitor properties and determine the number of twips per pixel for this screen
    Call monitorProperties(dock)
    
    ' resolve VB6 sizing width bug
    Call resolveVB6SizeBug ' requires MonitorProperties to be in place above to assign a value to screenTwipsPerPixelY
    
    'set the main form upon which the dock resides to the size of the whole monitor, has to be done in twips
    Call setMainFormDimensions
    
    ' configuration private numeric vars that are easier to manipulate throughout the program than the string equivalents
    Call setLocalConfigurationVars
    
    ' get the location of the dock's theme settings file
    Call locateThemeSettingsFile
        
    ' read the background theme settings from INI
    Call readThemeConfiguration
    
    ' read the tool settings file and do some things for the first and only time
    Call testFirstRun ' program specific settings do not apply to the dock, left here just in case we need it
    
    ' Initialises GDI Plus
    Call initialiseGDIPStartup
    
    ' Create the Image and Icon dictionaries where the image bitmaps and the icon details will be stored
    Call createIconDictionaryCollections

    ' Resize data arrays and load the icon images into the collections
    Call prepareArraysAndCollections
    
    ' return the dock start point when small
    Call setInitialStartPoint
    
    ' set the initial position of all icons in the collection
    Call setInitialIconPositions
    
    ' sets bmpInfo object to create a bitmap of the whole screen size and get a handle to the Device Context
    Call createGDIStructures
           
    ' briefly display the product splash screen if set to do so
    Call showSplashScreen ' has to be at the end of the start up as we need to read the config file but also so as to not cause a clear outline to appear where the splash screen should be
    
    'creates a bitmap section in memory that applications can write to directly
    If debugflg = 1 Then debugLog "% sub createNewGDIPBitmap" ' the debug needs to be here
    Call createNewGDIPBitmap
        
    ' set autohide characteristics, needs to be exactly here
    Call setAutoHide
    
    ' update the window with the appropriately sized and qualified image
    Call setWindowCharacteristics ' This is the function that actually changes the display, called by animate timers, must also be here
        
    ' set up the timers that check to see if each process is running
    Call setUpProcessTimers
        
    'start non-process related timers
    Call startOtherTimers
    
    ' Checks each target command for validity and sets a flag in an array to place a red X on the icon.
    Call checkTargetCommandValidity
    
    ' set the sound selection for any mouse click
    Call setSounds
    
    ' test debug renderer on startup only WIP
    Call updateDisplayFromIconCollection
    
    ' this form should only be revealed for db maintenance uses.
    'hiddenForm.Show ' keep it hidden, keep it safe...
    
    'add to the initiated ProcessArray
    'Call checkDockProcessesRunning ' trigger a test of running processes in half a second
    'Call checkExplorerRunning
    
    debugLog "******************************"
    debugLog "% SteamyDock startup complete."
    debugLog "******************************"

    On Error GoTo 0
    Exit Sub

Form_Load_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Form_Load of Form dock"
            Resume Next
          End If
    End With
    
End Sub


'---------------------------------------------------------------------------------------
' Procedure : startOtherTimers
' Author    : beededea
' Date      : 19/11/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub startOtherTimers()

    On Error GoTo startOtherTimers_Error

    ' start the screen resolution change timer
    ScreenResolutionTimer.Enabled = True
    
    'start the timer that changes the background wallpaper
    wallpaperTimer.Enabled = True
    
    On Error GoTo 0
    Exit Sub

startOtherTimers_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure startOtherTimers of Form dock"

End Sub
'---------------------------------------------------------------------------------------
' Procedure : setInitialIconPositions
' Author    : beededea
' Date      : 04/11/2026
' Purpose   : called on startup
'---------------------------------------------------------------------------------------
'
Private Sub setInitialIconPositions()

    Dim useloop As Integer
    
    On Error GoTo setInitialIconPositions_Error
    
    ' dockDrawingYPositionPxls is set within setInitialStartPoint as is leftMostIconXPositionPxls
    
    If sDockIcons Is Nothing Then Exit Sub
    If sDockIcons.Count = 0 Then Exit Sub
    
    For useloop = 1 To sDockIcons.Count
        
        If dockPosition = vbBottom Then
            sDockIcons(useloop).Y = dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
        End If
        
        If dockPosition = vbtop Then
            ' NOTE: everything is inverted...
            sDockIcons(useloop).Y = dockDrawingYPositionPxls
        End If
        
        If useloop = 1 Then
            sDockIcons(useloop).X = leftMostIconXPositionPxls
        Else
            sDockIcons(useloop).X = sDockIcons(useloop - 1).X + sDockIcons(useloop - 1).Width
        End If
        
        sDockIcons(useloop).Height = iconSizeSmallPxls
        sDockIcons(useloop).Width = iconSizeSmallPxls
        
    Next useloop

    On Error GoTo 0
    Exit Sub

setInitialIconPositions_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure setInitialIconPositions of Form dock"

End Sub

'---------------------------------------------------------------------------------------
' Procedure : connectSQLDatabase
' Author    : beededea
' Date      : 07/12/2025
' Purpose   : test connection to DB exists, if not then connect or create.
'---------------------------------------------------------------------------------------
'
Private Sub connectSQLDatabase()
    On Error GoTo connectSQLDatabase_Error
    
        ' call the function to connect to or create the database
        Call connectDatabase

        ' Registers the progress handler callback
'        With DBConnection
'            .SetProgressHandler me
'        End With

    On Error GoTo 0
    Exit Sub

connectSQLDatabase_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure connectSQLDatabase of Form dock"

End Sub

'---------------------------------------------------------------------------------------
' Procedure : ISQLiteProgressHandler_Callback
' Author    : jbPro
' Date      : 24/11/2025
' Purpose   : The SetProgressHandler method (which registers this callback) has a default value of 100 for the
'             number of virtual machine instructions that are evaluated between successive invocations of this callback.
'             This means that this callback is never invoked for very short running SQL statements.
'
'             Any running SQL operation will be interrupted if the cancel parameter is set to true.
'             This can be used to implement a "cancel" button on a GUI progress dialog box.
'
'---------------------------------------------------------------------------------------
'
Public Sub ISQLiteProgressHandler_Callback(Cancel As Boolean)

    On Error GoTo ISQLiteProgressHandler_Callback_Error

    DoEvents

    On Error GoTo 0
    Exit Sub

ISQLiteProgressHandler_Callback_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure ISQLiteProgressHandler_Callback of Form dock"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : Form_MouseDown
' Author    : beededea
' Date      : 01/05/2021
' Purpose   : We handle the mouse events during mouseUp, we only set some states here
'---------------------------------------------------------------------------------------
'
Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)

    On Error GoTo Form_MouseDown_Error
    
    ' cause the clicked icon to disappear for 20ms or less
    ' start a timer that runs and puts the current icon back to the correct filename when the timer ends, using an indicator flag
    blankClickEvent = True
    clickBlankTimer.Enabled = True
    
    ' .65 DAEB 30/04/2021 frmMain.frm Added mouseDown event to capture the time of first press and code to simulate a drag and drop of an icon from the dock
    dragFromDockOperating = False
    mouseDownTime = GetTickCount 'we do not use TimeValue(Now) as it does not count milliseconds
    
    ' .75 DAEB 12/05/2021 frmMain.frm Changed Form_MouseMove to act as the correct event to a drag and drop operating from the dock
    selectedIconIndex = IconIndex ' this is the icon we will be bouncing
        
    'clicking on the 'blank' icons at the beginning and the end
    If selectedIconIndex = 0 Then Exit Sub
    If selectedIconIndex = rdIconUpperBound Then Exit Sub
    
    'dragImageToDisplayKey = dictionaryLocationArray(selectedIconIndex) & "ResizedImg" & LTrim$(Str$(iconSizeLargePxls))
    
    dragImageToDisplayKey = selectedIconIndex
    
'    dock.animateTimer.Enabled = False
'    dock.tmrInsideDockTester.Enabled = False

    On Error GoTo 0
    Exit Sub

Form_MouseDown_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Form_MouseDown of Form dock"
End Sub

' .75 DAEB 12/05/2021 frmMain.frm Changed Form_MouseMove to act as the correct event to measure a drag and drop operating from the dock
'---------------------------------------------------------------------------------------
' Procedure : Form_MouseMove
' Author    : beededea
' Date      : 12/05/2021
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim timeDiff As Long: timeDiff = 0
    Dim tickCount As Long: tickCount = 0
    
    On Error GoTo Form_MouseMove_Error

    If mouseDownTime = 0 Then Exit Sub
        
    'clicking on the 'blank' icons at the beginning and the end
    If selectedIconIndex = 0 Then Exit Sub
    If selectedIconIndex = rdIconUpperBound Then Exit Sub

    ' calculates the time since the mouseDown and if no mouseup within 1/4 of a second assume it is a drag from the dock
    If mouseDownTime <> 0 Then ' time since the mouseDown event occurred
            tickCount = GetTickCount
            timeDiff = tickCount - mouseDownTime
            If Val(rDLockIcons) = 0 And timeDiff > 250 Then
                mouseDownTime = 0 ' reset
                dragFromDockOperating = True
                dragToDockOperating = True
                hourGlassTimer.Enabled = True
            End If
        End If

    On Error GoTo 0
    Exit Sub

Form_MouseMove_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Form_MouseMove of Form dock"

End Sub





    
' .13 DAEB frmMain.frm 27/01/2021 Added system wide keypress support
'---------------------------------------------------------------------------------------
'Procedure:   setUserHotKey
'Author:      beededea
' Date      : 26/01/2021
' Purpose   : using the user's choice, set the default keypress to work system wide
'---------------------------------------------------------------------------------------
'
Private Sub setUserHotKey()
   
    Dim theKey As Long: theKey = 0
    Dim primaryKey As Long: primaryKey = 0
    
    On Error GoTo setUserHotKey_Error
   
    If debugflg = 1 Then debugLog "% sub setUserHotKey"

    ' check to see whether the program is running within the IDE - if so disable system key hooks that capture F key by default
    ' if the program is run in the IDE (Debug mode) with the system wide key hook operative, the IDE will crash shortly afterward
    If Not InIde Then
        ' .23 DAEB frmMain.frm 08/02/2021 Changed from an array to a single var
        
        If InStr(rDHotKeyToggle, "F1") Then theKey = vbKeyF1
        If InStr(rDHotKeyToggle, "F2") Then theKey = vbKeyF2
        If InStr(rDHotKeyToggle, "F3") Then theKey = vbKeyF3
        If InStr(rDHotKeyToggle, "F4") Then theKey = vbKeyF4
        If InStr(rDHotKeyToggle, "F5") Then theKey = vbKeyF5
        If InStr(rDHotKeyToggle, "F6") Then theKey = vbKeyF6
        If InStr(rDHotKeyToggle, "F7") Then theKey = vbKeyF7
        If InStr(rDHotKeyToggle, "F8") Then theKey = vbKeyF8
        If InStr(rDHotKeyToggle, "F9") Then theKey = vbKeyF9
        If InStr(rDHotKeyToggle, "F10") Then theKey = vbKeyF10
        If InStr(rDHotKeyToggle, "F11") Then theKey = vbKeyF11
        If InStr(rDHotKeyToggle, "F12") Then theKey = vbKeyF12
        
        If InStr(rDHotKeyToggle, "Ctrl+") Then primaryKey = MOD_CONTROL
        If InStr(rDHotKeyToggle, "Alt+") Then primaryKey = MOD_ALT
        If InStr(rDHotKeyToggle, "Shift+") Then primaryKey = MOD_SHIFT
                
        If InStr(rDHotKeyToggle, "Unused") Then primaryKey = 0
        If rDHotKeyToggle = "Disabled" Then lHotKey = 0
        
        lHotKey = SetHotKey(primaryKey, theKey)
        
    End If
   On Error GoTo 0
   Exit Sub

setUserHotKey_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure setUserHotKey of Form dock"
    End Sub
' .13 DAEB frmMain.frm 27/01/2021 Added system wide keypress support

    

'---------------------------------------------------------------------------------------
' Procedure : showSplashScreen
' Author    : beededea
' Date      : 01/09/2020
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub showSplashScreen()
   On Error GoTo showSplashScreen_Error
   
    If debugflg = 1 Then debugLog "% sub showSplashScreen"

    If sDSplashStatus = "1" Then
        splashForm.splashTimer.Enabled = True

        splashForm.Show
        splashForm.chkSplashDisable.Value = 0
    Else
        splashForm.Hide
    End If


   On Error GoTo 0
   Exit Sub

showSplashScreen_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure showSplashScreen of Form dock"

End Sub



'---------------------------------------------------------------------------------------
' Procedure : Form_MouseUp
' Author    : beededea
' Date      : 07/04/2020
' Purpose   : this is the equivalent of an icon MouseUp event, a click anywhere on the form
'---------------------------------------------------------------------------------------
'
Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)

   On Error GoTo Form_MouseUp_Error

    Call fMouseUp(Button) ' occasionally we want to be able to trigger this manually and you can't call a Form_MouseUp

   On Error GoTo 0
   Exit Sub

Form_MouseUp_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Form_MouseUp of Form dock"
End Sub



'---------------------------------------------------------------------------------------
' Procedure : fMouseUp
' Author    : beededea
' Date      : 11/04/2020
' Purpose   : you cannot directly call a VB6 form mouseUp event from anywhere else so this is the equivalent that is called by the
'             Form_MouseUp event and we can also call fMouseUp as and when we require.
'---------------------------------------------------------------------------------------
' the mouse up event handles the left button click event and the right click menu activation. It also identifies a drag to or
' from the dock. Identifying a drag from the dock cannot be done in a traditional manner as we are not dropping it onto
' any traditional VB6 control. So a drag over or drop can never be captured. Instead, if we measure the time between mousedown
' and mouse up then we have an indication of a drag from the dock in progress. A workaround.


Public Sub fMouseUp(Button As Integer)
   
    On Error GoTo fMouseUp_Error

    Dim thisFilename As String: thisFilename = vbNullString
    Dim sourceIconIndex As Integer: sourceIconIndex = 0
    Dim targetIconIndex As Integer: targetIconIndex = 0
    Dim allowElevated As Boolean: allowElevated = False
    Dim suffix As String: suffix = vbNullString
    
    Dim sFilename As String
    Dim sFileName2 As String
    Dim sTitle  As String
    Dim sCommand  As String
    Dim sArguments  As String
    Dim sWorkingDirectory  As String
    Dim sShowCmd  As String
    Dim sOpenRunning  As String
    Dim sRunElevated  As String
    Dim sIsSeparator  As String
    Dim sUseContext  As String
    Dim sDockletFile  As String
    Dim sUseDialog  As String
    Dim sUseDialogAfter  As String
    Dim sQuickLaunch  As String
    Dim sAutoHideDock  As String
    Dim sSecondApp  As String
    Dim sRunSecondAppBeforehand  As String
    Dim sAppToTerminate As String
    Dim sDisabled  As String
    
    Dim thiskey As String
    
    ' Dim stringKeyValue As String
    
    ' stringKeyValue =  CStr(selectedIconIndex)
       
    'clicking on the 'blank' icons at the beginning and the end
    If selectedIconIndex = 0 Then Exit Sub
    If selectedIconIndex = rdIconUpperBound Then Exit Sub
            
    mouseDownTime = 0
      
    '.76 DAEB 12/05/2021 frmMain.frm Moved from the runtimer as some of the data is required before the run begins
    'Call readIconParamsFromDb(selectedIconIndex) ' this will be removeable when we replace the sParams with references to the sdockIcons Collection
    
    ' retain the sVariables as local - useful
    
    sFilename = sDockIcons(selectedIconIndex).FileName
    sFileName2 = sDockIcons(selectedIconIndex).FileName2
    sTitle = sDockIcons(selectedIconIndex).Title
    sCommand = sDockIcons(selectedIconIndex).Command
    sArguments = sDockIcons(selectedIconIndex).Arguments
    sWorkingDirectory = sDockIcons(selectedIconIndex).WorkingDirectory
    sShowCmd = sDockIcons(selectedIconIndex).ShowCmd
    sOpenRunning = sDockIcons(selectedIconIndex).OpenRunning
    sIsSeparator = sDockIcons(selectedIconIndex).IsSeparator
    sUseContext = sDockIcons(selectedIconIndex).UseContext
    sDockletFile = sDockIcons(selectedIconIndex).DockletFile   ' error ?"
    sUseDialog = sDockIcons(selectedIconIndex).UseDialog
    sUseDialogAfter = sDockIcons(selectedIconIndex).UseDialogAfter
    sQuickLaunch = sDockIcons(selectedIconIndex).QuickLaunch
    sAutoHideDock = sDockIcons(selectedIconIndex).AutoHideDock
    sSecondApp = sDockIcons(selectedIconIndex).SecondApp
    sRunElevated = sDockIcons(selectedIconIndex).RunElevated
    sRunSecondAppBeforehand = sDockIcons(selectedIconIndex).RunSecondAppBeforehand
    sAppToTerminate = sDockIcons(selectedIconIndex).AppToTerminate
    sDisabled = sDockIcons(selectedIconIndex).Disabled
    
    If dragToDockOperating = True Then
        hourGlassTimer.Enabled = False
        dragToDockOperating = False
    End If
    
    If Button = 2 Then 'right click to display a menu

        dragFromDockOperating = False
        
        If dragToDockOperating = True Then
            hourGlassTimer.Enabled = False ' .63 DAEB 29/04/2021 frmMain.frm load a small rotating hourglass image into the collection, used to signify running actions
        Else
            animateTimer.Enabled = False ' stops the animation
            tmrInsideDockTester.Enabled = False ' stops the assessment of the mouse position
        End If
            
        ' now alter the menu options to suit the icon type/status that we are encountering
            
        If sDisabled <> "1" Then
            menuForm.mnuDisableIcon.Caption = "Disable This Icon"
            menuForm.mnuDisableIcon.Checked = False
        Else
            menuForm.mnuDisableIcon.Caption = "Re-enable This Icon"
            menuForm.mnuDisableIcon.Checked = True
        End If
        
        ' if the command does not have a suffix (folder) then do not allow it to run elevated
        suffix = LCase(ExtractSuffixWithDot(sCommand))
        If suffix = vbNullString Then ' NOTE: searching for a null string in any string returns a non-zero FOUND value! This handles it
            allowElevated = False
        Else
            If InStr(".exe|.bat|.msc|.cpl|.lnk", suffix) <> 0 Or InStr(sCommand, "::{") > 0 Then
                allowElevated = True
            Else
                allowElevated = False
            End If
        End If
              
        ' check the current process is running by looking into the array that contains a list of running processes using selectedIconIndex
        
        ' the item is NOT running
        If sDockIcons(selectedIconIndex).ProcessRunning = "False" And sDockIcons(selectedIconIndex).ExplorerRunning = "False" Then
            
            forceRunNewAppFlag = False

            menuForm.mnuCloseApp.Visible = False
            
            'running elevated  so allow more menu options, note: explorer windows cannot run elevated
            If sRunElevated = "1" And allowElevated = True Then
                menuForm.mnuRunApp.Visible = True
                menuForm.mnuRunApp.Caption = "Run this App (elevated)"
                menuForm.mnuAdmin.Visible = False
                menuForm.mnuRunNewApp.Visible = False
                menuForm.mnuRunNewAppAsAdmin.Visible = False
            Else
                menuForm.mnuRunApp.Visible = True
                menuForm.mnuRunApp.Caption = "Run this App"
                menuForm.mnuRunNewApp.Visible = False
                menuForm.mnuRunNewAppAsAdmin.Visible = False
            End If
            
            If isExplorerItem(sCommand) = True Then
                menuForm.mnuRunApp.Caption = "Run this Explorer window"
            Else
                If allowElevated = True Then
                    menuForm.mnuAdmin.Visible = True
                Else
                    menuForm.mnuAdmin.Visible = False
                End If
            End If
            menuForm.mnuBlank5.Visible = False
            menuForm.mnuFocusApp.Visible = False
            menuForm.mnuBackApp.Visible = False
            
        Else ' the item IS already running
            
            ' if the process is marked as running then enable the menu options
            menuForm.mnuCloseApp.Visible = True
            menuForm.mnuRunApp.Caption = "Switch to this App"
            menuForm.mnuCloseApp.Caption = "Close Running Instances of this app"
            menuForm.mnuRunNewApp.Visible = True
            
            'running elevated so allow more menu options, note: explorer windows cannot run elevated
            If sRunElevated = "1" And allowElevated = True And sDockIcons(selectedIconIndex).ExplorerRunning = "False" Then
                menuForm.mnuAdmin.Visible = False
                menuForm.mnuRunNewApp.Visible = True
                menuForm.mnuRunNewAppAsAdmin.Visible = True
            End If
            
            ' if the item is an explorer window then remove the option to run another, windows always opens the existing explorer window
            If sDockIcons(selectedIconIndex).ExplorerRunning = "True" Then 'this will be a boolean later
                menuForm.mnuBlank5.Visible = False
                menuForm.mnuFocusApp.Visible = False
                menuForm.mnuBackApp.Visible = False
                menuForm.mnuRunApp.Visible = True
                menuForm.mnuRunApp.Caption = "Switch to this Explorer window"
                menuForm.mnuCloseApp.Caption = "Close this Explorer Window"
                menuForm.mnuAdmin.Visible = False
                menuForm.mnuRunNewApp.Visible = False
                menuForm.mnuRunNewAppAsAdmin.Visible = False
            Else
                menuForm.mnuBlank5.Visible = True
                menuForm.mnuFocusApp.Visible = True
                menuForm.mnuBackApp.Visible = True
            End If
        End If
        
        PopupMenu menuForm.mnuMainMenu, vbPopupMenuRightButton
        'the popupmenu event returns here and re-enables the mouse response and animation timers
        
        If hideDockForNMinutes = False Then ' re-enable timers only when the dock is operating normally and not when instructed to hide
            animateTimer.Enabled = True
            tmrInsideDockTester.Enabled = True
        End If
        
        usedMenuFlag = True ' essential
        
    Else  'any normal left button click
                
        ' .79 DAEB 21/05/2021 frmMain.frm Disable any currently active bounce up or down
        bounceCounter = 0
        bounceUpTimer.Enabled = False
        bounceDownTimer.Enabled = False
    
        ' identify drag from the dock cannot be done in a traditional manner as we are not dropping it onto anything, so a drag
        ' over or drop is not initiated. Instead if we measure the time between mousedown and mouse up then we have an indication of a drag from the dock
        
        ' .75 DAEB 12/05/2021 frmMain.frm Changed Form_MouseMove to act as the correct event to a drag and drop operating from the dock
        If dragFromDockOperating = True Then
            If insideDockFlg = False Then
                Call deleteThisIcon
                Exit Sub
            End If
               
            ' at this point we drop an icon from one part of the dock to another
            If insideDockFlg = True Then 'allow a MouseUp to capture a drag from one part of the dock to another
                dragFromDockOperating = False
                dragInsideDockOperating = True 'check for dragInsideDockOperating
                If selectedIconIndex <> IconIndex Then ' cannot drop onto itself
                    ' we read the source icon details
                    sourceIconIndex = selectedIconIndex
                    targetIconIndex = IconIndex
                    
                    selectedIconIndex = targetIconIndex ' reset the selectedIconIndex
                    thisFilename = sFilename
                    
                    thiskey = insertNewIconElementIntoCollection(thisFilename, sTitle, sCommand, sArguments, sWorkingDirectory, sShowCmd, sOpenRunning, sIsSeparator, sDockletFile, sUseContext, sUseDialog, sUseDialogAfter, sQuickLaunch, sDisabled)
                    Call menuForm.addImageToCollectionAndCheckForRunningProcess(thisFilename, sTitle, thiskey)
                    
                    'delete the selected icon at its old location
                    If sourceIconIndex < targetIconIndex Then
                        selectedIconIndex = sourceIconIndex
                    Else
                        selectedIconIndex = sourceIconIndex + 1
                    End If
                    Call deleteThisIcon
                                    
                Else
                    If Val(rDHoverFX) = 1 Then Call selectBubbleType(3) ' select drawSmallStaticIcons redraw the icons if dragged to the same position
                End If

                ' we use the existing "add an icon" or icon deletion code to move the icon collection to a new temporary dock and write the new details there and then back again to the icon collection
                ' inserting as we go, the icon in its new position and not in its old
                
                Exit Sub
            End If
        End If

        ' check the current process is running by looking into the array that contains a list of running processes using selectedIconIndex
        If sDockIcons(selectedIconIndex).ProcessRunning = "False" Then
            ' it would be nice to lock the x axis during the bounce animation
            If userLevel <> "runas" Then userLevel = "open"
                        
            ' the runCommand is called from within the bounceDownTimer, itself called by the bounceUpTimer
            bounceUpTimer.Enabled = True
        Else
            ' the runCommand is called directly when the app is already running to avoid delay, no bounce
            If userLevel <> "runas" Then userLevel = "open"
            Call runCommand("run", "") ' added new parameter to allow override .68
        End If
        
        If fFExists(soundtoplay) And rDSoundSelection <> "0" Then
            PlaySound soundtoplay, ByVal 0&, SND_FILENAME Or SND_ASYNC
        End If
              
    End If

   On Error GoTo 0
   Exit Sub

fMouseUp_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure fMouseUp of Form dock"

End Sub

'---------------------------------------------------------------------------------------
' Procedure : isExplorerItem
' Author    : beededea
' Date      : 21/05/2025
' Purpose   : test for an explorer item in the dock, does not check whether running
'---------------------------------------------------------------------------------------
'
Private Function isExplorerItem(ByVal thisCommand As String) As Boolean

    ' take the target
    ' test it is an existing file, if it is a file then it is not a folder
    ' test it is a folder, if it is a folder tehn it is an explorer entry
    
    
   On Error GoTo isExplorerItem_Error
   
    If fFExists(thisCommand) Then
        isExplorerItem = False
        Exit Function
    End If
   
    If fDirExists(thisCommand) Then
        isExplorerItem = True
    End If
    

   On Error GoTo 0
   Exit Function

isExplorerItem_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure isExplorerItem of Form dock"
End Function


'---------------------------------------------------------------------------------------
' Procedure : Form_OLEDragDrop
' Author    : beededea
' Date      : 15/04/2020
' Purpose   : Handles drag and drop into the dock from Windows apps, only file types accepted. If an image, drops it straight onto the dock.
'             If it is a binary then we use code to try to extract the embededded icons using privateExtractIcons API
'             especially when the icon is a bigger one, if it is only a low resolution icon then we give it an icon based upon its suffix.
'             direct from the icon collection.
'             If it is a special binary, msc, cpl then it is given an icon from the collection
'             If it is a shortcut we have some code to investigate the shortcut for the link details
'
'             I have made the decision not to use the embedded icons by default as for the majority of
'             Win o/ses before 10 the embedded icons are low resolution and puny. Instead we use document types from the collection.
'             This IS STEAMYDOCK!
'---------------------------------------------------------------------------------------
    'The Format numbers used in the OLE DragDrop data structure, are:
    'Text = 1 (vbCFText)
    'Bitmap = 2 (vbCFBitmap)
    'Metafile = 3
    'Emetafile = 14
    'DIB = 8
    'Palette = 9
    'Files = 15 (vbCFFiles)
    'RTF = -16639
    '
Private Sub Form_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single)
   
    Dim suffix As String: suffix = vbNullString
    Dim FileName As String: FileName = vbNullString
    Dim IconImage As String: IconImage = vbNullString
    Dim iconTitle As String: iconTitle = vbNullString
    Dim iconFilename As String: iconFilename = vbNullString
    Dim thiskey As String
    Dim iconCommand As String: iconCommand = vbNullString
    Dim iconArguments As String: iconArguments = vbNullString
    Dim iconWorkingDirectory As String: iconWorkingDirectory = vbNullString
    Dim answer As VbMsgBoxResult: answer = vbNo
    Dim nName As String: nName = vbNullString
    Dim npath As String: npath = vbNullString
    Dim ndesc As String: ndesc = vbNullString
    Dim nwork As String: nwork = vbNullString
    Dim nargs As String: nargs = vbNullString
    Dim thisShortcut As Link
    'dim bSuccess As Boolean: bSuccess = False
    Dim sJustTheFilename As String: sJustTheFilename = vbNullString

    On Error GoTo Form_OLEDragDrop_Error
    
    ' if the dock is not the bottom layer then pop up a message box
    ' ie. don't pop it up if layered underneath everything as no-one will see the msgbox
    If rDLockIcons = 1 And (rDzOrderMode = "0" Or rDzOrderMode = "1") Then
        ' .43 DAEB 01/04/2021 frmMain.frm Replaced the modal msgbox with the non-modal form
        MessageBox Me.hWnd, "Sorry, the dock is currently locked, so drag and drop is disabled!", "SteamyDock Confirmation Message", vbOKOnly + vbExclamation
        '        MsgBox "Sorry, the dock is currently locked, so drag and drop is disabled!"
        Exit Sub
    End If
    
    IconImage = vbNullString
    iconTitle = vbNullString
    iconArguments = vbNullString
    iconWorkingDirectory = vbNullString
        
    selectedIconIndex = IconIndex ' this is the icon we will be bouncing
    
    ' if there is more than one file dropped reject the drop
    ' if the dock is not the bottom layer then pop up a message box
    ' ie. don't pop it up if layered underneath everything as no-one will see the msgbox
    If Data.Files.Count > 1 And (rDzOrderMode = "0" Or rDzOrderMode = "1") Then
       ' .43 DAEB 01/04/2021 frmMain.frm Replaced the modal msgbox with the non-modal form
        MessageBox Me.hWnd, "Sorry, can only accept one icon drop at a time, you have dropped " & Data.Files.Count, "SteamyDock Confirmation Message", vbOKOnly + vbExclamation
        '        MsgBox "Sorry, can only accept one icon drop at a time, you have dropped " & Data.Files.count
        Exit Sub
    End If
    
    If Data.GetFormat(vbCFFiles) Then
        ' if it is of type 'file' then determine what to do, I have specific catch-alls and
        ' sections for each, just in case any specific tasks are required for each type.
        ' this could all be removed later as the actions seem more or less the same for each.
        
        ' Data.Files.Item
    
        iconTitle = Data.Files(1) ' set the title for all types
        iconCommand = Data.Files(1) ' set the command for all types
        
        ' is it a folder, does the folder exist
        If fDirExists(iconTitle) Then
            iconFilename = sdAppPath & "\iconSettings\my collection\steampunk icons MKVI" & "\document-dir.png"
            If fFExists(iconFilename) Then
                IconImage = iconFilename
            End If
        Else ' otherwise it is a file
    
              suffix = LCase(ExtractSuffixWithDot(Data.Files(1)))
              If InStr(1, ".exe,.bat,.msc,.cpl,.lnk", suffix) <> 0 Then
                  
                    Effect = vbDropEffectCopy
                  
                    ' take the filename, extract just the filename body minus the suffix
                    sJustTheFilename = mID(iconTitle, InStrRev(iconTitle, "\") + 1, Len(iconTitle))
                    sJustTheFilename = ExtractFilenameWithoutSuffix(sJustTheFilename)
                    iconTitle = sJustTheFilename
                 
                    'if an exe or DLL is dragged and dropped onto RD it is given an id, that it appends to the binary name after an additional "?"
                    ' that ? signifies what? Well, possibly it is the handle of the embedded icon only added the one time, so that when the binary is read in the future the handle is already there
                    ' and that can be used to populate image array? Untested.
                    ' in this case we just need to note the exe and then query the binary for an embedded icon handle and compare it to the id that RD has given it.
                    ' if it is the same then we can perhaps simulate the same.
                    ' RD can handle DLLs that have code that create a rocketdock add-in, Steamydock does not have that capability so we do not allow DLLs
                    
                    If suffix = ".exe" Then
                      ' dig into the EXE to determine the icon to use using privateExtractIcon
                      If rDRetainIcons = "1" Then
                          iconFilename = fExtractEmbeddedPNGFromEXE(iconCommand, hiddenForm.hiddenPicbox, iconSizeSmallPxls, True)
                      Else
                          ' as an alternative, we have a list of apps that we can match the shortcut name against, it exists in an external comma
                          ' delimited file. The list has two identification factors that are used to find a match and then we find an
                          ' associated icon to use with a relative path.
                          iconFilename = identifyAppIcons(iconCommand) ' .54 DAEB 19/04/2021 frmMain.frm Added new function to identify an icon to assign to the entry
                      End If
                      
                      If fFExists(iconFilename) Then
                          IconImage = iconFilename
                      Else
                          IconImage = sdAppPath & "\iconSettings\my collection\steampunk icons MKVI" & "\document-EXE.png"
                      End If
                      
                    End If
                  
                  If suffix = ".msc" Then
                      ' if it is a MSC then  give it a SYSTEM type icon (EVENT)
                      
                      ' if there is no icon embedded found then use the default icon
                       ' check the icon exists
                      iconFilename = sdAppPath & "\iconSettings\my collection\steampunk icons MKVI" & "\document-msc.png"
                      If fFExists(iconFilename) Then
                          IconImage = iconFilename
                      End If
                  End If
                  
                  If suffix = ".bat" Then
                      ' if it is a BAT then give it a BATCH type icon (NOTEPAD)
                      
                      ' if there is no icon embedded found then use the default icon
                       ' check the icon exists
                      iconFilename = sdAppPath & "\iconSettings\my collection\steampunk icons MKVI" & "\document-bat.png"
                      If fFExists(iconFilename) Then
                          IconImage = iconFilename
                      End If
                  End If
                  
                  If suffix = ".cpl" Then
                      ' if it is a CPL then give it a SYSTEM type icon (CONSOLE)
                      
                      ' if there is no icon embedded found then use the default icon
                       ' check the icon exists
                      iconFilename = sdAppPath & "\iconSettings\my collection\steampunk icons MKVI" & "\document-cpl.png"
                      If fFExists(iconFilename) Then
                          IconImage = iconFilename
                      End If
                  End If
                  
            '       If it is a shortcut we have some code to investigate the shortcut for the link details
                  If suffix = ".lnk" Then
                        ' if it is a short cut then you can use two methods, the first is currently limited to only
                        ' producing the path alone but it does avoid using the shell method that causes FPs to occur in av tools

                        Call GetShortcutInfo(iconCommand, thisShortcut) ' .54 DAEB 19/04/2021 frmMain.frm Added new function to identify an icon to assign to the entry
                                       
                        iconTitle = getFileNameFromPath(thisShortcut.FileName)
                        If iconTitle = vbNullString Then iconTitle = thisShortcut.WorkingDir
                                                
                        If Not thisShortcut.FileName = vbNullString Then
                            iconCommand = LCase(thisShortcut.FileName)
                        End If
                        iconArguments = thisShortcut.Arguments
                        iconWorkingDirectory = thisShortcut.RelPath
                        
                        ' .55 DAEB 19/04/2021 frmMain.frm Added call to the older function to identify an icon using the shell object
                        'if the icontitle and command are blank then this is user-created link that only provides the relative path
                        ' we try to NEVER run this as an admin elevation mismatch between the dock and dropping process (explorer) can result in a permissions error
                        If iconTitle = vbNullString And Not iconWorkingDirectory = vbNullString Then
                            Call GetShellShortcutInfo(iconCommand, nName, npath, ndesc, nwork, nargs)
                    
                            iconTitle = nName
                            iconCommand = npath
                            iconArguments = nargs
                            iconWorkingDirectory = nwork
                        End If
                       
                      ' .54 DAEB 19/04/2021 frmMain.frm Added new function to identify an icon to assign to the entry
                      
                      ' we do not extract the icon from the shortcut as it will be useless for steamydock
                      ' VB6 not being able to extract and handle a transparent PNG form
                      ' even if it was we have no current method of making a transparent PNG from a bitmap or ICO that
                      ' I can easily transfer to the GDI collection - but I am working on it...
                      ' the vast majority of default icons are far too small for steamydock in any case.
                      ' the result of the above is that there is currently no icon extracted, though that may change.
                      
                      ' instead we have a list of apps that we can match the shortcut name against, it exists in an external comma
                      ' delimited file. The list has two identification factors that are used to find a match and then we find an
                      ' associated icon to use with a relative path.
                      
                      iconFilename = identifyAppIcons(iconCommand)
                       
                      If fFExists(iconFilename) Then
                        IconImage = iconFilename
                      Else
                        IconImage = sdAppPath & "\iconSettings\my collection\steampunk icons MKVI" & "\document-lnk.png"
                      End If
                  End If
            
              ElseIf InStr(1, ".png, .bmp, .gif, .jpg, .jpeg, .ico, .tif, .tiff", suffix) <> 0 Then
                  ' See if this is a file name ending in bmp, gif, jpg, or jpeg or tiff.
                  ' if so use the filename and drop it onto the dock
                  
                  Effect = vbDropEffectCopy
                  
                  IconImage = iconCommand
                  If Not fFExists(IconImage) Then
                      Exit Sub
                  End If
              
              ElseIf InStr(1, ".zip, .7z, .arj, .deb, .pkg, .rar, .rpm, .tar, .gz, .z, .bck", suffix) <> 0 Then
                  
                '    .7z - 7-Zip compressed file
                '    .arj - ARJ compressed file
                '    .deb - Debian software package file
                '    .pkg - Package file
                '    .rar - RAR file
                '    .rpm - Red Hat Package Manager
                '    .tar.gz - Tarball compressed file
                '    .z - Z compressed file
                '    .zip - Zip compressed file
                
                ' See if this is a file name ending in the above
                ' if so use the filename and drop it onto the dock
                  
                Effect = vbDropEffectCopy
                  
                suffix = LCase$(ExtractSuffix(Data.Files(1)))
                IconImage = App.Path & "\my collection\steampunk icons MKVI\document-" & suffix & ".png"
                iconCommand = Data.Files(1)
                If Not fFExists(IconImage) Then
                    IconImage = App.Path & "\my collection\steampunk icons MKVI" & "\document-zip.png"
                End If
                
                If Not fFExists(IconImage) Then
                    Exit Sub
                End If
            
                      
              Else ' does not match any given type so see if we have an icon in the collection ready for it.
              
                  ' take the suffix and find a file in the collection that matches
                  ' if the file exists then add it to the menu
                  ' otherwise just do an empty default icon
                  
                  Effect = vbDropEffectCopy
                  
                  suffix = LCase(ExtractSuffix(Data.Files(1)))
                  IconImage = sdAppPath & "\iconSettings\my collection\steampunk icons MKVI\document-" & suffix & ".png"
                  iconCommand = Data.Files(1)
                  If Not fFExists(IconImage) Then
                      IconImage = App.Path & "\nixietubelargeQ.png"
                  End If
                      
              End If
        End If
        
        ' if no specific image found
        If IconImage = vbNullString Then
            IconImage = App.Path & "\nixietubelargeQ.png"
        End If
        
        If fFExists(IconImage) Then ' last check that the default ? image has not been deleted.
            thiskey = insertNewIconElementIntoCollection(IconImage, iconTitle, iconCommand, iconArguments, iconWorkingDirectory, vbNullString, vbNullString, vbNullString, vbNullString, vbNullString, vbNullString, vbNullString, vbNullString, vbNullString)
            ' .51 DAEB 08/04/2021 frmMain.frm calls mnuIconSettings_Click_Event to start up the icon settings tools and display the properties of the new icon.
            Call menuForm.addImageToCollectionAndCheckForRunningProcess(IconImage, iconTitle, thiskey)
            ' .43 DAEB 01/04/2021 frmMain.frm Replaced the modal msgbox with the non-modal form
             'MessageBox Me.hwnd, iconTitle & " dropped successfully to the dock. ", "SteamyDock Confirmation Message", vbOKOnly + vbExclamation
             '            MsgBox iconTitle & " dropped successfully to the dock. ", vbSystemModal
        Else
            ' .43 DAEB 01/04/2021 frmMain.frm Replaced the modal msgbox with the non-modal form
             'MessageBox Me.hwnd, iconImage & " missing default image, " & App.Path & "\nixietubelargeQ.png" & " drop unsuccessful. ", "SteamyDock Confirmation Message", vbOKOnly + vbExclamation
             '            MsgBox iconImage & " missing default image, " & App.Path & "\nixietubelargeQ.png" & " drop unsuccessful. ", vbSystemModal
        End If
        
        
        'Call menuForm.mnuIconSettings_Click_Event
        
    Else
        ' .43 DAEB 01/04/2021 frmMain.frm Replaced the modal msgbox with the non-modal form
        MessageBox Me.hWnd, " unknown file Object OLE dropped onto SteamyDock.", "SteamyDock Confirmation Message", vbOKOnly + vbExclamation
        'MsgBox " unknown file Object OLE dropped onto SteamyDock."
    End If
    
    dragToDockOperating = False

    On Error GoTo 0
    Exit Sub

Form_OLEDragDrop_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Form_OLEDragDrop of Form dock"

End Sub



'---------------------------------------------------------------------------------------
' Procedure : Form_OLEDragOver
' Author    : beededea
' Date      : 28/01/2021
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub Form_OLEDragOver(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, X As Single, Y As Single, State As Integer)
   On Error GoTo Form_OLEDragOver_Error

    If rDLockIcons = 0 Then
        dragToDockOperating = True
        hourGlassTimer.Enabled = True
    End If

   On Error GoTo 0
   Exit Sub

Form_OLEDragOver_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Form_OLEDragOver of Form dock"
End Sub




Private Sub Form_Unload(Cancel As Integer)
    Call thisFormUnload
End Sub

'Private Sub iconGrowthTimer_Timer()
'    ' starting at a low level we increase a sizeModifier that will allow the icon to grow rather than just appear at full size
'    iconGrowthModifier = iconGrowthModifier - 1
'    If iconGrowthModifier <= 0 Then
'        iconGrowthModifier = iconSizeLargePxls
'        iconGrowthTimer.Enabled = False
'    End If
'End Sub

'---------------------------------------------------------------------------------------
' Procedure : initiatedExplorerTimer
' Author    : beededea
' Date      : 10/07/2020
' Purpose   :
'
' Provides regular checking of only EXPLORER processes initiated by the dock itself, keeping a track of locally initiated explorer windows, finally
' removing the running indicator cog when the explorer window is killed by the user (using the X on the application window or other method).
'
' Explorer windows have to be enumerated differently than just comparing current open folders to existing instances of explorer processes.
' each explorer window has to be enumerated and the associated folder extracted. This also handles folders referenced
' by CLSIDs.

' An array of the same size as the main icon arrays, each dock-initiated explorer item resides in its own numbered location.
' Checking for just a few elements in an array, the empty elements can be bypassed, instead we probe just these few processes for existence.
' This can be carried out much more frequently than the main explorer check timer that occurs only once every 5-65 seconds (user defined)
' when a full explorer check occurs.
'
' If the result of the search is false then the program has completed and the cog can be removed.
' sDockIcons.Item(CStr(useloop)).ExplorerRunning - is the array that determines whether a cog is placed on an explorer icon.
'---------------------------------------------------------------------------------------

Private Sub initiatedExplorerTimer_Timer()

    Dim useloop As Long: useloop = 0
    Dim itIsRunning As Boolean: itIsRunning = False
    ' Dim stringKeyValue As String
    
    On Error GoTo initiatedExplorerTimer_Error
        
    ' if the higher priority ExplorerTimer is running then exit now, the other explorerTimer should run at a less frequent interval but its job is more important as it is
    ' reviewing ALL explorer process to see if they are running or not, this one just looks at a subset and it runs more frequently, it will re-run in a few seconds.
    If gblExplorerTimerRunning = True Then Exit Sub
    
    ' stop this timer for the duration of the run
    initiatedExplorerTimer.Enabled = False

    For useloop = 1 To rdIconUpperBound
        ' stringKeyValue =  CStr(useloop)
        If Not sDockIcons(useloop).InitiatedExplorer = vbNullString Then ' only test populated elements in the array - this makes it potentially quicker than the full explorer loop
            itIsRunning = isExplorerRunning(sDockIcons(useloop).InitiatedExplorer)
            If itIsRunning = False Then
                sDockIcons(useloop).ExplorerRunning = "False" ' the cog array for explorer processes
                sDockIcons(useloop).InitiatedExplorer = vbNullString ' removes the entry from the test array so it isn't caught again
            Else
                itIsRunning = itIsRunning ' it just is
                'sDockIcons(useloop).ExplorerRunning  ="True"
            End If
            bDrawn = False
            If smallDockBeenDrawn = True Then
                If Val(rDHoverFX) = 1 Then Call selectBubbleType(3) ' select drawSmallStaticIcons redraw the icons if dragged to the same position
            End If
        End If
    Next useloop
    
    ' restart this timer now work is done
    Call enableInitiatedExplorerTimer

   On Error GoTo 0
   Exit Sub

initiatedExplorerTimer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure initiatedExplorerTimer of Form dock"

End Sub



'---------------------------------------------------------------------------------------
' Procedure : initiatedProcessTimer
' Author    : beededea
' Date      : 10/07/2020
' Purpose   :
' Provides regular checking of only processes initiated by the dock itself, keeping a track of locally initiated application windows, finally
' removing the running indicator cog when the process/application is killed by the user (using the X on the application window or other method).
'
' An array of the same size as the main icon arrays, each dock-initiated process item resides in its own numbered location.
' Checking for just a few elements in an array, the empty elements can be bypassed, instead we probe just these few processes for existence.
' This can be carried out much more frequently than the main process check timer that occurs only once every 5-65 seconds (user defined)
' when a full process check occurs.
'
' If the result of the search is false then the program has completed and the cog can be removed.
' sDockIcons.Item(stringKeyValue).ProcessRunning - is the array that determines whether a cog is placed on an application icon.
'
'---------------------------------------------------------------------------------------

Private Sub initiatedProcessTimer_Timer()

    Dim useloop As Long: useloop = 0
    Dim itIsRunning As Boolean: itIsRunning = False
    ' Dim stringKeyValue As String

    On Error GoTo initiatedProcessTimer_Error

    ' if the higher priority processTimer is running then exit now, the other processTimer should run at a less frequent interval (5-60secs) but its job is more important as it is
    ' reviewing ALL process to see if they are running or not, this one just looks at a subset and it runs more frequently - and it will re-run in a few seconds.
    If gblProcessTimerRunning = True Then Exit Sub
    
    ' stop this timer for the duration of the run
    initiatedProcessTimer.Enabled = False

    For useloop = 1 To rdIconUpperBound
        ' stringKeyValue =  CStr(useloop)
        If Not sDockIcons(useloop).InitiatedProcess = vbNullString Then
            itIsRunning = CBool(IsRunning(sDockIcons(useloop).InitiatedProcess))
            If itIsRunning = False Then
                sDockIcons(useloop).ProcessRunning = "False" ' remove it from the cog array
                sDockIcons(useloop).InitiatedProcess = vbNullString ' removes the entry from the quick test array so it isn't caught again on the next run
            Else
                'sDockIcons(useloop).ProcessRunning = "True"
                itIsRunning = itIsRunning ' it just is, so do nothing
            End If
            bDrawn = False
            If smallDockBeenDrawn = True Then
                If Val(rDHoverFX) = 1 Then Call selectBubbleType(3) ' select drawSmallStaticIcons redraw the icons if dragged to the same position
            End If
        End If
    Next useloop
    
    ' restart the timer
    Call enableInitiatedProcessTimer

   On Error GoTo 0
   Exit Sub

initiatedProcessTimer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure initiatedProcessTimer of Form dock"

End Sub






'---------------------------------------------------------------------------------------
' Procedure : positionZTimer_Timer
' Author    : beededea
' Date      : 02/03/2021
' Purpose   : .32 DAEB 03/03/2021 frmMain.frm Placing the dock back in the defined z-order
'---------------------------------------------------------------------------------------
'
Private Sub positionZTimer_Timer()
   On Error GoTo positionZTimer_Timer_Error

    If animateTimer.Enabled = True Or animatedIconsRaised = True Or menuForm.Visible = True Then
        Exit Sub
    End If
    
    If dockZorder = "high" Then
        If rDzOrderMode = "0" Then
            SetWindowPos dock.hWnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOSIZE
        ElseIf rDzOrderMode = "1" Then
            SetWindowPos dock.hWnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOSIZE
        ElseIf rDzOrderMode = "2" Then
            SetWindowPos dock.hWnd, HWND_BOTTOM, 0, 0, 0, 0, SWP_NOSIZE
        End If
        dockZorder = "low"
    End If

   On Error GoTo 0
   Exit Sub

positionZTimer_Timer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure positionZTimer_Timer of Form dock"
End Sub

'
'---------------------------------------------------------------------------------------
' Procedure : tmrInsideDockTester (responseTimer)
' Author    : beededea
' Date      : 07/04/2020
' Purpose   : Determines whether the cursor is within the dock area in order to determine whether to turn on the animate timer
'             It determines the position of the mouse using fTestCursorWithinDockYPosition.
'             It also modifies the tmrInsideDockTester interval improving the responsiveness of the dock and making fadeouts smoother.
'
'---------------------------------------------------------------------------------------
'
Private Sub tmrInsideDockTester_Timer()
    
    Dim lngReturn As Long
    
    On Error GoTo tmrInsideDockTester_Error
    
    ' return the mouse position every 4 - 200ms - sufficient
    lngReturn = GetCursorPos(apiMouse)
        
    ' determine the dock upper limit when entering and triggering the main animation
    currentDockHeightPxls = fSetDockUpperHeightLimit()
    
    ' improve the responsiveness of the dock whilst the cursor is within the dock zone by temporarily decreasing the interval
    ' and causing this timer to run more frequently.
    Call tuneResponseTimerInterval
    
    dockYEntrancePoint = fDefineDockYEntrancePoint()
    lastPositionRelativeToDock = gblOutsideDock
    
    ' determines the position of the mouse
    gblOutsideDock = fTestCursorWithinDockYPosition()
    
    ' part of the drag and drop functionality
    insideDockFlg = Not gblOutsideDock
    
    ' the mouse has left the Max icon area, so we stop all animation
    If gblOutsideDock = True And dragFromDockOperating = False Then
        Call stopBounceAnimation
        Exit Sub ' leave the timer loop and do nothing else
    End If
    
     ' dragging from the dock for deletion of an icon
    If (gblOutsideDock = True And dragFromDockOperating = True) Then
        If animateTimer.Enabled = False Then Call startAnimation
        hourGlassTimer.Enabled = False
        dragToDockOperating = False
        Exit Sub
    End If
    
    ' the mouse is now within the icon area or being dragged so start animating and using cpu...
    If insideDockFlg = True Or dragFromDockOperating = True Or dragToDockOperating = True Then
    
        ' this little bit of code reatined for future potential use
'        If lastPositionRelativeToDock = True Then ' we have just entered the dock so start the growth timer
            ' we cannot cause the main icon to grow on first entry to the dock as it must appear the full icon width in order
            ' for the animation to operate, a new animation method will be required, a complete rewrite
            
'            iconGrowthTimer.Enabled = True
'            lastPositionRelativeToDock = False
'        End If
        
        ' this is where we start the animation
        If animateTimer = False Then Call startAnimation
        
        ' show the hourglass on top of the dock item if being dragged within the dock
        If dragFromDockOperating = True Then
            hourGlassTimer.Enabled = True
            dragToDockOperating = True
        End If
    End If
   
   On Error GoTo 0
   Exit Sub

tmrInsideDockTester_Error:

    'MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure tmrInsideDockTester of Form dock"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : IconUnderCursor
' Author    : beededea
' Date      : 06/10/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Function IconUnderCursor(ByVal MouseX As Long, _
                                 ByVal MouseY As Long) As cwMainIcon

    Dim Icon As cwMainIcon

    On Error GoTo IconUnderCursor_Error

    For Each Icon In sDockIcons

        If MouseX >= Icon.X _
        And MouseX < Icon.X + Icon.Width Then
'        And MouseY >= Icon.Y _
'        And MouseY < Icon.Y + Icon.Height Then

            Set IconUnderCursor = Icon
            Exit Function

        End If

    Next Icon

    On Error GoTo 0
    Exit Function

IconUnderCursor_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure IconUnderCursor of Form dock"

End Function

'---------------------------------------------------------------------------------------
' Procedure : fSetDockUpperHeightLimit
' Author    : beededea
' Date      : 19/12/2022
' Purpose   : determine the dock upper limit when entering and triggering the main animation
'---------------------------------------------------------------------------------------
'
Private Function fSetDockUpperHeightLimit() As Long
    Dim dockHeightPxls As Long: dockHeightPxls = 0
    
    On Error GoTo fSetDockUpperHeightLimit_Error
    
    '
    If animatedIconsRaised = True Then
        dockHeightPxls = iconSizeLargePxls + Val(rDvOffset) + rdDefaultYPos
    Else
        dockHeightPxls = iconSizeSmallPxls + Val(rDvOffset) + rdDefaultYPos
    End If
    
    fSetDockUpperHeightLimit = dockHeightPxls

    On Error GoTo 0
    Exit Function

fSetDockUpperHeightLimit_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure fSetDockUpperHeightLimit of Form dock"
            Resume Next
          End If
    End With

End Function

'---------------------------------------------------------------------------------------
' Procedure : tuneResponseTimerInterval
' Author    : beededea
' Date      : 19/12/2022
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub tuneResponseTimerInterval()
    
    ' .18 STARTS DAEB frmMain.frm 31/01/2021 reinstated checks of fade out and slide timers to set a more frequent response timer to improve animation

    If animatedIconsRaised = True Or autoFadeOutTimer.Enabled = True Or autoSlideOutTimer.Enabled = True Then ' logic to test on states needs to be refined
        tmrInsideDockTester.Interval = 4 ' tests the mouse position more regularly, making dock much more responsive and fadeouts smoother
    Else
        tmrInsideDockTester.Interval = 100 ' reduced to 5 times per second
    End If

End Sub

'---------------------------------------------------------------------------------------
' Procedure : defineDockYEntrancePoint
' Author    : beededea
' Date      : 19/12/2022
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Function fDefineDockYEntrancePoint() As Long

    Dim calcEntrance As Long: calcEntrance = 0
    
    ' set the area of the screen that responds to the cursor entering to be only 10 pixels from the bottom of the screen
    ' it does this on a slide out and the instant options only, giving more room to display other apps without the dock interfering
    ' And Val(sDAutoHideType) <> 0a
    
    ' Must be visible.
    'If Not (rDAutoHide = "1" And dockHidden = True) Then
        If dockPosition = vbBottom Then
            calcEntrance = screenHeightPixels - currentDockHeightPxls  ' sets the dock top to normal position
        ElseIf dockPosition = vbtop Then
            calcEntrance = currentDockHeightPxls  ' sets the dock top to normal position
        End If
    'End If
    
    fDefineDockYEntrancePoint = calcEntrance
End Function



'---------------------------------------------------------------------------------------
' Procedure : startHidingDockTimers
' Author    : beededea
' Date      : 19/12/2022
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub startHidingDockTimers()

    On Error GoTo startHidingDockTimers_Error

        If rDAutoHide = "1" Then ' if hidden dynamically restore the opacity when hoverered upon
            If Val(sDAutoHideType) = 0 Then ' fade animation
                If funcBlend32bpp.SourceConstantAlpha < 255 Then ' fade back in
                    autoHideMode = "fadein"
                    autoFadeInTimer.Enabled = True
                    bDrawn = False
                    smallDockBeenDrawn = False ' allows the dock to redraw on the next response cycle
                End If
            ElseIf Val(sDAutoHideType) = 1 Then ' slide animation as per Rocketdock
                ' check whether the dock has been slid out already
                If iconCurrentTopPxls > (screenHeightPixels) Then
                    autoSlideMode = "slidein"
                    autoSlideInTimer.Enabled = True
                    bDrawn = False
                    smallDockBeenDrawn = False ' allows the dock to redraw on the next response cycle
                End If
            ElseIf Val(sDAutoHideType) = 2 Then 'instant invisible
                ' set the opacity of the whole dock, used to display solidly and for instant autohide
                funcBlend32bpp.SourceConstantAlpha = 255 * Val(dockOpacity) / 100
                bDrawn = False
                smallDockBeenDrawn = False ' allows the dock to redraw on the next response cycle
            End If

            'dockHidden = False
        End If

    On Error GoTo 0
    Exit Sub

startHidingDockTimers_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure startHidingDockTimers of Form dock"
            Resume Next
          End If
    End With

End Sub
'---------------------------------------------------------------------------------------
' Procedure : startAnimation
' Author    : beededea
' Date      : 19/12/2022
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub startAnimation()
    On Error GoTo startAnimation_Error

        animatedIconsRaised = True
        dockZorder = "high"
        dockOpacity = Val(rDIconOpacity) ' the default opacity for the icons
        smallDockBeenDrawn = False
        
        animateTimer.Enabled = True
       
        SetWindowPos Me.hWnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOACTIVATE Or SWP_SHOWWINDOW Or SWP_NOMOVE Or SWP_NOSIZE
        
        '.nn Set the cursor to a pointer, if for some reason it has been set to anything other than a normal pointy cursor
        lngCursor = LoadCursor(0, 32512&)
        If (lngCursor > 0) Then SetCursor lngCursor

        Call startHidingDockTimers

    On Error GoTo 0
    Exit Sub

startAnimation_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure startAnimation of Form dock"
            Resume Next
          End If
    End With

End Sub
'---------------------------------------------------------------------------------------
' Procedure : stopBounceAnimation
' Author    : beededea
' Date      : 19/12/2022
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub stopBounceAnimation()
        ' only cancel the running of the animation timer when neither of the two bounce timers are running
        ' this allows the bouncetimers to complete even if the mouse moves out of the dock area.
        ' these timers control the initiation of the chosen application so it is important that they both complete.
    On Error GoTo stopBounceAnimation_Error

        dockJustEntered = True
        dragToDockOperating = False ' stops the middle invisible icon on the sequentialBubbleAnimation routine

        If animatedIconsRaised = False Then
            If smallDockBeenDrawn = False Then ' only draws the dock when it has not yet been drawn
                If Val(rDHoverFX) = 1 Then Call selectBubbleType(3) ' select drawSmallStaticIcons redraw the icons if dragged to the same position
            End If
            If animateTimer.Enabled = True Then
                
                If bounceUpTimer.Enabled = False Or bounceDownTimer.Enabled = False Then ' .80 DAEB 28/05/2021 frmMain.frm Keep the animateTimer and therefore the bounceTimers operating in order to run the chosen app.
                    animateTimer.Enabled = False ' stops the cpu costly animation timer
                End If
            End If
        Else ' if it was true
            animatedIconsRaised = False
            dockLoweredTime = TimeValue(Now)
        End If

    On Error GoTo 0
    Exit Sub

stopBounceAnimation_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure stopBounceAnimation of Form dock"
            Resume Next
          End If
    End With
End Sub
'---------------------------------------------------------------------------------------
' Procedure : animateTimer
' Author    : beededea
' Date      : 07/04/2020
' Purpose   :   this is the X millisecond timer that does the animation for the dock icons
'               determines if and where exactly the mouse is in the < horizontal > icon hover area and determines the icon index
'               clears the whole previously drawn image section
'               calls the chosen animation method which animates
'---------------------------------------------------------------------------------------
'
Private Sub animateTimer_Timer()
    Dim showsmall As Boolean: showsmall = False
    Dim useloop As Integer: useloop = 0
    Dim thiskey As String: thiskey = vbNullString
    Dim textWidth As Integer: textWidth = 0
    'Dim insideIcon As Boolean: insideIcon = False
    Dim HitIcon As cwMainIcon
'    Dim a As String
    
    On Error GoTo animateTimer_Error
    
    If stopAnimating = True Then
        'Debug.Print "stopAnimating " & stopAnimating
        Exit Sub
    End If
                    
    ' if the bounce or fade timer are running cause animation to continue even if the mouse is stationary.
    If bounceUpTimer.Enabled = True Or bounceDownTimer.Enabled = True Or hourGlassTimer.Enabled = True Or autoFadeOutTimer.Enabled = True Or autoFadeInTimer.Enabled = True Or autoSlideOutTimer.Enabled = True Or autoSlideInTimer.Enabled = True Then ' .nn Changed or added as part of the drag and drop functionality
        ' carry on as usual and animate when any animation timers are running
    Else ' we are only interested in analysing if there is any Y axis movement
                
        ' however, if the animate timers are not running and the cursor position is static then do no animation - just exit, saving CPU '
        'If savApIMouseX = apiMouse.x And savApIMouseY = apiMouse.y Then
            animateTimer.Enabled = False
            tmrInsideDockTester.Enabled = True
'            Exit Sub             ' if the timer that does the bouncing is running then we need to animate even if the mouse is stationary...
        'End If
        If savApIMouseX = apiMouse.X And savApIMouseY <> apiMouse.Y Then Exit Sub ' if moving in the x axis but not in the y axis we also exit
    End If

    savApIMouseY = apiMouse.Y
    savApIMouseX = apiMouse.X
    
    showsmall = True
    bDrawn = False
    expandedDockWidth = 0
    
    
' * new method that determines if and where exactly the mouse is in the < horizontal > icon hover area, uses 16-19%

    Set HitIcon = IconUnderCursor(apiMouse.X, apiMouse.Y)

    If Not HitIcon Is Nothing Then
        ' determines the icon index, ie. which icon is clicked upon
        'a = HitIcon.Title 'identifies it for debugging
        IconIndex = HitIcon.IconIndex
        iconXOffset = apiMouse.X - sDockIcons(IconIndex).X

        'Debug.Print "HitIcon = " & IconIndex
    End If


' * old method for determining the position of the mouse and which icon is clicked using arrays to hold the icon positions is retained for reference and speed testing
    
    ' determines if and where exactly the mouse is in the < horizontal > icon hover area old method
'    For useloop = iconArrayLowerBound To rdIconUpperBound
'        'insideDock = apiMouse.X >= leftMostIconXPositionPxls And apiMouse.X <= rightMostIconPositionPxls
'
'        ' determines the icon index, ie. which icon is clicked upon
'        insideIcon = apiMouse.X >= iconStoreLeftPixels(useloop) And apiMouse.X <= iconStoreRightPixels(useloop)
'
'        If insideIcon Then
'            IconIndex = useloop ' this is the current icon number being hovered over
'            iconXOffset = apiMouse.X - iconStoreLeftPixels(useloop)
'            Exit For ' as soon as we have the index we no longer have to stay in the loop
'        Else
'            useloop = useloop
'        End If
'    Next useloop
'
        
' * combination method using icon properties to determine if and where exactly the mouse is in the < horizontal > icon hover area, uses 17-19%

'    For useloop = iconArrayLowerBound To rdIconUpperBound
'
'        ' determines the icon index, ie. which icon is clicked upon
'        insideIcon = apiMouse.X >= sDockIcons(useloop).X And apiMouse.X <= (sDockIcons(useloop).X + sDockIcons(useloop).Width)
'
'        If insideIcon Then
'            ' this is the current icon number being hovered over
'            IconIndex = useloop
'            'Debug.Print "HitIcon = " & IconIndex
'            ' this uses the current icon left position as the place to draw the main icon
'            iconXOffset = apiMouse.X - sDockIcons(useloop).X
'            Exit For ' as soon as we have the index we no longer have to stay in the loop
'        End If
'    Next useloop
        
    ' put starting left position back again for the dock background
    iconPosLeftPxls = leftMostIconXPositionPxls
    
    ' NOTE:
    ' if it is the first time the dock is entered then it is drawDockByCursorEntryPosition that draws all the icons into the correct location.
    ' when the icons have been ordered correctly then sequentialBubbleAnimation provides the animation from that point on.
        
    If dockJustEntered = True Then
        If Val(rDHoverFX) = 1 Then Call selectBubbleType(2) ' select drawDockByCursorEntryPosition - finds horizontal start point for the dock and place icons accordingly
        ' .59 DAEB 26/04/2021 frmMain.frm changed to use pixels alone, removed all unnecesary twip conversion
        saveStartLeftPxls = iconStoreLeftPixels(0) ' we now have the dock start position for sequentialBubbleAnimation to do its stuff
        dockJustEntered = False
    Else
        'none
        'bubble
        'plateau
        'flat
        'bumpy
    
        ' 27/10/2020 .04 DAEB alternative animations to zoom: Bubble enabled as options STARTS
        If Val(rDHoverFX) = 0 Then
            ' the none choice, simply bounces the small icon without growing it at all
        ElseIf Val(rDHoverFX) = 1 Then
            Call selectBubbleType(1) ' select sequentialBubbleAnimation
        ElseIf Val(rDHoverFX) = 2 Then
            'Call sequentialBubbleAnimation ' the current zoom: Bubble animation
            ' the zoom plateau animation, as per the current animation makes n number of central icons assume the full size
        ElseIf Val(rDHoverFX) = 3 Then
            ' the zoom flat animation all are shown in their large mode and the mouse scrolls from right to left according to mouse position
        ElseIf Val(rDHoverFX) = 4 Then
            'Call sequentialBubbleAnimation ' the current zoom: Bubble animation
        End If
        ' 27/10/2020 .04 DAEB alternative animations to zoom: Bubble enabled as options ENDS.
    End If
    
    'stores the current icon position
    iconStoreLeftPixels(UBound(iconStoreLeftPixels)) = iconPosLeftPxls
                
   On Error GoTo 0
   Exit Sub

animateTimer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure animateTimer of Form dock"

End Sub

''---------------------------------------------------------------------------------------
'' Procedure : updateScreenUsingGDIPBitmap
'' Author    : beededea
'' Date      : 08/07/2024
'' Purpose   : now update the image using GDIP to draw all the placed GDiP elements
''---------------------------------------------------------------------------------------
''
'Public Sub updateScreenUsingGDIPBitmap()
'
'   On Error GoTo updateScreenUsingGDIPBitmap_Error
'
'    Call GdipDeleteGraphics(iconBitmap)  'The GDIP graphics are deleted first
'    Call GdipDeleteGraphics(gdipFullScreenBitmap)  'The GDIP graphics are deleted first
'
'    ' the third parameter is a pointer to a structure that specifies the new screen position of the layered window.
'    ' If the current position is not changing, pptDst can be NULL. It is null. We can play with it to move the screen
'
'    'Update the specified whole window using the window handle (me.hwnd) selecting a handle to the bitmap (dc) and passing all the required characteristics
'    UpdateLayeredWindow Me.hWnd, hDCScreen, ByVal 0&, apiWindow, dcMemory, apiPoint, 0, funcBlend32bpp, ULW_ALPHA
'
''    ' delete temporary objects
''    Call SelectObject(dcMemory, hOldBmp)
'
'   On Error GoTo 0
'   Exit Sub
'
'updateScreenUsingGDIPBitmap_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure updateScreenUsingGDIPBitmap of Form dock"
'
'End Sub



'Private Function Draw(Func As String) As Integer
'  Dim i As Integer: i = 0
'  Dim sinwave As Integer: sinwave = 0
'  Dim cen As Double: cen = 0
'
'  On Error Resume Next 'only for tan
'
'  Const pi = 3.14159265358979
'  sinwave = 0
'
'    Select Case Func
'        Case "sin"
'             sinwave = Sin(i * pi / 720)
'        Case "cos"
'        Case "tan"
'    End Select
'
'End Function

'---------------------------------------------------------------------------------------
' Procedure : sequentialBubbleAnimation
' Author    : beededea
' Date      : 01/05/2020
' Purpose   : sequentialBubbleAnimation is the main animator. It places the icons from left to right, storing the icon
'             positions in an array so the current chosen icon can be acted upon.
'             The previous drawDockByCursorEntryPosition places all the icons according to the position they find themselves in when the cursor enters the dock.
'             This routine simply takes those stored positions and then animates them sequentially from a to z
'---------------------------------------------------------------------------------------
'
Private Sub sequentialBubbleAnimation()
 
    Dim showsmall As Boolean: showsmall = False
    Dim useloop As Integer: useloop = 0
    Dim useloop2 As Integer: useloop2 = 0
    Dim thiskey As String: thiskey = ""
    Dim thiskey2 As String: thiskey2 = ""
    Dim textWidth As Integer: textWidth = 0
    Dim leftGrpMember As Integer: leftGrpMember = 0
        
    Dim leftmostResizedIcon As Integer: leftmostResizedIcon = 0
    Dim rightmostResizedIcon As Integer: rightmostResizedIcon = 0

    On Error GoTo sequentialBubbleAnimation_Error
    
    Call createNewGDIPBitmap ' clears the whole previously drawn image section and the animation continues

    ' .59 DAEB 26/04/2021 frmMain.frm changed to use pixels alone, removed all unnecessary twip conversion
    iconPosLeftPxls = saveStartLeftPxls

    If rDtheme <> vbNullString And rDtheme <> "Blank" Then Call applyThemeSkinToDock
        
    Call determineDynamicIconRangeToAnimate(leftmostResizedIcon, rightmostResizedIcon)
    
    ' .61 DAEB 26/04/2021 frmMain.frm size modifier moved to the sequential bump animation
    bumpFactor = 1.2 ' this determines the 'bumpiness' of the transition of switching from one icon to the next
    If usedMenuFlag = False Then ' only recalculate dynamicSizeModifierPxls for the bump animation when the menu has not recently been used
         ' .59 DAEB 26/04/2021 frmMain.frm changed to use pixels alone, removed all unnecesary twip conversion
        
        ' this is the actual line that does the main animation
        dynamicSizeModifierPxls = ((apiMouse.X) - iconStoreLeftPixels(IconIndex)) / (bumpFactor)
    
    Else
        usedMenuFlag = False ' the menu causes the mouse to move far away from the icon centre and so icon sizing was massive
    End If
            
            
    'Dim Icon As cwMainIcon
    
    ' resize all the icons as we run through each in the loop, display them just before the end of the loop
    For useloop = iconArrayLowerBound To rdIconUpperBound ' loop through all the icons one by one

'    useloop = 0
'
'    For Each Icon In sDockIcons
'
'        useloop = useloop + 1
        
        'Call sizeDockPositionZero(useloop, showsmall) ' no need to run this so commented out
            
        ' size all small icons to the left of the main icons, each sized as per small mode, do it just ONCE, all the other icons will take that same size without recalculating
        If useloop = iconArrayLowerBound Then Call sizeEachSmallIconToLeft(useloop, leftmostResizedIcon, showsmall)

        ' if the the main icon is icon zero
        ' the main fullsize icon
        Call sizeFullSizeIcon(useloop, showsmall)
        
        ' the group of icons to the left of the main icon, resized dynamically
        Call sizeEachResizedIconToLeft(useloop, leftmostResizedIcon, showsmall)

        ' the group of icons to the right of the main icon, resized dynamically
        Call sizeEachResizedIconToRight(useloop, rightmostResizedIcon, showsmall)

        ' small icons to the right shown in small mode, do it just once, all the other icons will take that same size without recalculating
        If useloop = rightmostResizedIcon + 1 Then Call sizeEachSmallIconToRight(useloop, rightmostResizedIcon, showsmall)
               
        ' display the icon in the dock
        If showsmall = True Then ' display the small size icon or the red X if icon missing
            Call updateDisplayUsingSmallIcon(useloop)
        Else
            If IconIndex = useloop Then
                Call updateDisplayUsingLargeIcon(True, useloop) ' display the larger size icon or the
            Else
                Call updateDisplayUsingLargeIcon(False, useloop) ' display the larger size icon or the
            End If
        End If

        'now draw the icon text above the selected icon
        Call drawTextAboveIcon(useloop, textWidth)
        
        ' store the icon current position in the array
        Call storeCurrentIconPositions(useloop)

        iconPosLeftPxls = iconPosLeftPxls + iconWidthPxls
   
    Next

    ' .nn Changed or added as part of the drag and drop functionality
    ' 12/05/2021 .nn DAEB Displays a copy of the icon that is being dragged at the cursor position when a drag from the dock is underway.
    If dragFromDockOperating = True Then
        updateDisplayFromIconClass dragImageToDisplayKey, (apiMouse.X - iconSizeLargePxls / 2), (apiMouse.Y - iconSizeLargePxls / 2), (iconSizeLargePxls * 0.75), (iconSizeLargePxls * 0.75), 5, selectedIconIndex
    End If
    
    Call updateScreenUsingGDIPBitmap
    
'    If debugflg = 1 Then




'    If tmrWriteCache.Enabled = True Then DrawTheText "tmrWriteCache " & gblRecordsToCommit
'       DrawTheText "animateTimer.Enabled " & animateTimer.Enabled, 200, 50, 300, rDFontName, Val(Abs(rDFontSize))
'        DrawTheText "bounceHeight " & bounceHeight, 580, 50, 300, rDFontName, Val(Abs(rDFontSize))
'    End If
   On Error GoTo 0
   Exit Sub

sequentialBubbleAnimation_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sequentialBubbleAnimation of Form dock"

End Sub



'---------------------------------------------------------------------------------------
' Procedure : storeCurrentIconPositions
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub storeCurrentIconPositions(ByVal thisPosition As Integer)
           
   On Error GoTo storeCurrentIconPositions_Error

    iconStoreLeftPixels(thisPosition) = Int(iconPosLeftPxls)
    
    'iconStoreRightPixels(thisPosition) = sDockIcons(CStr(thisPosition)).X + sDockIcons(CStr(thisPosition)).Width ' test
    iconStoreRightPixels(thisPosition) = Int(iconStoreLeftPixels(thisPosition) + iconWidthPxls) ' 01/06/2021 DAEB frmMain.frm Added to capture the right X co-ords of each icon
    
    If thisPosition = 0 Or thisPosition > sDockIcons.Count Then Exit Sub
        
    sDockIcons(thisPosition).X = Int(iconPosLeftPxls) ' new positioning code
    sDockIcons(thisPosition).Y = Int(iconCurrentTopPxls) ' new positioning code
    sDockIcons(thisPosition).Width = Int(iconWidthPxls) ' new positioning code
    sDockIcons(thisPosition).Height = Int(iconHeightPxls) ' new positioning code
    sDockIcons(thisPosition).IconIndex = Int(thisPosition) ' new positioning code

   On Error GoTo 0
   Exit Sub

storeCurrentIconPositions_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure storeCurrentIconPositions of Form dock " & thisPosition & " count " & sDockIcons.Count & " ubound " & UBound(iconStoreLeftPixels)
    
End Sub

''---------------------------------------------------------------------------------------
'' Procedure : sizeDockPositionZero
'' Author    : beededea
'' Date      : 19/07/2025
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Private Sub sizeDockPositionZero(ByVal thisPosition As Integer, ByRef showsmall As Boolean)
'
'   On Error GoTo sizeDockPositionZero_Error
'
'        If thisPosition = 1 Then 'small icons to the left shown in small mode
'            iconHeightPxls = iconSizeSmallPxls
'            iconWidthPxls = iconSizeSmallPxls
'
'            If dockPosition = vbBottom Then
'
'                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + xAxisModifier
'                    iconCurrentBottomPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls)) + xAxisModifier ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
'                ElseIf autoSlideMode = "slidein" Then
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - xAxisModifier
'                    iconCurrentBottomPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls)) - xAxisModifier ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
'                Else
'                    ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopPxls now that autoSlideMode is now undefined at startup
'                    iconCurrentTopPxls = dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
'                    iconCurrentBottomPxls = dockDrawingYPositionPxls + iconSizeLargePxls ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
'                End If
'            End If
'
'            If dockPosition = vbtop Then
'
'                ' NOTE: everything is inverted...
'
'                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - xAxisModifier '.nn added the slidein/out
'                    iconCurrentBottomPxls = ((dockDrawingYPositionPxls)) + xAxisModifier  ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
'                ElseIf autoSlideMode = "slidein" Then
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + xAxisModifier
'                    iconCurrentBottomPxls = ((dockDrawingYPositionPxls)) + xAxisModifier  ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
'                Else
'                    iconCurrentTopPxls = dockDrawingYPositionPxls '.48 DAEB 01/04/2021 frmMain.frm  removed the vertical adjustment already applied to iconCurrentTopPxls
'                End If
'            End If
'
'            'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
'            showsmall = True
'            expandedDockWidth = expandedDockWidth + iconWidthPxls
'        End If
'
'   On Error GoTo 0
'   Exit Sub
'
'sizeDockPositionZero_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeDockPositionZero of Form dock"
'End Sub


''---------------------------------------------------------------------------------------
'' Procedure : sizeEachSmallIconToLeft
'' Author    : beededea
'' Date      : 19/07/2025
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Private Sub sizeEachSmallIconToLeft(ByVal useloop As Integer, ByVal leftmostAnimatedIcon As Integer, ByRef showsmall As Boolean)
'   On Error GoTo sizeEachSmallIconToLeft_Error
'
'        If useloop < leftmostAnimatedIcon Then  'small icons to the left shown in small mode
'            iconHeightPxls = iconSizeSmallPxls
'            iconWidthPxls = iconSizeSmallPxls
'
'            If dockPosition = vbBottom Then
'
'                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + xAxisModifier
'                    iconCurrentBottomPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls)) + xAxisModifier ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
'                ElseIf autoSlideMode = "slidein" Then
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - xAxisModifier
'                    iconCurrentBottomPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls)) - xAxisModifier ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
'                Else
'                    ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopPxls now that autoSlideMode is now undefined at startup
'                    iconCurrentTopPxls = dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
'                    iconCurrentBottomPxls = dockDrawingYPositionPxls + iconSizeLargePxls ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
'                End If
'            End If
'
'            If dockPosition = vbtop Then
'
'                ' NOTE: everything is inverted...
'
'                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - xAxisModifier '.nn added the slidein/out
'                    iconCurrentBottomPxls = ((dockDrawingYPositionPxls)) + xAxisModifier  ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
'                ElseIf autoSlideMode = "slidein" Then
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + xAxisModifier
'                    iconCurrentBottomPxls = ((dockDrawingYPositionPxls)) + xAxisModifier  ' 01/06/2021 DAEB frmMain.frm Added to capture the bottom Y co-ords of each icon
'                Else
'                    iconCurrentTopPxls = dockDrawingYPositionPxls '.48 DAEB 01/04/2021 frmMain.frm  removed the vertical adjustment already applied to iconCurrentTopPxls
'                End If
'            End If
'
'            'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
'            showsmall = True
'            expandedDockWidth = expandedDockWidth + iconWidthPxls
'        End If
'
'   On Error GoTo 0
'   Exit Sub
'
'sizeEachSmallIconToLeft_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeEachSmallIconToLeft of Form dock"
'End Sub

''---------------------------------------------------------------------------------------
'' Procedure : sizeEachResizedIconToLeft
'' Author    : beededea
'' Date      : 23/07/2025
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Private Sub sizeEachResizedIconToLeft(ByVal useloop As Integer, ByVal leftmostResizedIcon As Integer, ByRef showsmall As Boolean)
'
'    Dim useloop2 As Integer: useloop2 = 0
''    Dim resizeProportion As Double: resizeProportion = 0
'
'    Dim a As Long
'    On Error GoTo sizeEachResizedIconToLeft_Error
'
'    If iconHeightPxls > 18 Then
'        a = iconHeightPxls
'    End If
'
'    ' the group of icons to the left of the main icon, resized dynamically
'    If useloop < IconIndex And useloop >= leftmostResizedIcon Then
'       For useloop2 = leftmostResizedIcon To (IconIndex - 1)
'
'            iconHeightPxls = iconSizeLargePxls - (dynamicSizeModifierPxls) '* resizeProportion) 'dynamicSizeModifierPxls is the difference from the midpoint of the current icon in the x axis
'
'            If dockPosition = vbBottom Then
'               If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
'                   iconCurrentTopPxls = (dockDrawingYPositionPxls + dynamicSizeModifierPxls) + xAxisModifier '.nn
'               ElseIf autoSlideMode = "slidein" Then
'                   iconCurrentTopPxls = (dockDrawingYPositionPxls + dynamicSizeModifierPxls) - xAxisModifier '.nn
'               Else
'                   iconCurrentTopPxls = (dockDrawingYPositionPxls + dynamicSizeModifierPxls) '.nn
'               End If
'            End If
'
'            If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopPxls
'                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - xAxisModifier
'                ElseIf autoSlideMode = "slidein" Then
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + xAxisModifier
'                Else
'                    iconCurrentTopPxls = dockDrawingYPositionPxls
'                End If
'            End If
'
'            'debug location no.2
'            'DrawTheText "Debug Watch 2 ", dockDrawingYPositionPxls, 50, 300, rDFontName, Val(Abs(rDFontSize))
''            If IsUserAnAdmin() = 1 Then
''                DrawTheText "Administrator Mode ", dockDrawingYPositionPxls, leftMostIconXPositionPxls - 100, 300, rDFontName, Val(Abs(rDFontSize))
''            End If
'
'            If iconHeightPxls < iconSizeSmallPxls Then
'                iconHeightPxls = iconSizeSmallPxls
'                iconCurrentTopPxls = dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
'            End If
'            iconWidthPxls = iconHeightPxls
'
'             'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - (iconSizeLargePxls - dynamicSizeModifierPxls)
'
'             expandedDockWidth = expandedDockWidth + iconWidthPxls
'             showsmall = False
'
'        Next useloop2
'    End If
'
'   On Error GoTo 0
'   Exit Sub
'
'sizeEachResizedIconToLeft_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeEachResizedIconToLeft of Form dock"
'End Sub


''---------------------------------------------------------------------------------------
'' Procedure : sizeFullSizeIcon
'' Author    : beededea
'' Date      : 19/07/2025
'' Purpose   : the main fullsize icon
''---------------------------------------------------------------------------------------
''
'Private Sub sizeFullSizeIcon(ByVal useloop As Integer, ByRef showsmall As Boolean)
'
'   On Error GoTo sizeFullSizeIcon_Error
'
'        If useloop = IconIndex Then
'
'            iconHeightPxls = iconSizeLargePxls
'            iconWidthPxls = iconSizeLargePxls
'
'            If dockPosition = vbBottom Then
'
'                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
'                    iconCurrentTopPxls = dockDrawingYPositionPxls + xAxisModifier
'                ElseIf autoSlideMode = "slidein" Then
'                    iconCurrentTopPxls = dockDrawingYPositionPxls - xAxisModifier
'                Else
'                    ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopPxls now that autoSlideMode is now undefined at startup
'                    iconCurrentTopPxls = dockDrawingYPositionPxls
'                End If
'
'                If selectedIconIndex = IconIndex Then
'                    iconCurrentTopPxls = iconCurrentTopPxls - bounceHeight
'                End If
'            End If
'
'            If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopPxls
'
'                ' the slidein/out
'                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - xAxisModifier
'                ElseIf autoSlideMode = "slidein" Then
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + xAxisModifier
'                Else
'                    iconCurrentTopPxls = dockDrawingYPositionPxls
'                End If
'
'                If selectedIconIndex = IconIndex Then iconCurrentTopPxls = dockDrawingYPositionPxls + bounceHeight
'            End If
'
'            'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - iconSizeLargePxls
''            If useloop = 0 Then
'                showsmall = False
''            Else
''                showsmall = False
''            End If
'
'            ' pass the values to the icon properties
'            'sIcon.IconIndex = useloop
''            sIcon.Height = iconSizeLargePxls
''            sIcon.Width = iconSizeLargePxls
''            sIcon.Y = iconCurrentTopPxls
'
'            expandedDockWidth = expandedDockWidth + (iconWidthPxls)
'    End If
'
'   On Error GoTo 0
'   Exit Sub
'
'sizeFullSizeIcon_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeFullSizeIcon of Form dock"
'End Sub

''---------------------------------------------------------------------------------------
'' Procedure : sizeEachResizedIconToRight
'' Author    : beededea
'' Date      : 19/07/2025
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Private Sub sizeEachResizedIconToRight(ByVal useloop As Integer, ByVal rightmostResizedIcon As Integer, ByRef showsmall As Boolean)
'   On Error GoTo sizeEachResizedIconToRight_Error
'
'    If useloop > IconIndex And useloop <= rightmostResizedIcon Then
'
'
'        iconHeightPxls = iconSizeSmallPxls + dynamicSizeModifierPxls
'        iconWidthPxls = iconSizeSmallPxls + dynamicSizeModifierPxls
'
'        If dockPosition = vbBottom Then
'
'            If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
'                iconCurrentTopPxls = (dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls)) + xAxisModifier
'            ElseIf autoSlideMode = "slidein" Then
'                iconCurrentTopPxls = (dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls)) - xAxisModifier
'            Else
'                ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopPxls now that autoSlideMode is now undefined at startup
'                iconCurrentTopPxls = (dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls))
'            End If
'            'If selectedIconIndex = iconIndex + 1 Then iconCurrentTopPxls = iconCurrentTopPxls - bounceHeight
'        End If
'
'        If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopPxls
'
'            '.nn added the slidein/out
'            If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
'                iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - xAxisModifier
'            ElseIf autoSlideMode = "slidein" Then
'                iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + xAxisModifier
'            Else
'                iconCurrentTopPxls = dockDrawingYPositionPxls
'            End If
'        End If
'
'
'        'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls + dynamicSizeModifierPxls)
'        expandedDockWidth = expandedDockWidth + iconWidthPxls
'        showsmall = False
'    End If
'
'   On Error GoTo 0
'   Exit Sub
'
'sizeEachResizedIconToRight_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeEachResizedIconToRight of Form dock"
'End Sub

''---------------------------------------------------------------------------------------
'' Procedure : sizeEachSmallIconToRight
'' Author    : beededea
'' Date      : 19/07/2025
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Private Sub sizeEachSmallIconToRight(ByVal useloop As Integer, ByVal rightmostResizedIcon As Integer, ByRef showsmall As Boolean)
'
'   On Error GoTo sizeEachSmallIconToRight_Error
'
'        If useloop > rightmostResizedIcon Then 'small icons to the right
'
'            iconHeightPxls = iconSizeSmallPxls
'            iconWidthPxls = iconSizeSmallPxls
'
'            If dockPosition = vbBottom Then
'
'                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + xAxisModifier
'                ElseIf autoSlideMode = "slidein" Then
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - xAxisModifier
'                Else
'                    ' .46 DAEB 01/04/2021 frmMain.frm Ensured that there is a line to calculate iconCurrentTopPxls now that autoSlideMode is now undefined at startup
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls))
'                End If
'            End If
'
'            If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopPxls
'
'                '.nn added the slidein/out
'                If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) - xAxisModifier
'                ElseIf autoSlideMode = "slidein" Then
'                    iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeSmallPxls)) + xAxisModifier
'                Else
'                    iconCurrentTopPxls = dockDrawingYPositionPxls
'                End If
'            End If
'
'            'If dockPosition = vbRight Then iconPosLeftPxls = leftMostIconXPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
'            expandedDockWidth = expandedDockWidth + iconWidthPxls
'            showsmall = True
'        End If
'
'   On Error GoTo 0
'   Exit Sub
'
'sizeEachSmallIconToRight_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeEachSmallIconToRight of Form dock"
'End Sub

'
'---------------------------------------------------------------------------------------
' Procedure : showThisSmallIcon
' Author    : beededea
' Date      : 27/07/2025
' Purpose   : analogue of updateDisplayUsingSmallIcon using icon class metrics
'---------------------------------------------------------------------------------------
'
Private Sub showThisSmallIcon(ByVal thisIconIndex As Integer)
    Dim thiskey As String: thiskey = ""

    ' Dim stringKeyValue As String
    
    On Error GoTo showThisSmallIcon_Error
    
    ' stringKeyValue =  CStr(thisIconIndex)
    
    ' check the recently disabled flag and display the transparent version instead
'    If sDockIcons(thisIconIndex).Disabled = 1 Then
'        thiskey = dictionaryLocationArray(thisIconIndex) & "TransparentImg" & LTrim$(Str$(iconSizeSmallPxls))
'    Else
'        thiskey = dictionaryLocationArray(thisIconIndex) & "ResizedImg" & LTrim$(Str$(iconSizeSmallPxls))
'    End If
    
    ' next line is a temporary bug fix to issue where the scripting dictionary allows for a thisIconIndex value of 0 resulting in a malformed key but Cristian Buse'
    ' dictionary replacement does not allow it as it based upon arrays. I don't want to alter the calling code  as that had unforessen effects
    ' so, for the moment a workaround.
    
    If thisIconIndex = 0 Then Exit Sub
    
    ' check the recently disabled flag and display the transparent version instead
    If sDockIcons(thisIconIndex).Disabled = 1 Then
        updateDisplayFromIconClass thiskey, (iconPosLeftPxls), (iconCurrentTopPxls), (iconWidthPxls), (iconHeightPxls), 0, thisIconIndex
    Else
        updateDisplayFromIconClass thiskey, (iconPosLeftPxls), (iconCurrentTopPxls), (iconWidthPxls), (iconHeightPxls), 2, thisIconIndex
    End If
    
    'show cogs above running processes
    If rDShowRunning = "1" Then
        If (sDockIcons(thisIconIndex).ProcessRunning = "True" Or sDockIcons(thisIconIndex).ExplorerRunning = "True") Then
            thiskey = "tinycircleResizedImg128"
            If dockPosition = vbBottom Then updateDisplayFromIconClass thiskey, (iconPosLeftPxls + (iconSizeSmallPxls / 2) - 3), (iconCurrentTopPxls - (iconSizeSmallPxls / 5)), (iconSizeSmallPxls), (iconSizeSmallPxls), 4  '.69 DAEB 06/05/2021 frmMain.frm Draw the small cog in the right place for the vbtop position
            If dockPosition = vbtop Then updateDisplayFromIconClass thiskey, (iconPosLeftPxls + (iconSizeSmallPxls / 2) - 3), (iconCurrentTopPxls - (iconSizeSmallPxls / 5)), (iconSizeSmallPxls), (iconSizeSmallPxls), 4
         End If
    End If
    ' target command validity test flag places a red X on the icon
    If sDockIcons(thisIconIndex).TargetExists = "1" Then
        thiskey = "redxResizedImg64"
        If dockPosition = vbBottom Then updateDisplayFromIconClass thiskey, (iconPosLeftPxls + (iconSizeSmallPxls / 2) - 3), (iconCurrentTopPxls - (iconSizeSmallPxls / 5)), (iconSizeSmallPxls / 2), (iconSizeSmallPxls / 2), 4  '.69 DAEB 06/05/2021 frmMain.frm Draw the small cog in the right place for the vbtop position
        If dockPosition = vbtop Then updateDisplayFromIconClass thiskey, (iconPosLeftPxls + (iconSizeSmallPxls / 2) - 3), (iconCurrentTopPxls + (iconSizeSmallPxls / 5)), (iconSizeSmallPxls / 2), (iconSizeSmallPxls / 2), 4
    End If

   On Error GoTo 0
   Exit Sub

showThisSmallIcon_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure showThisSmallIcon of Form dock"
End Sub


'
''
''---------------------------------------------------------------------------------------
'' Procedure : updateDisplayUsingSmallIcon
'' Author    : beededea
'' Date      : 27/07/2025
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Private Sub updateDisplayUsingSmallIcon(ByVal useloop As Integer)
'    Dim thiskey As String: thiskey = ""
'    Dim thisDisabled As String: thisDisabled = ""
'    ' Dim stringKeyValue As String
'
'    On Error GoTo updateDisplayUsingSmallIcon_Error
'
'    ' stringKeyValue =  CStr(useloop)
'
'    ' check the recently disabled flag and display the transparent version instead
''    If sDockIcons(useloop).Disabled = 1 Then
''        thiskey = dictionaryLocationArray(useloop) & "TransparentImg" & LTrim$(Str$(iconSizeSmallPxls))
''    Else
''        thiskey = dictionaryLocationArray(useloop) & "ResizedImg" & LTrim$(Str$(iconSizeSmallPxls))
''    End If
'
'    ' next line is a temporary bug fix to issue where the scripting dictionary allows for a useloop value of 0 resulting in a malformed key but Cristian Buse'
'    ' dictionary replacement does not allow it as it based upon arrays. I don't want to alter the calling code  as that had unforessen effects
'    ' so, for the moment a workaround.
'
'    If useloop = 0 Then Exit Sub
'
'    ' check the recently disabled flag and display the transparent version instead
'    If sDockIcons(useloop).Disabled = 1 Then
'        updateDisplayFromIconClass thiskey, (iconPosLeftPxls), (iconCurrentTopPxls), (iconWidthPxls), (iconHeightPxls), 0, useloop
'    Else
'        updateDisplayFromIconClass thiskey, (iconPosLeftPxls), (iconCurrentTopPxls), (iconWidthPxls), (iconHeightPxls), 2, useloop
'    End If
'
'    'show cogs above running processes
'    If rDShowRunning = "1" Then
'        If (sDockIcons(useloop).ProcessRunning = "True" Or sDockIcons(useloop).ExplorerRunning = "True") Then
'            thiskey = "tinycircleResizedImg128"
'            If dockPosition = vbBottom Then updateDisplayFromIconClass thiskey, (iconPosLeftPxls + (iconSizeSmallPxls / 2) - 3), (iconCurrentTopPxls - (iconSizeSmallPxls / 5)), (iconSizeSmallPxls), (iconSizeSmallPxls), 4  '.69 DAEB 06/05/2021 frmMain.frm Draw the small cog in the right place for the vbtop position
'            If dockPosition = vbtop Then updateDisplayFromIconClass thiskey, (iconPosLeftPxls + (iconSizeSmallPxls / 2) - 3), (iconCurrentTopPxls - (iconSizeSmallPxls / 5)), (iconSizeSmallPxls), (iconSizeSmallPxls), 4
'         End If
'    End If
'    ' target command validity test flag places a red X on the icon
'    If sDockIcons(useloop).TargetExists = "1" Then
'        thiskey = "redxResizedImg64"
'        If dockPosition = vbBottom Then updateDisplayFromIconClass thiskey, (iconPosLeftPxls + (iconSizeSmallPxls / 2) - 3), (iconCurrentTopPxls - (iconSizeSmallPxls / 5)), (iconSizeSmallPxls / 2), (iconSizeSmallPxls / 2), 4  '.69 DAEB 06/05/2021 frmMain.frm Draw the small cog in the right place for the vbtop position
'        If dockPosition = vbtop Then updateDisplayFromIconClass thiskey, (iconPosLeftPxls + (iconSizeSmallPxls / 2) - 3), (iconCurrentTopPxls + (iconSizeSmallPxls / 5)), (iconSizeSmallPxls / 2), (iconSizeSmallPxls / 2), 4
'    End If
'
'   On Error GoTo 0
'   Exit Sub
'
'updateDisplayUsingSmallIcon_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure updateDisplayUsingSmallIcon of Form dock"
'End Sub

''---------------------------------------------------------------------------------------
'' Procedure : updateDisplayUsingLargeIcon
'' Author    : beededea
'' Date      : 19/07/2025
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Private Sub updateDisplayUsingLargeIcon(ByVal displayUnderlyingBlank As Boolean, ByVal useloop As Integer, Optional ByVal thisIconXOffset As Integer)
'    Dim thiskey As String: thiskey = ""
'    ' Dim stringKeyValue As String
'
'   On Error GoTo updateDisplayUsingLargeIcon_Error
'
'   If useloop = 0 Then Exit Sub
'
'    ' stringKeyValue =  CStr(useloop)
'
'    If thisIconXOffset <> 0 Then
'        'sDockIcons(useloop).X = sDockIcons(useloop).X - (thisIconXOffset / 5) ' new positioning code
'        'sDockIcons(useloop).X = iconPosLeftPxls - (thisIconXOffset / 5) ' interim
'        ' old
'        iconPosLeftPxls = iconPosLeftPxls - (thisIconXOffset / 5)
'
'    End If
'
'    '   check the recently disabled flag and display the transparent version instead
''    If sDockIcons(useloop).Disabled = 1 Then
''        thiskey = dictionaryLocationArray(useloop) & "TransparentImg" & LTrim$(Str$(iconSizeLargePxls))
''    Else
''        thiskey = dictionaryLocationArray(useloop) & "ResizedImg" & LTrim$(Str$(iconSizeLargePxls))
''    End If
'
'    ' add a 1% opaque background to the expanded image to catch click-throughs, blankresizedImg128 is the key name
'    'If displayUnderlyingBlank = True Then
'
'    updateDisplayFromIconClass "blankresizedImg128", (iconPosLeftPxls), (iconCurrentTopPxls), (iconWidthPxls), (iconWidthPxls), 4
'
'    ' Added a faded red background when dragged .56 DAEB 19/04/2021 frmMain.frm Added a faded red background to the current image when the drag and drop is in operation.
'    If dragToDockOperating = True And useloop = IconIndex Then
'        updateDisplayFromIconClass "redresizedImg256", (iconPosLeftPxls), (iconCurrentTopPxls), (iconWidthPxls), (iconHeightPxls), 4
'    End If
'
'    ' show the icon image itself or a brief glimpse of the low res smaller version on a click event
'    If selectedIconIndex = useloop And blankClickEvent = True Then
'        updateDisplayFromIconClass "busycogResizedImg128", (iconPosLeftPxls), (iconCurrentTopPxls), (iconWidthPxls), (iconHeightPxls), 4
'    Else
'        ' check the recently disabled flag and display the transparent version instead
'        If sDockIcons(useloop).Disabled = 1 Then
'            updateDisplayFromIconClass thiskey, (iconPosLeftPxls), (iconCurrentTopPxls), (iconWidthPxls), (iconHeightPxls), 1, useloop
'        Else
'            updateDisplayFromIconClass thiskey, (iconPosLeftPxls), (iconCurrentTopPxls), (iconWidthPxls), (iconHeightPxls), 3, useloop
'        End If
'    End If
'
'    ' a small rotating hourglass for 'running' actions ' .63 DAEB 29/04/2021 frmMain.frm load a small rotating hourglass image into the collection, used to signify running actions
'    If dragToDockOperating = True And useloop = IconIndex Then
'        If hourglassimage = vbNullString Then hourglassimage = "hourglass1resizedImg128"
'        updateDisplayFromIconClass hourglassimage, (iconPosLeftPxls), (iconCurrentTopPxls), (iconWidthPxls), (iconHeightPxls), 4
'    End If
'
'    ' add the small white cog to indicate a running process
'    If rDShowRunning = "1" Then
'        If (sDockIcons(useloop).ProcessRunning = "True" Or sDockIcons(useloop).ExplorerRunning = "True") Then
'            If dockPosition = vbBottom Then updateDisplayFromIconClass "tinycircleResizedImg128", (iconPosLeftPxls + (iconSizeLargePxls / 2) - 3), (iconCurrentTopPxls - (iconSizeLargePxls / 5)), (iconWidthPxls), (iconHeightPxls), 4  '.69 DAEB 06/05/2021 frmMain.frm Draw the small cog in the right place for the vbtop position
'            If dockPosition = vbtop Then updateDisplayFromIconClass "tinycircleResizedImg128", (iconPosLeftPxls + (iconSizeLargePxls / 2) - 3), (iconCurrentTopPxls + (iconSizeLargePxls / 2)), (iconWidthPxls), (iconHeightPxls), 4
'        End If
'    End If
'
'    ' add a red X for invalid command ' .87 DAEB 08/12/2022 frmMain.frm Target command validity flag places a red X on the icon
'    If sDockIcons(useloop).TargetExists = "1" Then ' redxResizedImg64
'            If dockPosition = vbBottom Then updateDisplayFromIconClass "redxResizedImg64", (iconPosLeftPxls + (iconSizeLargePxls / 2) - 3), (iconCurrentTopPxls - (iconSizeLargePxls / 5)), (iconWidthPxls / 2), (iconHeightPxls / 2), 4  '.69 DAEB 06/05/2021 frmMain.frm Draw the small cog in the right place for the vbtop position
'            If dockPosition = vbtop Then updateDisplayFromIconClass "redxResizedImg64", (iconPosLeftPxls + (iconSizeLargePxls / 2) - 3), (iconCurrentTopPxls + (iconSizeLargePxls / 5)), (iconWidthPxls / 2), (iconHeightPxls / 2), 4
'    End If
'
'   On Error GoTo 0
'   Exit Sub
'
'updateDisplayUsingLargeIcon_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure updateDisplayUsingLargeIcon of Form dock"
'End Sub

''---------------------------------------------------------------------------------------
'' Procedure : drawTextAboveIcon
'' Author    : beededea
'' Date      : 19/07/2025
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Private Sub drawTextAboveIcon(ByVal useloop As Integer, ByVal textWidth As Integer)
'
'   ' Dim stringKeyValue As String
'
'   On Error GoTo drawTextAboveIcon_Error
'
'        If useloop = IconIndex Then ' this section is located here to ensure the text is above the icon image
'            'now draw the icon text above the selected icon
'            If rDHideLabels = "0" Then
'                ' stringKeyValue =  CStr(IconIndex)
'                If Not sDockIcons(useloop).Title = "Separator" Then
'                    textWidth = iconSizeLargePxls
'                    If dockPosition = vbtop Then
'                        DrawTheText sDockIcons(useloop).Title, iconCurrentTopPxls + iconSizeLargePxls, iconPosLeftPxls, textWidth, rDFontName, Val(Abs(rDFontSize))
'                    ElseIf dockPosition = vbBottom Then
'                        ' puts the text 10% +10 px above the icon
'                        DrawTheText sDockIcons(useloop).Title, dockDrawingYPositionPxls - ((iconSizeLargePxls / 10) + 40), iconPosLeftPxls, textWidth, rDFontName, Val(Abs(rDFontSize))
'                        'DrawTheText sTitleArray(iconIndex), (screenHorizontalEdge - ((iconSizeLargePxls / 10) + 40)) - iconSizeLargePxls, iconPosLeftPxls, textWidth, rDFontName, Val(Abs(rDFontSize))
'                        'DrawTheText textToDisplay, (screenHorizontalEdge - ((iconSizeLargePxls / 10) + 40)) - iconSizeLargePxls, iconPosLeftPxls, textWidth, rDFontName, Val(Abs(rDFontSize))
'                    End If
'                End If
'            End If
'        End If
'
'
'
'   On Error GoTo 0
'   Exit Sub
'
'drawTextAboveIcon_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure drawTextAboveIcon of Form dock"
'
'End Sub

'---------------------------------------------------------------------------------------
' Procedure : drawDockByCursorEntryPosition
' Author    : beededea
' Date      : 01/05/2020
' Purpose   : draws the icons once starting with the current MAIN icon and then positioning the others to the right or left of this first entry point icon.
'             This runs just ONCE before each animation period. The main function is to determine the leftmost position of the dock
'             in relation to the current icon highlighted. This is important as when one of the left or rightmost icons is selected
'             a sequential drawing of the icons might place the chosen icon off screen. We want to avoid that by focussing on the main icon.
'---------------------------------------------------------------------------------------
'
Private Sub drawDockByCursorEntryPosition()

    Dim showsmall As Boolean: showsmall = False
    Dim textWidth As Integer: textWidth = 0
    Dim leftmostResizedIcon As Integer: leftmostResizedIcon = 0
    Dim rightmostResizedIcon As Integer: rightmostResizedIcon = 0
    Dim useloop As Integer: useloop = 0
    Dim rightIconWidthPxls As Integer: rightIconWidthPxls = 0
    Dim mainIconWidthPxls  As Integer: mainIconWidthPxls = 0
    Dim thiskey As String: thiskey = vbNullString
    Dim dockSkinStart As Long: dockSkinStart = 0
    Dim dockSkinWidth As Long: dockSkinWidth = 0
    Dim offsetPxls As Integer: offsetPxls = 0
    Dim offsetProportion As Double: offsetProportion = 0
    
    On Error GoTo drawDockByCursorEntryPosition_Error
    
    'If debugflg = 1 Then debugLog "%drawDockByCursorEntryPosition"
    
    ' the small icon dock placement is inevitably incorrect at this point as the left most position of the dock, icon one,
    ' has not yet been calculated. However the code to theme the dock needs to be placed here as it is drawn first before the dock icons are drawn.
    ' this will be replaced by an animation timer that redraws the dock from the old to the current size.
    
    Call createNewGDIPBitmap ' clears the whole previously drawn image section and the animation continues
    
    ' rightMostIconPositionPxls =
    
    If rDtheme <> vbNullString And rDtheme <> "Blank" Then Call applyThemeSkinToDock
    
    Call determineDynamicIconRangeToAnimate(leftmostResizedIcon, rightmostResizedIcon)

    ' the main fullsize icon
    Call sizeAndShowFullSizeIconByCEP(IconIndex, showsmall)
    mainIconWidthPxls = iconWidthPxls
    
    ' what should be the very small group of icons to the left of the main icon, resized dynamically, currently caters only for one
    Call sizeAndShowSingleMainIconToLeftByCEP(IconIndex, leftmostResizedIcon, showsmall)

    ' what should be the group of icons to the right of the main icon, resized dynamically, currently caters only for one
    Call sizeAndShowSingleMainIconToRightByCEP(IconIndex, rightmostResizedIcon, mainIconWidthPxls, showsmall)
    rightIconWidthPxls = iconWidthPxls

    ' small icons to the left shown in small mode
    Call sizeAndShowSmallIconsToLeftByCEP(IconIndex, leftmostResizedIcon, showsmall)

    ' small icons to the right shown in small mode
    Call sizeAndShowSmallIconsToRightByCEP(IconIndex, rightmostResizedIcon, rightIconWidthPxls, showsmall)
   
    ' now update the screen image using win32 API to update the all the placed GDiP elements
    Call updateScreenUsingGDIPBitmap
   
   On Error GoTo 0
   Exit Sub

drawDockByCursorEntryPosition_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure drawDockByCursorEntryPosition of Form dock"
End Sub
'---------------------------------------------------------------------------------------
' Procedure : sizeAndShowFullSizeIconByCEP
' Author    : beededea
' Date      : 23/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub sizeAndShowFullSizeIconByCEP(ByVal thisIconIndex As Integer, ByRef showsmall As Boolean)

    Dim mainIconWidthPxls  As Integer: mainIconWidthPxls = 0
    Dim textWidth As Integer: textWidth = 0

    '===================
    ' the main fullsize icon
    '===================
   On Error GoTo sizeAndShowFullSizeIconByCEP_Error

    iconHeightPxls = iconSizeLargePxls
    iconWidthPxls = iconSizeLargePxls
    mainIconWidthPxls = iconWidthPxls
    
    Call sizeFullSizeIcon(thisIconIndex, showsmall)

    ' the following two lines  position the main icon initially to the main icon's leftmost start point when small
    ' .59 DAEB 26/04/2021 frmMain.frm changed to use pixels alone, removed all unnecesary twip conversion
    '
'    iconPosLeftPxls = sDockIcons(IconIndex).X  ' new positioning code seems good
    iconPosLeftPxls = iconStoreLeftPixels(IconIndex)
    
    Call storeCurrentIconPositions(thisIconIndex)
    
    ' display the icon in the dock
    Call updateDisplayUsingLargeIcon(True, thisIconIndex, iconXOffset) ' display the larger size icon or the

    'now draw the icon text above the selected icon
    Call drawTextAboveIcon(thisIconIndex, textWidth)

   On Error GoTo 0
   Exit Sub

sizeAndShowFullSizeIconByCEP_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeAndShowFullSizeIconByCEP of Form dock"
    
End Sub
'---------------------------------------------------------------------------------------
' Procedure : sizeAndShowSingleMainIconToLeftByCEP
' Author    : beededea
' Date      : 23/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub sizeAndShowSingleMainIconToLeftByCEP(ByVal thisIconIndex As Integer, ByVal leftmostResizedIcon As Integer, ByRef showsmall As Boolean)

    '===================
    ' one icon to the left, resized dynamically
    '==================
   On Error GoTo sizeAndShowSingleMainIconToLeftByCEP_Error

    If thisIconIndex > 0 Then 'check it isn't trying to animate a non-existent icon before the first icon
        
        ' the icon to the left is currently sized full as the other on the right hand side is sized small.
        iconHeightPxls = iconSizeLargePxls
        iconWidthPxls = iconSizeLargePxls
            
        If dockPosition = vbBottom Then
            iconCurrentTopPxls = dockDrawingYPositionPxls
        End If

        If dockPosition = vbtop Then
           iconCurrentTopPxls = dockDrawingYPositionPxls
        End If

         ' new positioning code
'        sDockIcons(thisIconIndex).X = sDockIcons(thisIconIndex).X + sDockIcons(thisIconIndex).Width 'new and final but currently unused
'        sDockIcons(thisIconIndex).X = iconPosLeftPxls - iconWidthPxls ' interim
        iconPosLeftPxls = iconPosLeftPxls - iconWidthPxls
        
        Call storeCurrentIconPositions(thisIconIndex - 1)
        
        ' display the icon in the dock
        Call updateDisplayUsingLargeIcon(False, thisIconIndex - 1)
    End If

     ' leftMostIconXPositionPxls = iconPosLeftPxls

   On Error GoTo 0
   Exit Sub

sizeAndShowSingleMainIconToLeftByCEP_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeAndShowSingleMainIconToLeftByCEP of Form dock"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : sizeAndShowSingleMainIconToRightByCEP
' Author    : beededea
' Date      : 23/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub sizeAndShowSingleMainIconToRightByCEP(ByVal thisIconIndex As Integer, ByVal rightmostResizedIcon As Integer, ByVal mainIconWidthPxls As Integer, ByRef showsmall As Boolean)
    Dim rightIconWidthPxls As Integer: rightIconWidthPxls = 0

    '===================
    ' one icon to the right, resized dynamically
    '==================
   On Error GoTo sizeAndShowSingleMainIconToRightByCEP_Error

   If thisIconIndex <= rightmostResizedIcon And thisIconIndex < rdIconUpperBound Then  '    If iconIndex > 0 Then 'check it isn't trying to animate a non-existent icon before the first icon
        
        ' the icon to the left is currently sized in small mode as the other on the left hand side is sized in full.
        iconHeightPxls = iconSizeSmallPxls
        iconWidthPxls = iconSizeSmallPxls

        rightIconWidthPxls = iconWidthPxls
         
        If dockPosition = vbBottom Then
            iconCurrentTopPxls = dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeSmallPxls) '.nn removal of dynamicSizeModifierPxls
        End If

        If dockPosition = vbtop Then ' .48 DAEB 01/04/2021 frmMain.frm removed the vertical adjustment already applied to iconCurrentTopPxls
            iconCurrentTopPxls = dockDrawingYPositionPxls
        End If
        
         ' new positioning code
        
        ' sDockIcons(thisIconIndex).X = sDockIcons(thisIconIndex).X + sDockIcons(thisIconIndex).Width 'new and final but currently unused
        
       'iconPosLeftPxls = (iconStoreLeftPixels(thisIconIndex)) + mainIconWidthPxls  ' interim
        
        iconPosLeftPxls = (iconStoreLeftPixels(thisIconIndex)) + mainIconWidthPxls

        Call storeCurrentIconPositions(thisIconIndex + 1)
        Call updateDisplayUsingLargeIcon(False, thisIconIndex + 1)

    End If

   On Error GoTo 0
   Exit Sub

sizeAndShowSingleMainIconToRightByCEP_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeAndShowSingleMainIconToRightByCEP of Form dock"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : sizeAndShowSmallIconsToLeftByCEP
' Author    : beededea
' Date      : 19/05/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub sizeAndShowSmallIconsToLeftByCEP(ByVal thisIconIndex As Integer, ByRef leftmostResizedIcon As Integer, ByRef showsmall As Boolean)
    Dim leftLoop As Integer: leftLoop = 0
    Dim thiskey As String: thiskey = vbNullString
    Dim sized As Boolean: sized = False

    ' all icons to the left
    '==================
    On Error GoTo sizeAndShowSmallIconsToLeftByCEP_Error

    If thisIconIndex > 0 Then 'check it isn't trying to animate a non-existent icon before the first icon
        ' .59 DAEB 26/04/2021 frmMain.frm changed to use pixels alone, removed all unnecessary twip conversion
        iconPosLeftPxls = iconStoreLeftPixels(thisIconIndex - 1)

        For leftLoop = thisIconIndex - 2 To 0 Step -1

            ' small icons to the left shown in small mode, we only need to do this on the first small icon
            If sized = False Then
                Call sizeEachSmallIconToLeft(leftLoop, leftmostResizedIcon, showsmall)
                sized = True
            End If

             ' new positioning code
            'sDockIcons(thisIconIndex).X = sDockIcons(thisIconIndex).X - sDockIcons(thisIconIndex).Width 'new and final but currently unused
            
'            sDockIcons(thisIconIndex).X = iconPosLeftPxls - iconWidthPxls  ' interim
            
            iconPosLeftPxls = iconPosLeftPxls - iconWidthPxls
            
'            iconStoreLeftPixels(leftLoop) = iconPosLeftPxls ' .59 DAEB 26/04/2021 frmMain.frm changed to use pixels alone, removed all unnecesary twip conversion
'            iconStoreRightPixels(leftLoop) = iconStoreLeftPixels(leftLoop) + iconWidthPxls ' 01/06/2021 DAEB frmMain.frm Added to capture the right X co-ords of each icon             ' .59 DAEB 26/04/2021 frmMain.frm changed to use pixels alone, removed all unnecesary twip conversion
'            iconStoreTopPixels(leftLoop) = iconCurrentTopPxls ' 01/06/2021 DAEB frmMain.frm Added to capture the top Y co-ords of each icon

            Call storeCurrentIconPositions(leftLoop)

            If leftLoop <> 0 Then Call updateDisplayUsingSmallIcon(leftLoop)
        Next leftLoop
    End If

    On Error GoTo 0
    Exit Sub

sizeAndShowSmallIconsToLeftByCEP_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeAndShowSmallIconsToLeftByCEP of Form dock"
End Sub
'---------------------------------------------------------------------------------------
' Procedure : sizeAndShowSmallIconsToRightByCEP
' Author    : beededea
' Date      : 23/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub sizeAndShowSmallIconsToRightByCEP(ByVal thisIconIndex As Integer, ByRef rightmostResizedIcon As Integer, ByRef rightIconWidthPxls As Integer, ByRef showsmall As Boolean)
    Dim rightLoop As Integer: rightLoop = 0
    Dim thiskey As String: thiskey = vbNullString
    '====================
    ' icons to the right
    '====================
   On Error GoTo sizeAndShowSmallIconsToRightByCEP_Error

    If thisIconIndex < rdIconUpperBound Then   'check it isn't trying to animate a non-existent icon after the last icon

        ' .59 DAEB 26/04/2021 frmMain.frm changed to use pixels alone, removed all unnecesary twip conversion
                    ' new positioning code
'            sDockIcons(thisIconIndex).X = sDockIcons(thisIconIndex + 1).X - sDockIcons(thisIconIndex + 1).Width 'new and final but currently unused
'            sDockIcons(thisIconIndex).X = (iconStoreLeftPixels(thisIconIndex + 1)) + rightIconWidthPxls  ' interim
            ' old
            iconPosLeftPxls = (iconStoreLeftPixels(IconIndex + 1)) + rightIconWidthPxls
       
       For rightLoop = thisIconIndex + 2 To rdIconUpperBound

            Call sizeEachSmallIconToRight(rightLoop, rightmostResizedIcon, showsmall)

            iconPosLeftPxls = iconPosLeftPxls + iconWidthPxls
        
            Call storeCurrentIconPositions(rightLoop)
            Call updateDisplayUsingSmallIcon(rightLoop)
            
        Next rightLoop
    End If

   On Error GoTo 0
   Exit Sub

sizeAndShowSmallIconsToRightByCEP_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sizeAndShowSmallIconsToRightByCEP of Form dock"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : drawTheLabel
' Author    : beededea
' Date      : 18/06/2020
' Purpose   : now draw the icon text above the selected icon
'---------------------------------------------------------------------------------------
'
Private Sub drawTheLabel(ByVal iconIndexToShow As Single)
    Dim textWidth As Integer: textWidth = 0
    
   On Error GoTo drawTheLabel_Error

    If rDHideLabels = "0" Then
        Dim textToDisplay As String
        textToDisplay = iconCurrentTopPxls
        
        If Not sDockIcons.Item(CStr(iconIndexToShow)).Title = "Separator" Then
            textWidth = iconSizeLargePxls
            If dockPosition = vbtop Then
                'DrawTheText textToDisplay, iconCurrentTopPxls + iconSizeLargePxls, iconPosLeftPxls, textWidth, rDFontName, Val(Abs(rDFontSize))
                DrawTheText sDockIcons.Item(CStr(iconIndexToShow)).Title, iconCurrentTopPxls + iconSizeLargePxls, iconPosLeftPxls, textWidth, rDFontName, Val(Abs(rDFontSize))
            ElseIf dockPosition = vbBottom Then
                ' puts the text 10% +10 px above the icon
                ' .73 DAEB 11/05/2021 frmMain.frm  sngBottom renamed to screenHorizontalEdge
                DrawTheText sDockIcons.Item(CStr(iconIndexToShow)).Title, (screenHorizontalEdge - ((iconSizeLargePxls / 10) + 40)) - iconSizeLargePxls, iconPosLeftPxls, textWidth, rDFontName, Val(Abs(rDFontSize))
            End If
        End If
    End If

   On Error GoTo 0
   Exit Sub

drawTheLabel_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure drawTheLabel of Form dock"
    
End Sub

'---------------------------------------------------------------------------------------
' Procedure : runCommand
' Author    : beededea
' Date      : 19/09/2019
' Purpose   : this routine passes the user-defined command to execute to an 'execute' routine
'             dependent upon the type of command. Note this routine is executed on a timer
'---------------------------------------------------------------------------------------
' .53 DAEB 11/04/2021 frmMain.frm changed all occurrences of sCommand to thisCommand to attain more compatibility with rdIconConfigFrm menuRun_click
' .68 DAEB 05/05/2021 frmMain.frm cause the docksettings utility to reopen if it has already been initiated

Public Sub runCommand(ByVal runAction As String, ByVal commandOverride As String) ' added new parameter to allow override .68
    
    On Error GoTo runCommand_Error
    
    Dim testURL As String: testURL = vbNullString
    Dim testCMD As String: testCMD = vbNullString
    Dim startCommand As String: startCommand = vbNullString
    Dim validURL As Boolean: validURL = False
    Dim answer As VbMsgBoxResult: answer = vbNo
    Dim folderPath As String: folderPath = vbNullString
    Dim thisCommand As String: thisCommand = vbNullString
    Dim rmessage As String: rmessage = vbNullString ' .19 DAEB frmMain.frm 02/02/2021 added sArguments field to the confirmation dialog
    Dim userprof As String: userprof = vbNullString
    Dim intShowCmd As Integer: intShowCmd = 0
    Dim checki As Boolean: checki = False
    Dim arrStr() As String 'cannot initialise arrays in VB6
    Dim strCnt As Integer: strCnt = 0
    Dim suffix As String: suffix = vbNullString
    Dim listOfTypes As String: listOfTypes = vbNullString
    Dim useloop As Integer: useloop = 0
    Dim optionalParam As String: optionalParam = vbNullString
    
    Dim sArguments As String
    Dim sWorkingDirectory As String
    Dim sShowCmd As String
    Dim sOpenRunning As String
    Dim sRunElevated As String
    Dim sIsSeparator As String
    Dim sUseDialog As String
    Dim sUseDialogAfter As String
    Dim sDisabled As String
    
    ' Dim stringKeyValue As String
    
    ' stringKeyValue =  CStr(selectedIconIndex)
        
    'If debugflg = 1 Then debugLog "%runCommand"
    
    ' running in a mode that means that no icon exists yet in the collection, this would generate an error, prevent an error displaying.
    If selectedIconIndex <> 999 Then
        sArguments = sDockIcons(selectedIconIndex).Arguments
        sWorkingDirectory = sDockIcons(selectedIconIndex).WorkingDirectory
        sShowCmd = sDockIcons(selectedIconIndex).ShowCmd
        sIsSeparator = sDockIcons(selectedIconIndex).IsSeparator
        sUseDialog = sDockIcons(selectedIconIndex).UseDialog
        sUseDialogAfter = sDockIcons(selectedIconIndex).UseDialogAfter
        sDisabled = sDockIcons(selectedIconIndex).Disabled
    End If
    
    If sRunElevated = "1" Then
        userLevel = "runas"
    Else
        userLevel = "open"
    End If

    'by default read the selected icon's data and set the command to execute
    If commandOverride = vbNullString Then
        'Call readIconData(selectedIconIndex) '.nn DAEB 12/05/2021 frmMain.frm Moved from the runtimer as some of the data is required before the run begins
        thisCommand = sDockIcons(selectedIconIndex).Command
    Else
        ' .68 DAEB 05/05/2021 frmMain.frm cause the docksettings utility to reopen if it has already been initiated
        
        thisCommand = commandOverride 'Not using the icon in the dock but the over-ridden command provided as a parameter
        ' therefore we must zero all the parameters, set from the last icon read, to empty values
        'Call zeroAllIconCharacteristics
    End If
    
    If sIsSeparator = "1" Then
        Exit Sub
    End If
    
    intShowCmd = Val(sShowCmd) 'View mode application window (normal=1, hide=0, 2=Min, 3=max, 4=restore, 5=current, 7=min/inactive, 10=default)
    If sShowCmd = "0" Then
        intShowCmd = 1
    End If

'    hTray = FindWindow_NotifyTray() ' .33 DAEB 03/03/2021 frmMain.frm New systray code from Dragokas
'    hOverflow = FindWindow_NotifyOverflow() ' .33 DAEB 03/03/2021 frmMain.frm New systray code from Dragokas

    ' bring an already running process to the fore and then exit
    If rDOpenRunning = "1" And forceRunNewAppFlag = False Or sOpenRunning = "1" Then

        ' when the index is 999 this means that the cursor has left the area of the selected icon and is now 'browsing' the
        ' rest of the dock. Normally, this could not happen and would not matter - but for the additional second app that has
        ' a delayed start it is a normal condition. In this case we do not want to attempt to run an already-opened application so
        ' we bypass the process checking of the array and do not add this application to the list of running apps.
        
        If selectedIconIndex <> 999 Then
            ' check if the window is minimised, if so, bring it to the fore
            checki = checkWindowIconisationZorder(thisCommand, selectedIconIndex, commandOverride, runAction)
            If checki = True Then Exit Sub
            
            'Exit Sub ' if the app can be switched to successfully then do nothing else
        End If ' 999
    End If ' rDOpenRunning = "1"
    
    forceRunNewAppFlag = False
    
    If sDisabled = "1" Then
        rmessage = "This command is currently disabled " & vbCr & thisCommand
        If sArguments <> vbNullString Then rmessage = rmessage & " " & sArguments
        'answer = MsgBox(rmessage, vbOKOnly)
        answer = msgBoxA(rmessage, vbOKOnly, "SteamyDock Confirmation Message", False)

        Exit Sub
    End If
    
    ' if the confirmation dialog is switched on
    If sUseDialog = "1" Then
        ' .19 DAEB frmMain.frm 02/02/2021 added sArguments field to the confirmation dialog
        ' .21 DAEB frmMain.frm 07/02/2021 slight improvement to the confirmation dialog
        rmessage = "Are you sure you wish to run the following command - " & sDockIcons(selectedIconIndex).Title & "?" & vbCr & thisCommand
        If sArguments <> vbNullString Then rmessage = rmessage & " " & sArguments
        ' must be a modal pop up
        'answer = MsgBox(rmessage, vbYesNo)
        answer = msgBoxA(rmessage, vbYesNo, "SteamyDock Confirmation Message", False)
        If answer = vbNo Then
            Exit Sub
        End If
    End If
    
    ' contains "shutdown"
    If InStr(thisCommand, "shutdown.exe") <> 0 Then
        Call shellExecuteWithDialog(userLevel, Environ$("windir") & "\SYSTEM32\shutdown", sArguments, 0&, intShowCmd)
        Exit Sub
    End If
    
    ' is the target a URL?
    testURL = Left$(thisCommand, 3)
    If testURL = "htt" Or testURL = "www" Then
        validURL = True
        Call shellExecuteWithDialog(userLevel, thisCommand, vbNullString, vbNullString, intShowCmd)
        Exit Sub
    End If

    ' control panel
    If thisCommand = "control" Then
        Call shellCommand("rundll32.exe shell32.dll,Control_RunDLL", intShowCmd) 'change to call new function as part of .16
        Exit Sub
    End If

    ' Rocketdock quit compatibility
    If thisCommand = "[Quit]" Then
        Call dock.shutDownGDIP
        End
    End If
    
    ' Rocketdock settings compatibility
    If thisCommand = "[Settings]" Then
        Call menuForm.mnuDockSettings_Click
        Exit Sub
    End If
    
    ' Rocketdock settings compatibility
    If thisCommand = "[Icons]" Then
        Call menuForm.mnuIconSettings_Click_Event
        Exit Sub
    End If
    
    ' .35 DAEB 03/03/2021 frmMain.frm check whether the prefix command required to access a Windows class ID is present
    If InStr(thisCommand, "explorer.exe /e,::{") Then
        Call shellCommand(thisCommand, intShowCmd, "folder")
        Exit Sub
    End If
    
    ' .36 DAEB 03/03/2021 frmMain.frm check whether the prefix is present that indicates a Windows class ID is present
    ' this allows SD to act like Rocketdock which only needs the CLSID to operate eg. ::{7be9d83c-a729-4d97-b5a7-1b7313c39e0a}
    If InStr(thisCommand, "::{") Then
        Call shellCommand("explorer.exe /e," & thisCommand, intShowCmd, "folder")
        Exit Sub
    End If
    
'    If InStr(inputData, "[defaultDockLocation]") Then
'        s = Replace(inputData, "[defaultDockLocation]", sdAppPath)
'    End If
    
    If InStr(thisCommand, "%userprofile%") Then
        userprof = Environ$("USERPROFILE")
        thisCommand = Replace(thisCommand, "%userprofile%", userprof)
    End If
    
    ' .91 DAEB 08/12/2022 frmMain.frm SteamyDock responds to %systemroot% environment variables during runCommand
    If InStr(thisCommand, "%systemroot%") Then
        userprof = Environ$("SYSTEMROOT")
        thisCommand = Replace(thisCommand, "%systemroot%", userprof)
    End If
    
    ' recycle bin
    If thisCommand = "[RecycleBin]" Then
        Call shellCommand("explorer.exe /e,::{645ff040-5081-101b-9f08-00aa002f954e}", intShowCmd, "folder")
        Exit Sub
    End If
    
    ' cpanel files with cpl suffix can be called from the command line
    If InStr(thisCommand, ".cpl") <> 0 Then
        Call shellCommand("rundll32.exe shell32.dll,Control_RunDLL " & thisCommand, intShowCmd)
        Exit Sub
    End If
     
    ' admin tools with msc suffix (management console controls) can be called from the command line
    If InStr(thisCommand, ".msc") <> 0 Then
        If fFExists(thisCommand) Then ' if the file exists and is valid - run it
            Call shellExecuteWithDialog(userLevel, thisCommand, sArguments, vbNullString, intShowCmd)
            Exit Sub ' .89 DAEB 08/12/2022 frmMain.frm Fixed duplicate run of .msc files.
        Else
            folderPath = getFolderNameFromPath(thisCommand)  ' extract the default folder from the full path

            ' .45 DAEB 01/04/2021 frmMain.frm Changed the logic to remove the code around a folder path existing...
            If Not fDirExists(folderPath) Then
                 ' if there is no folder path provided then attempt it on its own hoping that the windows PATH will find it
                On Error GoTo tryMSCFullPAth ' apologies for this GOTO - testing to see if it is in the path, then it will run.
                Call shellExecuteWithDialog(userLevel, thisCommand, sArguments, sWorkingDirectory, intShowCmd)
                Exit Sub
tryMSCFullPAth:
                On Error GoTo runCommand_Error
                ' now run it in the system32 folder
                Call shellExecuteWithDialog(userLevel, Environ$("windir") & "\SYSTEM32\" & getFileNameFromPath(thisCommand), sArguments, sWorkingDirectory, intShowCmd)
                Exit Sub
            End If

        End If
    End If

    ' task manager
    If thisCommand = "taskmgr" Then
        Call shellExecuteWithDialog(userLevel, Environ$("windir") & "\SYSTEM32\taskmgr", 0&, 0&, intShowCmd)
        Exit Sub
    End If
    
    ' BATch files
    If ExtractSuffixWithDot(UCase$(thisCommand)) = ".BAT" Then
        'If debugflg = 1 Then debugLog "ShellExecute " & thisCommand
        thisCommand = """" & sDockIcons(selectedIconIndex).Command & """" ' put the command in quotes so it handles spaces in the path
        'folderPath = getFolderNameFromPath(thisCommand)  ' extract the default folder from the batch full path
        If fFExists(sDockIcons(selectedIconIndex).Command) Then
            Call shellExecuteWithDialog(userLevel, thisCommand, sArguments, sWorkingDirectory, intShowCmd)
        Else
            ' .43 DAEB 01/04/2021 frmMain.frm Replaced the modal msgbox with the non-modal form
            MessageBox Me.hWnd, thisCommand & " - this batch file does not exist", "SteamyDock Confirmation Message", vbOKOnly + vbExclamation
            ' MsgBox (thisCommand & " - this batch file does not exist")
        End If
        Exit Sub
    End If
    
    optionalParam = "none"
            
    'any remaining command, in general, all normal program calls.
    If fFExists(thisCommand) Then ' checks the current filename for the named target
        'If debugflg = 1 Then debugLog "ShellExecute " & thisCommand
        If sWorkingDirectory <> vbNullString Then
            Call shellExecuteWithDialog(userLevel, thisCommand, sArguments, sWorkingDirectory, intShowCmd, optionalParam)
            Exit Sub
        Else
            Call shellExecuteWithDialog(userLevel, thisCommand, sArguments, vbNullString, intShowCmd, optionalParam)
            Exit Sub
        End If
    End If
    
    ' file does not exist so check to see if it is a folder link instead
    If Not fFExists(thisCommand) And fDirExists(thisCommand) Then  ' checks if a folder of the same name exists in the current folder
        Call shellExecuteWithDialog("open", thisCommand, sArguments, sWorkingDirectory, intShowCmd, "folder")
        Exit Sub
    End If
        
    ' Now check whether any other single word commands such as "control" ie. those without a specified foldername and without a file suffix can be found in system32, if so, run them.
    suffix = LCase(ExtractSuffixWithDot(thisCommand))
    If suffix = "" Then
        listOfTypes = ".exe|.msc|.cpl|.lnk|.bat"
        arrStr = Split(listOfTypes, "|")
        strCnt = UBound(arrStr) + 1
        
        For useloop = 0 To strCnt - 1
            userprof = Environ$("SYSTEMROOT") & "\system32\" & thisCommand & arrStr(useloop)
            If fFExists(userprof) Then ' ' checks the windows system 32 folder for the named target
                Call shellExecuteWithDialog(userLevel, userprof, sArguments, sWorkingDirectory, intShowCmd)
                Exit Sub
            End If
        Next useloop
    End If
    
    ' contains "start" so initiate a settings command
    testCMD = LCase$(Left$(thisCommand, 5))
    If InStr(testCMD, "start") <> 0 Then
        startCommand = mID$(thisCommand, 7)
        validURL = True
        Call shellExecuteWithDialog(userLevel, startCommand, vbNullString, vbNullString, intShowCmd)
        Exit Sub
    End If
    
    ' at this point all valid commands should have been dispatched and this routine ended with an exit sub, if it has manage to drop out to here, then it is a malformed command or a missing/incorrect filename
    If validURL = False Then
         ' .43 DAEB 01/04/2021 frmMain.frm Replaced the modal msgbox with the non-modal form
         MessageBox Me.hWnd, thisCommand & " - That isn't valid as a target file or a folder, or it doesn't exist - so SteamyDock can't run it.", "SteamyDock Confirmation Message", vbOKOnly + vbExclamation
    End If
        
    On Error GoTo 0
    Exit Sub

runCommand_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure runCommand of Form dock"
End Sub



'---------------------------------------------------------------------------------------
' Procedure : shellExecuteWithDialog
' Author    : beededea
' Date      : 31/01/2021
' Purpose   : handler for shellexecute allowing a subsequent dialog to be inititated
'---------------------------------------------------------------------------------------
'
Private Sub shellExecuteWithDialog(ByRef userLevel As String, ByVal thisCommand As String, ByVal thisArguments As String, ByVal sWorkingDirectory As String, ByVal windowState As Integer, Optional ByRef targetType As String = "none")

    Dim ans As VbMsgBoxResult: ans = vbNo
    Dim uShell As SHELLEXECUTEINFO
    Dim sUseDialogAfter As String
    Dim sAutoHideDock As String
    
    ' Dim stringKeyValue As String
    
    ' stringKeyValue =  CStr(selectedIconIndex)
        
    On Error GoTo shellExecuteWithDialog_Error
   
    sUseDialogAfter = sDockIcons(selectedIconIndex).UseDialogAfter
    sAutoHideDock = sDockIcons(selectedIconIndex).AutoHideDock
   
    If windowState = 0 Then windowState = 1 ' .67 DAEB 01/05/2021 frmMain.frm Added creation of Windows in the states as provided by sShowCmd value in RD
   
    '.nn Added new check box to allow autohide of the dock prior to launch of the chosen app
    If sAutoHideDock = "1" Then
        'MessageBox Me.hwnd, sTitle & " Hiding the dock ", "SteamyDock Confirmation Message", vbOKOnly + vbExclamation
        ' store the process name that caused the dock to auto hide
        autoHideProcessName = thisCommand ' .84 DAEB 20/07/2021 frmMain.frm Added prevention of the dock returning until the hiding application is no longer running.
        Call HideDockNow
        
        '.85 Added new timer to allow auto-reveal of the dock once the chosen app has closed within 1.5 secs
        forceHideRevealTimer.Enabled = True
        
    Else
       autoHideProcessName = vbNullString
    End If
    
    ' using shellExecuteEx as a trial, shellExecuteEx can return the handle of the newly created process.
    ' SEE_MASK_FLAG_NO_UI Do not display an error dialog if an error occurs.
    ' SEE_MASK_NOCLOSEPROCESS returns a handle to the process that was started
    ' This handle is typically used to allow an application to find out when a process created with ShellExecuteEx terminates, could be useful to determine exiting processes
    
'    ' run the selected program,
'    With uShell
'        .cbSize = Len(uShell)
'        .fMask = SEE_MASK_FLAG_NO_UI
'        .hWnd = hWnd
'        .lpVerb = userLevel
'        .lpFile = sCommand
'        .lpParameters = sArguments
'        .nShow = windowState
'    End With
'
'    If ShellExecuteEx(uShell) = 0 Then
'        MsgBox "An unexpected error occured."
'    End If
'
'    CloseHandle (uShell.hProcess)
   
    ' run the selected program ' hWnd required as longPtr
    Call ShellExecute(hWnd, userLevel, thisCommand, thisArguments, sWorkingDirectory, windowState) ' .67 DAEB 01/05/2021 frmMain.frm Added creation of Windows in the states as provided by sShowCmd value in RD
        
    userLevel = "open" ' return to default
    
    If selectedIconIndex <> 999 Then
        If targetType = "none" Then
            initiatedProcessTimer.Enabled = False
            processTimer.Enabled = False
            
            sDockIcons(selectedIconIndex).ProcessRunning = "True" 'this will be a boolean later 'this will be a boolean later
            sDockIcons(selectedIconIndex).InitiatedProcess = sDockIcons(selectedIconIndex).Command
            Call checkDockProcessesRunning ' trigger a test of all running processes
            
            Call enableInitiatedProcessTimer
            'processTimer.Enabled = True ' not commented by me during this test
        Else
            ' turn off the two timers that auto populate the arrays that show whether the explorer instances are running
            initiatedExplorerTimer.Enabled = False
            explorerTimer.Enabled = False
            
            sDockIcons(selectedIconIndex).InitiatedExplorer = sDockIcons(selectedIconIndex).Command
            sDockIcons(selectedIconIndex).ExplorerRunning = "True" 'this will be a boolean later
            Call checkExplorerRunning
            
            ' turn the two timers that auto populate the arrays back on again
            Call enableInitiatedExplorerTimer
            Call enableExplorerTimer ' dean RAM
        End If
    End If
    
    
    ' call up a dialog box if required
    If sUseDialogAfter = "1" Then
        'MsgBox sTitle & " Command Issued - " & sCommand, vbSystemModal + vbExclamation, "SteamyDock Confirmation Message"
        ' .43 DAEB 01/04/2021 frmMain.frm Replaced the modal msgbox with the non-modal form
        'MessageBox Me.hwnd, sTitle & " Command Issued - " & sCommand, "SteamyDock Confirmation Message", vbOKOnly + vbExclamation
        ans = msgBoxA(sDockIcons(selectedIconIndex).Title & " Command Issued - " & thisCommand, vbOKOnly, "SteamyDock Confirmation Message", False)
    End If
    
    
   On Error GoTo 0
   Exit Sub

shellExecuteWithDialog_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure shellExecuteWithDialog of Form dock"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : shellCommand
' Author    : beededea
' Date      : 31/01/2021
' Purpose   : handler for shell command allowing a subsequent dialog to be initiated
'---------------------------------------------------------------------------------------
'
Private Sub shellCommand(ByVal shellparam1 As String, Optional ByVal windowState As Integer = 1, Optional targetType As String = "none")

    Dim sUseDialogAfter As String
    Dim sAutoHideDock As String
    ' Dim stringKeyValue As String
    
    ' stringKeyValue =  CStr(selectedIconIndex)
        
    On Error GoTo shellCommand_Error
        
    sUseDialogAfter = sDockIcons(selectedIconIndex).UseDialogAfter
    sAutoHideDock = sDockIcons(selectedIconIndex).AutoHideDock
    
    '.nn Added new check box to allow autohide of the dock prior to launch of the chosen app
    If sAutoHideDock = "1" Then
        'MessageBox Me.hwnd, sTitle & " Hiding the dock ", "SteamyDock Confirmation Message", vbOKOnly + vbExclamation
        Call HideDockNow
    End If
    
    ' .67 DAEB 01/05/2021 frmMain.frm Added creation of Windows in the states as provided by sShowCmd value in RD
    ' run the selected program
    If windowState = 0 Then windowState = 1
    If windowState = 1 Then Call Shell(shellparam1, vbNormalFocus)
    If windowState = 2 Then Call Shell(shellparam1, vbMinimizedFocus)
    If windowState = 3 Then Call Shell(shellparam1, vbMaximizedFocus)
    
    userLevel = "open" ' return to default
    
    If targetType = "none" Then
        initiatedProcessTimer.Enabled = False
        processTimer.Enabled = False
        
        sDockIcons(selectedIconIndex).InitiatedProcess = sDockIcons(selectedIconIndex).Command
        Call checkDockProcessesRunning ' trigger a test of all running processes
        
        Call enableInitiatedProcessTimer
        Call enableProcessTimer
    Else
        ' turn off the two timers that auto populate the arrays that show whether the explorer instances are running
        initiatedExplorerTimer.Enabled = False
        explorerTimer.Enabled = False
        
        sDockIcons(selectedIconIndex).InitiatedExplorer = sDockIcons(selectedIconIndex).Command
        sDockIcons(selectedIconIndex).ExplorerRunning = "True" 'this will be a boolean later
        Call checkExplorerRunning
        
        ' turn the two timers that auto populate the arrays back on again
        Call enableInitiatedExplorerTimer
        Call enableExplorerTimer ' dean RAM
    End If

    ' call up a dialog box if required
    If sUseDialogAfter = "1" Then
        ' .43 DAEB 01/04/2021 frmMain.frm Replaced the modal msgbox with the non-modal form
        MessageBox Me.hWnd, sDockIcons(selectedIconIndex).Title & " Command Issued - " & sDockIcons(selectedIconIndex).Command, "SteamyDock Confirmation Message", vbOKOnly + vbExclamation
    End If

   On Error GoTo 0
   Exit Sub

shellCommand_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure shellCommand of Form dock"
End Sub

''---------------------------------------------------------------------------------------
'' Procedure : DrawTheText
'' Author    : beededea
'' Date      : 07/04/2020
'' Purpose   : draws any text onto the device with the characteristics required
''---------------------------------------------------------------------------------------
''
'Private Sub DrawTheText(ByVal strText As String, ByVal YTop As Single, ByVal XLeft As Single, ByVal textWidth As Integer, Optional ByVal strFont As String = "Tahoma", Optional ByVal bytFontSize As Byte, Optional ByVal bytBorderSize As Byte = 1)
'    Dim borderRGBColour As Long: borderRGBColour = 0
'    Dim borderARGBColour As Long: borderARGBColour = 0
'    Dim borderOpacity As Integer: borderOpacity = 0
'    Dim strFontRGBColour As String: strFontRGBColour = vbNullString
'    Dim strBorderRGBColour As String: strBorderRGBColour = vbNullString
'    Dim strShadowRGBColour As String: strShadowRGBColour = vbNullString
'    Dim fontRGBColour As Long: fontRGBColour = 0
'    Dim fontARGBColour As Long: fontARGBColour = 0
'    Dim shadowRGBColour As Long: shadowRGBColour = 0
'    Dim shadowARGBColour As Long: shadowARGBColour = 0
'    Dim shadowOpacity As Integer: shadowOpacity = 0
'    Dim fontOpacity As Integer: fontOpacity = 0
'    Dim rctTextBottom As Integer: rctTextBottom = 0
'
'    On Error GoTo DrawTheText_Error
'
'    rctTextBottom = 64
'
'    Call GdipCreateFromHDC(dcMemory, lngFont)
'    Call GdipCreateFontFamilyFromName(StrConv(strFont, vbUnicode), 0, lngFontFamily)
'
'    ' if the font has bold then we can handle that here
'    Call GdipCreateFont(lngFontFamily, bytFontSize, FontStyleRegular, UnitPoint, lngCurrentFont)
'
'    Call GdipCreateStringFormat(0, 0, lngFormat)
'    Call GdipSetStringFormatAlign(lngFormat, StringAlignmentCenter)
'    Call GdipSetStringFormatLineAlign(lngFormat, StringAlignmentNear)
'
'
'    'do the shadow first
'    ' convert decimal colour to ARGB (opacity then RGB)
'    shadowRGBColour = rDFontShadowColor
'    shadowOpacity = 255 * Val(rDFontShadowOpacity) / 100
'    shadowARGBColour = Color_RGBtoARGB(shadowRGBColour, shadowOpacity) 'shadowOpacity)
'
'    Call GdipCreateSolidFill(shadowARGBColour, lngBrush)
'    rctText.Left = XLeft + 3
'    rctText.Top = YTop + 3
'    rctText.Right = textWidth ' Me.ScaleWidth
'    rctText.Bottom = rctTextBottom
'    Call GdipDrawString(lngFont, StrConv(strText, vbUnicode), Len(strText), lngCurrentFont, rctText, lngFormat, lngBrush) ' Cairo.DrawText
'
'
'    ' Draw the border around the text
'
'    ' set the colour for all the borders
'    ' convert decimal colour to ARGB (opacity then RGB)
'    borderRGBColour = rDFontOutlineColor ' an RGB long required by GDI conversion tools
'    borderOpacity = 255 * Val(rDFontOutlineOpacity) / 100
'    borderARGBColour = Color_RGBtoARGB(borderRGBColour, borderOpacity) ' borderOpacity)
'
'    Call GdipCreateSolidFill(borderARGBColour, lngBrush)  ' This API requires ARGB format
'
'    ' border to the left
'    rctText.Left = XLeft - bytBorderSize
'    rctText.Top = YTop
'    rctText.Right = textWidth
'    rctText.Bottom = rctTextBottom
'    Call GdipDrawString(lngFont, StrConv(strText, vbUnicode), Len(strText), lngCurrentFont, rctText, lngFormat, lngBrush) ' Cairo.DrawText
'
'    ' border to the right
'    rctText.Left = XLeft + bytBorderSize
'    rctText.Top = YTop
'    rctText.Right = textWidth
'    rctText.Bottom = rctTextBottom
'    Call GdipDrawString(lngFont, StrConv(strText, vbUnicode), Len(strText), lngCurrentFont, rctText, lngFormat, lngBrush) ' Cairo.DrawText
'
'    ' border to the top
'    rctText.Left = XLeft
'    rctText.Top = YTop - bytBorderSize
'    rctText.Right = textWidth
'    rctText.Bottom = rctTextBottom
'    Call GdipDrawString(lngFont, StrConv(strText, vbUnicode), Len(strText), lngCurrentFont, rctText, lngFormat, lngBrush) ' Cairo.DrawText
'
'    ' border to the bottom
'    rctText.Left = XLeft
'    rctText.Top = YTop + bytBorderSize
'    rctText.Right = textWidth
'    rctText.Bottom = rctTextBottom
'    Call GdipDrawString(lngFont, StrConv(strText, vbUnicode), Len(strText), lngCurrentFont, rctText, lngFormat, lngBrush) ' Cairo.DrawText
'
'
'
'
'    ' Now draw the text
'
'    ' set the colour for the text itself
'    ' convert RD decimal colour to ARGB (opacity followed by RGB)
'
'    fontRGBColour = rDFontColor ' an RGB long required by GDI conversion tools
'    fontOpacity = 255 * Val(sDFontOpacity) / 100
'    fontARGBColour = Color_RGBtoARGB(fontRGBColour, fontOpacity) ' wants a RGB long and gives a long.
'
'    Call GdipCreateSolidFill(fontARGBColour, lngBrush)
'
'    rctText.Left = XLeft
'    rctText.Top = YTop
'    rctText.Right = textWidth
'    rctText.Bottom = rctTextBottom
'
'    'legend =      graphic bitmap, StringToDraw, lengthOfTheStringToDraw, chosenFont, layoutRectangle, StringFormat As Long, brush As Long
'    Call GdipDrawString(lngFont, StrConv(strText, vbUnicode), Len(strText), lngCurrentFont, rctText, lngFormat, lngBrush) ' Cairo.DrawText
'
'    Call GdipDeleteStringFormat(lngFormat)
'    Call GdipDeleteFont(lngCurrentFont)
'    Call GdipDeleteFontFamily(lngFontFamily)
'    Call GdipDeleteBrush(lngBrush)
'    Call GdipDeleteGraphics(lngFont)
'
'   On Error GoTo 0
'   Exit Sub
'
'DrawTheText_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure DrawTheText of Form dock"
'
'End Sub





        
'---------------------------------------------------------------------------------------
' Procedure : startRunTimer
' Author    : beededea
' Date      : 09/02/2023
' Purpose   :
'---------------------------------------------------------------------------------------
'
 Public Sub startRunTimer()
    Dim answer As VbMsgBoxResult: answer = vbNo
    Dim rmessage As String: rmessage = vbNullString
    Dim sUseDialog As String
    Dim sSecondApp As String
    Dim sRunSecondAppBeforehand As String
    Dim sAppToTerminate As String
    ' Dim stringKeyValue As String
    
    ' stringKeyValue =  CStr(selectedIconIndex)
  
    On Error GoTo startRunTimer_Error
  
    sUseDialog = sDockIcons(selectedIconIndex).UseDialog
    sSecondApp = sDockIcons(selectedIconIndex).SecondApp
    sRunSecondAppBeforehand = sDockIcons(selectedIconIndex).RunSecondAppBeforehand
    sAppToTerminate = sDockIcons(selectedIconIndex).AppToTerminate
    
    ' if the process to kill is named then kill it before running the main process associated with the icon
    
    If sAppToTerminate <> vbNullString Then
        If fFExists(sAppToTerminate) Then
            checkAndKill sAppToTerminate, False, False, False
        End If
    End If
    
    ' if there is a second app to run beforehand
    ' run the second app
     If sSecondApp <> vbNullString And sRunSecondAppBeforehand = "1" Then
        If sUseDialog = "1" Then
            rmessage = "Are you sure you wish to run the associated second application? - " & sDockIcons(selectedIconIndex).Title & "?" & vbCr & sSecondApp
            answer = MsgBox(rmessage, vbYesNo)
            'answer = msgBoxA(rmessage, vbYesNo, "SteamyDock Confirmation Message", False)
            
            If answer = vbNo Then
                Exit Sub
            End If
        End If
        If fFExists(sSecondApp) Then ' .78 DAEB 21/05/2021 frmMain.frm Added new field for second program to be run
            delayRunTimer.Enabled = True
        End If
    End If

    ' commence the runTimer to activate the main program
    runTimer.Enabled = True
    '
    ' if there is a second app to run afterward
    ' run the selected program
    If sSecondApp <> vbNullString And sRunSecondAppBeforehand <> "" Then
        If sUseDialog = "1" Then
            rmessage = "Are you sure you wish to run the associated second application? - " & sDockIcons(selectedIconIndex).Title & "?" & vbCr & sSecondApp
            answer = MsgBox(rmessage, vbYesNo)
            'answer = msgBoxA(rmessage, vbYesNo, "SteamyDock Confirmation Message", False)
            If answer = vbNo Then
                Exit Sub
            End If
        End If
        If fFExists(sSecondApp) Then ' .78 DAEB 21/05/2021 frmMain.frm Added new field for second program to be run
            delayRunTimer.Enabled = True
        End If
    End If
    
    tmrInsideDockTester.Enabled = True
    animateTimer.Enabled = True
    
    On Error GoTo 0
    Exit Sub

startRunTimer_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure startRunTimer of Form dock"
            Resume Next
          End If
    End With
 End Sub

        
'---------------------------------------------------------------------------------------
' Procedure : runTimer
' Author    : beededea
' Date      : 07/04/2020
' Purpose   : calls the subroutine that runs the actual command from the selected icon
'---------------------------------------------------------------------------------------
'
Private Sub runTimer_Timer()

    On Error GoTo runTimer_Error
    
    runTimer.Enabled = False
    Call runCommand("run", "")  ' added new parameter to allow override ref: .68

    ' if the second app flag is set and the run beforehand isn't then it means that another app is scheduled to run afterwards so don't clear the selectedIconIndex
    If sDockIcons(selectedIconIndex).SecondApp <> "" And sDockIcons(selectedIconIndex).RunSecondAppBeforehand <> "1" Then
        selectedIconIndex = selectedIconIndex
    Else
        selectedIconIndex = 999 ' sets the icon to bounce index to something that will never occur
    End If

   On Error GoTo 0
   Exit Sub

runTimer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure runTimer of Form dock"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : delayRunTimer_Timer
' Author    : beededea
' Date      : 22/12/2022
' Purpose   : The timer is 3 seconds, starts the secondary program after the first run.
'---------------------------------------------------------------------------------------
'
Private Sub delayRunTimer_Timer()

    Dim sSecondApp As String
        
    On Error GoTo delayRunTimer_Timer_Error
    
    If selectedIconIndex = 999 Then Exit Sub

    sSecondApp = sDockIcons(selectedIconIndex).SecondApp
    
    delayRunTimerCount = delayRunTimerCount + 1
    If delayRunTimerCount >= 1 Then
        delayRunTimer.Enabled = False
        delayRunTimerCount = 0
        Call runCommand("run", sSecondApp)
    End If
    
    selectedIconIndex = 999 ' sets the icon to bounce index to something that will never occur

    On Error GoTo 0
    Exit Sub

delayRunTimer_Timer_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure delayRunTimer_Timer of Form dock"
            Resume Next
          End If
    End With
End Sub

' .72 DAEB 06/05/2021 frmMain.frm Created two timers that controls the bouncing when the icon is clicked, replacing the old timers
'---------------------------------------------------------------------------------------
' Procedure : bounceDownTimer_Timer
' Author    : beededea
' Date      : 11/05/2021
' Purpose   : 'timer that controls the bounce Downward when the icon is clicked
'---------------------------------------------------------------------------------------
'
Private Sub bounceDownTimer_Timer()
    Dim bvalue As Double: bvalue = 0
    Dim sQuickLaunch As String
    ' Dim stringKeyValue As String
    
    ' stringKeyValue =  CStr(selectedIconIndex)
    
    On Error GoTo bounceDownTimer_Timer_Error
    
    sQuickLaunch = sDockIcons(selectedIconIndex).QuickLaunch
    
    ' first type of animation using a tall double bounce
    If rDIconActivationFX = "1" Then

        bounceCounter = bounceCounter - 4
    
        bvalue = BounceIn(bounceCounter / bounceZone) ' uses the same bounce IN type as the bounce IN
        bounceHeight = bounceZone * bvalue
    
        If bounceCounter <= 0 Then
            bounceHeight = 0
            bounceCounter = 0
            bounceDownTimer.Enabled = False
            If Val(sQuickLaunch) = 0 Then
                ' .11 DAEB 21/05/2021 common.bas Added new field for second program to be run
                'runTimer.Enabled = True
                Call startRunTimer
            End If
        End If
    End If

    ' second type of animation, a simple bounce up and down
    If rDIconActivationFX = "2" Then
        bounceDownTimer.Interval = 30
        bounceCounter = bounceCounter - sDBounceStep
        If bounceTimerRun = 2 Then bounceUpTimer.Interval = sDBounceInterval * 3
        If bounceTimerRun = 4 Then bounceUpTimer.Interval = sDBounceInterval * 4
        bounceHeight = bounceCounter
        If bounceCounter <= 0 And bounceTimerRun = 2 Then
            bounceTimerRun = bounceTimerRun + 1
            If Val(sQuickLaunch) = 0 Then
                ' .11 DAEB 21/05/2021 common.bas Added new field for second program to be run
                 Call startRunTimer
                 ' runTimer.Enabled = True  ' .77 DAEB 20/05/2021 frmMain.frm Added new check box to allow a quick launch of the chosen app
            End If
            bounceUpTimer.Enabled = True
            bounceDownTimer.Enabled = False
        End If
    
        If bounceCounter <= 0 And bounceTimerRun = 4 Then
            bounceCounter = 0
            bounceTimerRun = bounceTimerRun + 1
            bounceUpTimer.Enabled = True
            bounceDownTimer.Enabled = False
        End If
    End If



    On Error GoTo 0
    Exit Sub

bounceDownTimer_Timer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure bounceDownTimer_Timer of Form dock"
End Sub
' .72 DAEB 06/05/2021 frmMain.frm Created two timers that controls the bouncing when the icon is clicked, replacing the old timers
'---------------------------------------------------------------------------------------
' Procedure : bounceUpTimer
' Author    : beededea
' Date      : 07/04/2020
' Purpose   : timer that controls the bounceUpward when the icon is clicked
'---------------------------------------------------------------------------------------
'
Private Sub bounceUpTimer_Timer()
   
    Dim sQuickLaunch As String
    Dim bvalue As Double: bvalue = 0
    ' Dim stringKeyValue As String
    
    ' stringKeyValue =  CStr(selectedIconIndex)
      
    On Error GoTo bounceUpTimer_Error
   
    sQuickLaunch = sDockIcons(selectedIconIndex).QuickLaunch
    
    If rDIconActivationFX = "0" Then ' no icon animation at all
        bounceUpTimer.Enabled = False
        Call startRunTimer
        'runTimer.Enabled = True
        Exit Sub
    End If
    
    If Val(sQuickLaunch) = 1 Then
        ' .11 DAEB 21/05/2021 common.bas Added new field for second program to be run
         bounceUpTimer.Enabled = False
         Call startRunTimer
         'runTimer.Enabled = True  ' .77 DAEB 20/05/2021 frmMain.frm Added new check box to allow a quick launch of the chosen app
         Exit Sub
    End If

    If rDIconActivationFX = "1" Then
        
        bounceCounter = bounceCounter + 4
    
        bvalue = BounceIn(bounceCounter / bounceZone)
        bounceHeight = bounceZone * bvalue
    
        If bounceCounter >= bounceZone Then
            bounceUpTimer.Enabled = False
            bounceDownTimer.Enabled = True
'            If Val(sQuickLaunch) = 1 Then
'                runTimer.Enabled = True  ' .77 DAEB 20/05/2021 frmMain.frm Added new check box to allow a quick launch of the chosen app
'            End If
        End If
    End If
    
    
    If rDIconActivationFX = "2" Then
        bounceUpTimer.Interval = 30
        bounceCounter = bounceCounter + sDBounceStep
        If bounceTimerRun = 3 Then bounceUpTimer.Interval = sDBounceInterval * 5
        bounceHeight = bounceCounter
        
        If bounceCounter >= 50 Then
            bounceTimerRun = bounceTimerRun + 1
            bounceUpTimer.Enabled = False
            bounceDownTimer.Enabled = True
        End If
    
        If bounceTimerRun = 5 Then
            bounceCounter = 0
            bounceTimerRun = 1
            bounceUpTimer.Enabled = False
            bounceDownTimer.Enabled = False
            bounceUpTimer.Interval = 10
            bounceDownTimer.Interval = 10
'            If Val(sQuickLaunch) = 1 Then
'                runTimer.Enabled = True  ' .77 DAEB 20/05/2021 frmMain.frm Added new check box to allow a quick launch of the chosen app
'            End If
        End If
    End If
    
    

   On Error GoTo 0
   Exit Sub

bounceUpTimer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure bounceUpTimer of Form dock"
    
End Sub


''---------------------------------------------------------------------------------------
'' Procedure : bounceDownTimer
'' Author    : beededea
'' Date      : 19/04/2020
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Private Sub bounceDownTimer_Timer()
'   On Error GoTo bounceDownTimer_Error
'   'If debugflg = 1 Then debugLog "%bounceDownTimer"
'
''    bounceCounter = bounceCounter - sDBounceStep
''    If bounceTimerRun = 2 Then bounceUpTimer.Interval = sDBounceInterval * 3
''    If bounceTimerRun = 4 Then bounceUpTimer.Interval = sDBounceInterval * 4
''
''    If bounceCounter <= 0 And bounceTimerRun = 2 Then
''        bounceTimerRun = bounceTimerRun + 1
''        runTimer.Enabled = True ' the runtimer start used to be here but occasionally an app will take time to start and a delay is introduced into the bounce animation
''        bounceUpTimer.Enabled = True
''        bounceDownTimer.Enabled = False
''    End If
''
''    If bounceCounter <= 0 And bounceTimerRun = 4 Then
''        bounceCounter = 0
''        bounceTimerRun = bounceTimerRun + 1
''        bounceUpTimer.Enabled = True
''        bounceDownTimer.Enabled = False
''    End If
'
'   On Error GoTo 0
'   Exit Sub
'
'bounceDownTimer_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure bounceDownTimer of Form dock"
'
'End Sub

'
'---------------------------------------------------------------------------------------
' Procedure : setInitialStartPoint
' Author    : beededea
' Date      : 07/04/2020
' Purpose   : used to determine the initial dock start position for the small icon display only
'---------------------------------------------------------------------------------------
'
Private Sub setInitialStartPoint()

    Dim proportionalOffset As Long: proportionalOffset = 0
    Dim hOffsetPxls As Long: hOffsetPxls = 0
    Dim dockUpPartPxls As Long: dockUpPartPxls = 0
    
    ' set the starting point for the icons to be drawn
    On Error GoTo setInitialStartPoint_Error

    'If debugflg = 1 Then debugLog "%" & "setInitialStartPoint"


    If dockPosition = vbBottom Then
        screenHorizontalEdge = screenHeightPixels ' .73 DAEB 11/05/2021 frmMain.frm  sngBottom renamed to screenHorizontalEdge
        
        If dockSlidOut = True Then
            dockDrawingYPositionPxls = (screenHeightPixels - 10) ' 10 pixels above the bottom of the screen ' .nn
        Else
            '  taking into account the largest icons size
            dockUpPartPxls = (screenHeightPixels) - iconSizeLargePxls
            ' the dock expanded (uppermost) position taking into account the dock vertical offset as defined by the user
            dockDrawingYPositionPxls = dockUpPartPxls - (Val(rDvOffset)) - rdDefaultYPos
        End If

    End If
    
    If dockPosition = vbtop Then ' .nn STARTS
        screenHorizontalEdge = 0 ' .nn 'the top of the screen, position 0
        
        If dockSlidOut = True Then ' if the dock has slid out then we need to expose just the first 10 pixels of the dock
            dockDrawingYPositionPxls = 10
        Else
            ' the dock furthest out position from the top of the screen taking into account the dock vertical offset as defined by the user
            dockDrawingYPositionPxls = Val(rDvOffset) + rdDefaultYPos
            
        End If
         ' .nn ENDS
    End If
    
    ' calculate the whole dock width
    normalDockWidthPxls = (rdIconUpperBound * iconSizeSmallPxls)
    ' calculate the mid point
    hOffsetPxls = ((screenWidthPixels - normalDockWidthPxls) / 2)
    ' calculate the left position from the mid point including user-specified offset
    proportionalOffset = hOffsetPxls + (hOffsetPxls * (Val(rDOffset) / 100))
    leftMostIconXPositionPxls = proportionalOffset

    iconPosLeftPxls = leftMostIconXPositionPxls ' rDOffset
'    sDockIcons(1).X = leftMostIconXPositionPxls  ' new positioning code

   On Error GoTo 0
   Exit Sub

setInitialStartPoint_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure setInitialStartPoint of Form dock"
End Sub




'---------------------------------------------------------------------------------------
' Procedure : shutDownGDIP
' Author    : beededea
' Date      : 08/04/2020
' Purpose   : shutdown GDIP
'---------------------------------------------------------------------------------------
'
Public Sub shutDownGDIP()
   On Error GoTo shutDownGDIP_Error

    Call SelectObject(dcMemory, hOldBmp) ' releases memory for GDI handles
    Call DeleteObject(hBmpMemory)  ' the existing bitmap deleted
    Call ReleaseDC(dock.hWnd, dcMemory)
    Call DeleteDC(dcMemory)
    
    If gdipFullScreenBitmap Then
        Call GdipReleaseDC(gdipFullScreenBitmap, dcMemory)
        Call GdipDeleteGraphics(gdipFullScreenBitmap)
    End If
    If iconBitmap Then Call GdipDisposeImage(iconBitmap)
    If lngGDI Then Call GdiplusShutdown(lngGDI)

   On Error GoTo 0
   Exit Sub

shutDownGDIP_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure shutDownGDIP of Form dock"

End Sub




'---------------------------------------------------------------------------------------
' Procedure : processTimer
' Author    : beededea
' Date      : 11/04/2020
' Purpose   : checks whether the listed processes are currently running every 5-65 secs (10 by default)
'---------------------------------------------------------------------------------------
'
Private Sub processTimer_Timer()
   On Error GoTo processTimer_Error
   
   Call checkDockProcessesRunning

   On Error GoTo 0
   Exit Sub

processTimer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure processTimer of Form dock"
End Sub






''---------------------------------------------------------------------------------------
'' Procedure : checkQuestionMark
'' Author    : beededea
'' Date      : 16/04/2021
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Public Sub checkQuestionMark(ByVal key As String, ByRef FileName As String, ByVal Size As Byte)
'    Dim filestring As String: filestring = vbNullString
'    Dim suffix As String: suffix = vbNullString
'    Dim qPos As Integer: qPos = 0
'
'    ' does the string contain a ? if so it probably has an embedded .ICO
'    On Error GoTo checkQuestionMark_Error
'
''    qPos = InStr(1, FileName, "?")
''    If qPos <> 0 Then
''        ' extract the string before the ? (qPos)
''        filestring = Mid$(FileName, 1, qPos - 1)
''    End If
'
'    ' test the resulting filestring exists
'    If fFExists(filestring) Then
'        ' extract the suffix
'        suffix = ExtractSuffixWithDot(filestring)
'        ' test as to whether it is an .EXE or a .DLL
'        If InStr(1, ".exe,.dll", LCase(suffix)) <> 0 Then
'
'            Call fExtractEmbeddedPNGFromEXe(filestring, hiddenForm.hiddenPicbox, Size, True)
'        Else
'            ' the file may have a ? in the string but does not match otherwise in any useful way
'            FileName = sdAppPath & "\icons\" & "help.png" ' .12 25/01/2021 DAEB Change to sdAppPath
'        End If
'    Else
'        Exit Sub
'    End If
'
'   On Error GoTo 0
'   Exit Sub
'
'checkQuestionMark_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure checkQuestionMark of Form dock"
'End Sub





''---------------------------------------------------------------------------------------
'' Procedure : GetShortcutInfoNET
'' Author    : beededea
'' Date      : 17/04/2021
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Public Function GetShortcutInfoNET(ByVal ShortcutPath As String) As String
'
'    Dim Begin As Long: Begin = 0
'    Dim EndV As Long: EndV = 0
'    Dim FileInfoStartsAt As Long: FileInfoStartsAt = 0
'    Dim FileOffset As Long: FileOffset = 0
'    Dim FirstPart As String: FirstPart = vbNullString
'    Dim flags As Long: flags = 0
'    Dim fileH As Long: fileH = 0
'    Dim Offset As Integer: Offset = 0
'    Dim Link As String: Link = vbNullString
'    Dim LinkTarget As String: LinkTarget = vbNullString
'    Dim PathLength As Long: PathLength = 0
'    Dim SecondPart As String: SecondPart = vbNullString
'    Dim TotalStructLength As Long: TotalStructLength = 0
'
'   On Error GoTo GetShortcutInfoNET_Error
'
'   fileH = FreeFile()
'   If Dir$(ShortcutPath, vbNormal) = vbNullString Then Error 53
'
'   Open ShortcutPath For Binary Lock Read Write As fileH
'      Seek #fileH, &H15
'      Get #fileH, , flags
'      If (flags And &H1) = &H1 Then
'         Seek #fileH, &H4D
'         Get #fileH, , Offset
'         Seek #fileH, Seek(fileH) + Offset
'      End If
'
'      FileInfoStartsAt = Seek(fileH) - 1
'      Get #fileH, , TotalStructLength
'      Seek #fileH, Seek(fileH) + &HC
'      Get #fileH, , FileOffset
'      Seek #fileH, FileInfoStartsAt + FileOffset + 1
'
'      PathLength = (TotalStructLength + FileInfoStartsAt) - Seek(fileH) - 1
'      LinkTarget = Input$(PathLength, fileH)
'      Link = LinkTarget
'
'      Begin = InStr(Link, vbNullChar & vbNullChar)
'      If Begin > 0 Then
'         EndV = InStr(Begin + 2, Link, "\\")
'         EndV = InStr(EndV, Link, vbNullChar) + 1
'
'         FirstPart = Mid$(Link, 1, Begin - 1)
'         SecondPart = Mid$(Link, EndV)
'
'         GetShortcutInfoNET = FirstPart & SecondPart
'         Exit Function
'      End If
'
'      GetShortcutInfoNET = Link
'      Exit Function
'   Close fileH
'
'GetShortcutInfoNET = vbNullString
'
'   On Error GoTo 0
'   Exit Function
'
'GetShortcutInfoNET_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure GetShortcutInfoNET of Form dock"
'End Function






'---------------------------------------------------------------------------------------
' Procedure : drawSmallStaticIcons
' Author    : beededea
' Date      : 28/07/2020
' Purpose   : Displays small icons from the small image stored in the icon class collection.
'---------------------------------------------------------------------------------------
'
Public Sub drawSmallStaticIcons()

    Dim useloop As Integer
    Dim dockSkinStart As Long
    Dim dockSkinWidth As Long
    
    On Error GoTo drawSmallStaticIcons_Error

    ' return the dock start point when small, retained here for monitor size changes
    Call setInitialStartPoint '
    
    ' Check bDrawn so the program doesn't redraw the whole icon picture more than once
    If bDrawn = False Then
                                            
        Call createNewGDIPBitmap ' clears the whole previously drawn image section and the animation continues
    
        If rDtheme <> vbNullString And rDtheme <> "Blank" Then Call applyThemeSkinToDock(True)
                
        ' set the size and initial position of all icons in small mode, setting public vars
        Call setTheSmallIconMetrics
        
        ' this loop redraws all the icons at the same small size after the mouse has left the icon area
        For useloop = iconArrayLowerBound To rdIconUpperBound
            
            ' display the small size icons
            Call showThisSmallIcon(useloop)
                            
            ' store the icon current position in the array
            Call storeCurrentIconPositions(useloop)
                    
            iconPosLeftPxls = iconPosLeftPxls + iconWidthPxls
'            sDockIcons(useloop).X = sDockIcons(useloop).X + iconWidthPxls ' interim
'            sDockIcons(useloop).X = sDockIcons(useloop).X + sDockIcons(useloop).Width ' new positioning code
            
        Next
        
        'debug location no.1
        'DrawTheText "Debug Watch 1 ", dockDrawingYPositionPxls, 50, 300, rDFontName, Val(Abs(rDFontSize))
        
        If IsUserAnAdmin() = 1 Then
            DrawTheText "Administrator Mode ", dockDrawingYPositionPxls, leftMostIconXPositionPxls - 100, 300, rDFontName, Val(Abs(rDFontSize))
        End If
        
        Call updateScreenUsingGDIPBitmap
            
        smallDockBeenDrawn = True
        bDrawn = True
    
    End If

   On Error GoTo 0
   Exit Sub

drawSmallStaticIcons_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure drawSmallStaticIcons of Form dock"

End Sub



'---------------------------------------------------------------------------------------
' Procedure : setTheSmallIconMetrics
' Author    : beededea
' Date      : 19/07/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub setTheSmallIconMetrics()
   On Error GoTo setTheSmallIconMetrics_Error
   
        iconPosLeftPxls = leftMostIconXPositionPxls
'       sDockIcons(1).X = leftMostIconXPositionPxls ' new positioning code
        
        normalDockWidthPxls = 0
        iconHeightPxls = iconSizeSmallPxls
        iconWidthPxls = iconSizeSmallPxls
        
        If dockPosition = vbBottom Then
            iconCurrentTopPxls = dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls
            iconCurrentBottomPxls = dockDrawingYPositionPxls + iconSizeLargePxls
        End If
        
        If dockPosition = vbtop Then
            ' NOTE: everything is inverted...
            iconCurrentTopPxls = dockDrawingYPositionPxls
        End If

   On Error GoTo 0
   Exit Sub

setTheSmallIconMetrics_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure setTheSmallIconMetrics of Form dock"
End Sub




''---------------------------------------------------------------------------------------
'' Procedure : drawSmallIconDockWithFadeEffects
'' Author    : beededea
'' Date      : 04/05/2020
'' Purpose   : Starting at a set LEFT hand side, it loops through each element in the small dictionary and adds each icon to the
''             combined image for display - no animation performed. This runs in conjunction with the tmrInsideDockTester that operates
''             at a much reduced rate to avoid overuse of the CPU.
''             It only displays small icon images from the small collection.
''---------------------------------------------------------------------------------------
''
'Public Sub drawSmallIconDockWithFadeEffects()
'    Dim useloop As Integer
'    Dim thiskey As String: thiskey = vbNullString
'    Dim dockSkinStart As Long: dockSkinStart = 0
'    Dim dockSkinWidth As Long: dockSkinWidth = 0
'
'    iconWidthPxls = iconSizeSmallPxls
'
'    On Error GoTo drawSmallIconDockWithFadeEffects_Error
'   'If debugflg = 1 Then debugLog "%drawSmallIconDockWithFadeEffects"
'
'            Call createNewGDIPBitmap
'
'            If rDtheme <> vbNullString And rDtheme <> "Blank" Then Call applyThemeSkinToDock(dockSkinStart, dockSkinWidth)
'
'            ' this loop redraws all the icons at the same small size after the mouse has left the icon area
'            For useloop = 0 To rdIconUpperBound  'File1.ListCount - 1
'
''                If dockPosition = vbbottom Then
''                    If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
''                        iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + xAxisModifier
''                    ElseIf autoSlideMode = "slidein" Then
''                        iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - xAxisModifier
''                    Else
''                        iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) '.nn
''                    End If
''                End If
''                If dockPosition = vbtop Then
''                    ' .nn
''                    If autoSlideMode = "slideout" Then 'slideout is the default but if the slider timer is not running then xAxisModifier = 0
''                        'iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + xAxisModifier
''                    ElseIf autoSlideMode = "slidein" Then
''                        iconCurrentTopPxls = dockDrawingYPositionPxls - xAxisModifier
''                        'iconCurrentTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - xAxisModifier
''                    Else
''                        iconCurrentTopPxls = dockDrawingYPositionPxls - xAxisModifier
''                    End If
''
''                End If
'
'                ' NOTE: re-using the subroutine that is normally used to put small icons to the left shown in small mode
'                ' used here instead to resize all icons
'
'                Call sizeEachSmallIconToLeft(useloop, rdIconUpperBound, True)
'
'                ' display the small size icons
'                Call updateDisplayUsingSmallIcon(useloop)
'
'                ' store the icon current position in the array
'                Call storeCurrentIconPositions(useloop)
'
'                iconPosLeftPxls = iconPosLeftPxls + iconWidthPxls
'            Next useloop
'
'       DrawTheText "iconCurrentTopPxls " & iconCurrentTopPxls, 440, 50, 300, rDFontName, Val(Abs(rDFontSize))
''       DrawTheText "tmrInsideDockTester.interval " & tmrInsideDockTester.Interval, 460, 50, 300, rDFontName, Val(Abs(rDFontSize))
'
'
'   On Error GoTo 0
'   Exit Sub
'
'drawSmallIconDockWithFadeEffects_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure drawSmallIconDockWithFadeEffects of Form dock"
'End Sub


'            'section width in pixels
'            animSectPixelWidth = (rDZoomWidth * (rdIconMax / 2)) / 2 ' the max icon pixel width /2 multiplied by the number of animated icons
'            animSectTwipWidth = animSectPixelWidth * screenTwipsPerPixelX  '
'
'            ' distance of the current icon from the centre of the section in twips
'            h = (apiMouse.X * screenTwipsPerPixelX) - iconPosLeftTwips(startAnimSec)
'
'            'proportion of the current icon from the centre of the section
'            animateStep = h / animSectTwipWidth
'            If animateStep >= 1 Then animateStep = 1
'
'            'the closer to the centre of the section the larger the icon until reaches maxbytesize
'            'no smaller than minbytesize
'
'            'animateStep = ( / (2 * screenTwipsPerPixelX)
'
'            iconHeightPxls = iconSizeLargePxls * animateStep 'animateStep is the difference from the midpoint of the current icon in the x axis
'            iconWidthPxls = iconSizeLargePxls * animateStep
'
'            If dockPosition = vbBottom Then
'                iconCurrentTopPxls = dockDrawingYPositionPxls + iconSizeLargePxls - (iconSizeLargePxls * animateStep)
'            End If
'
'            If selectedIconIndex = iconIndex Then
'                iconCurrentTopPxls = iconCurrentTopPxls - bounceCounter
'            End If





'---------------------------------------------------------------------------------------
' Procedure : prepareArraysAndCollections
' Author    : beededea
' Date      : 02/05/2020
' Purpose   : resize arrays and load the images into the collections
'---------------------------------------------------------------------------------------
'
Public Sub prepareArraysAndCollections()
    Dim useloop As Integer: useloop = 0
    Dim largeKey As String: largeKey = vbNullString
    Dim smallKey As String: smallKey = vbNullString
    Dim overallIconOpacity As Integer: overallIconOpacity = 0
    Dim thisOpacity As Single: thisOpacity = 0
    Dim thisBitmap As Long
    
    On Error GoTo prepareArraysAndCollections_Error
    
    If debugflg = 1 Then debugLog "% sub prepareArraysAndCollections"
    
    'this routine adds the additional images that the dock uses, not the icons but the decoration
    Call loadAdditionalImagestoDictionary
    
    ' now load the user specified icons to the icon collection class

    For useloop = iconArrayLowerBound To rdIconUpperBound

        ' create multiple icon instances using the cwMainIcon class with a text key based upon a short word and a numeric value useloop
        ' Later when we want to insert we use the ID to identify the icon not the key, we are now using a positional collection
        ' and so referencing by keys is less important.
        
        Call createDockIcons(useloop)
                
        overallIconOpacity = Val(rDIconOpacity) ' overall icon opacity of all icons

        ' we create both transparent and opaque versions of the small and large images
            
        Call resizeAndLoadSmallTransparentimages(useloop, 0, 0, iconSizeSmallPxls, iconSizeSmallPxls)
        
        Call resizeAndLoadLargeTransparentimages(useloop, 0, 0, iconSizeLargePxls, iconSizeLargePxls)
                
        Call resizeAndLoadSmallOpaqueImages(useloop, 0, 0, iconSizeSmallPxls, iconSizeSmallPxls)
        
        Call resizeAndLoadLargeOpaqueImages(useloop, 0, 0, iconSizeLargePxls, iconSizeLargePxls)
        
        ' check to see if each process is running and store the result away - this is also run on a 10s timer
        sDockIcons(useloop).ExplorerRunning = isExplorerRunning(sDockIcons(useloop).Command)
        sDockIcons(useloop).ProcessRunning = CStr(IsRunning(sDockIcons(useloop).Command))

    Next useloop


   On Error GoTo 0
   Exit Sub

prepareArraysAndCollections_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure prepareArraysAndCollections of Form dock"

End Sub

'---------------------------------------------------------------------------------------
' Procedure : resizeAndLoadLargeOpaqueImages
' Author    : beededea
' Date      : 16/10/2026
' Purpose   : now cache all the images to the collection at the larger size
'---------------------------------------------------------------------------------------
'
Public Sub resizeAndLoadLargeOpaqueImages(ByVal Key As String, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long, Optional ByVal thiskey As String)
    Dim thisOpacity As Single: thisOpacity = 0
    Dim thisBitmap As Long 'longptr or removed
    
    On Error GoTo resizeAndLoadLargeOpaqueImages_Error

    thisOpacity = 100
     
    ' the key is genrally a simple positional key, ie derived from the position in the collection from 1-120, eg 4. The override key is only for newly added icons via the menu or drag and drop to ensure uniqueness of the key
    ' even though the item will be dropped positionally into the collection. The item above will still retain the key 4 so the new item will need a unique key
    ' It is a complex unique key that exists only during the lifetime of the program.
     
    ' key override
    If thiskey <> "" Then
        Key = thiskey
    End If

    If fFExists(sDockIcons(Key).FileName) Then
        If readEmbeddedIcons = True And ExtractSuffix(sDockIcons(Key).FileName) = "exe" And rDRetainIcons = "1" Then  '
            ' bSuccess = fExtractEmbeddedPNGFromEXe(sDockIcons(Key).FileName, hiddenForm.hiddenPicbox, iconSizeSmallPxls, True)
            'checkQuestionMark Key, sDockIcons(Key).FileNameArray(Key), iconSizeLargePxls ' if the question mark appears in the icon string - test it for validity and an embedded icon
        Else
            thisBitmap = resizeAndLoadImgToCollection(Key, sDockIcons(Key).FileName, Left, Top, Width, Height, thisOpacity, 3)
        End If
    Else
        thisBitmap = resizeAndLoadImgToCollection(Key, App.Path & "\red-X.png", Left, Top, Width, Height, thisOpacity, 3)
    End If

    On Error GoTo 0
    Exit Sub

resizeAndLoadLargeOpaqueImages_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure resizeAndLodLargeOpaqueImages of Form dock"
            
End Sub

'---------------------------------------------------------------------------------------
' Procedure : resizeAndLoadSmallOpaqueImages
' Author    : beededea
' Date      : 15/10/2026
' Purpose   : cache the images to the collection at a small size at full opacity
'---------------------------------------------------------------------------------------
'
Public Sub resizeAndLoadSmallOpaqueImages(ByVal Key As String, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long, Optional ByVal thiskey As String)
    Dim thisOpacity As Single: thisOpacity = 0
    Dim thisBitmap As Long 'longptr or removed
            
    On Error GoTo resizeAndLoadSmallOpaqueImages_Error

    thisOpacity = 100

    ' the key is genrally a simple positional key, ie derived from the position in the collection from 1-120, eg 4. The override key is only for newly added icons via the menu or drag and drop to ensure uniqueness of the key
    ' even though the item will be dropped positionally into the collection. The item above will still retain the key 4 so the new item will need a unique key
    ' It is a complex unique key that exists only during the lifetime of the program.
     
    ' key override
    If thiskey <> "" Then
        Key = thiskey
    End If
    
    If fFExists(sDockIcons(Key).FileName) Then
        ' if the global setting allows extraction of icons from DLLs then
        If readEmbeddedIcons = True And ExtractSuffix(sDockIcons(Key).FileName) = "exe" And rDRetainIcons = "1" Then  '
            ' bSuccess = fExtractEmbeddedPNGFromEXe(sDockIcons(Key).FileName, hiddenForm.hiddenPicbox, iconSizeSmallPxls, True)
            'checkQuestionMark Key, sDockIcons(Key).FileNameArray(Key), iconSizeSmallPxls ' if the question mark appears in the icon string - test it for validity and an embedded icon
        Else
            thisBitmap = resizeAndLoadImgToCollection(Key, sDockIcons(Key).FileName, Left, Top, Width, Height, thisOpacity, 2)
        End If
    Else ' if the image is not found display an 'x'
        thisBitmap = resizeAndLoadImgToCollection(Key, App.Path & "\red-X.png", Left, Top, Width, Height, thisOpacity, 2)
    End If

    On Error GoTo 0
    Exit Sub

resizeAndLoadSmallOpaqueImages_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure resizeAndLoadSmallOpaqueImages of Form dock"

End Sub



'---------------------------------------------------------------------------------------
' Procedure : resizeAndLoadLargeTransparentimages
' Author    : beededea
' Date      : 15/10/2026
' Purpose   : now cache all the images to the collection transparently at the larger size
'---------------------------------------------------------------------------------------
'
Public Sub resizeAndLoadLargeTransparentimages(ByVal Key As String, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long, Optional ByVal thiskey As String)
    Dim thisOpacity As Single: thisOpacity = 0
    Dim thisBitmap As Long 'longptr or removed
            
    On Error GoTo resizeAndLoadLargeTransparentimages_Error

    ' reduce the opacity
    thisOpacity = Val(rDIconOpacity) * 0.4
            
    ' the key is genrally a simple positional key, ie derived from the position in the collection from 1-120, eg 4. The override key is only for newly added icons via the menu or drag and drop to ensure uniqueness of the key
    ' even though the item will be dropped positionally into the collection. The item above will still retain the key 4 so the new item will need a unique key
    ' It is a complex unique key that exists only during the lifetime of the program.
     
    ' key override
    If thiskey <> "" Then
        Key = thiskey
    End If

    If fFExists(sDockIcons(Key).FileName) Then
        If readEmbeddedIcons = True And ExtractSuffix(sDockIcons(Key).FileName) = "exe" And rDRetainIcons = "1" Then  '
            ' bSuccess = fExtractEmbeddedPNGFromEXe(sFilename, hiddenForm.hiddenPicbox, iconSizeSmallPxls, True)
            'checkQuestionMark useloop, sFileNameArray(useloop), iconSizeLargePxls ' if the question mark appears in the icon string - test it for validity and an embedded icon
        Else
            thisBitmap = resizeAndLoadImgToCollection(Key, sDockIcons(Key).FileName, Left, Top, Width, Height, thisOpacity, 1)
        End If
    Else
        thisBitmap = resizeAndLoadImgToCollection(Key, App.Path & "\red-X.png", Left, Top, Width, Height, thisOpacity, 1)
    End If

    On Error GoTo 0
    Exit Sub

resizeAndLoadLargeTransparentimages_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure resizeAndLoadLargeTransparentimages of Form dock"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : resizeAndLoadSmallTransparentimages
' Author    : beededea
' Date      : 15/10/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub resizeAndLoadSmallTransparentimages(ByVal Key As String, ByVal Left As Long, ByVal Top As Long, ByVal Width As Long, ByVal Height As Long, Optional ByVal thiskey As String)
    Dim thisOpacity As Single: thisOpacity = 0
    Dim thisBitmap As Long 'longptr or removed
            
    On Error GoTo resizeAndLoadSmallTransparentimages_Error

    ' reduce the opacity
    thisOpacity = Val(rDIconOpacity) * 0.4
    
    ' the key is genrally a simple positional key, ie derived from the position in the collection from 1-120, eg 4. The override key is only for newly added icons via the menu or drag and drop to ensure uniqueness of the key
    ' even though the item will be dropped positionally into the collection. The item above will still retain the key 4 so the new item will need a unique key
    ' It is a complex unique key that exists only during the lifetime of the program.
     
    ' key override
    If thiskey <> "" Then
        Key = thiskey
    End If
    
    ' here is the code to cache resized transparent images to the small image collection.
    If fFExists(sDockIcons(Key).FileName) Then
        If readEmbeddedIcons = True And ExtractSuffix(sDockIcons(Key).FileName) = "exe" And rDRetainIcons = "1" Then  '
            ' bSuccess = fExtractEmbeddedPNGFromEXe(sFilename, hiddenForm.hiddenPicbox, iconSizeSmallPxls, True)
            'checkQuestionMark partialStringKey, sFileNameArray(useloop), iconSizeSmallPxls ' if the question mark appears in the icon string - test it for validity and an embedded icon
        Else
            thisBitmap = resizeAndLoadImgToCollection(Key, sDockIcons(Key).FileName, Left, Top, Width, Height, thisOpacity, 0)
        End If
    Else ' if the image is not found display an 'x'
        thisBitmap = resizeAndLoadImgToCollection(Key, App.Path & "\red-X.png", Left, Top, Width, Height, thisOpacity, 0)
    End If

    On Error GoTo 0
    Exit Sub

resizeAndLoadSmallTransparentimages_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure resizeAndLoadSmallTransparentimages of Form dock"
End Sub



'---------------------------------------------------------------------------------------
' Procedure : testFirstRun
' Author    : beededea
' Date      : 20/06/2019
' Purpose   : read this utilties' own settings.ini file and do some things using the data - unused
'---------------------------------------------------------------------------------------
'
Private Sub testFirstRun()
    Dim sfirst As String: sfirst = vbNullString

    On Error GoTo testFirstRun_Error
    'If debugflg = 1 Then debugLog "%" & "testFirstRun"
   
    If Not fFExists(dockSettingsFile) Then
        sfirst = "True"
        Exit Sub ' does the tool's own settings.ini exist?
    End If
    
    'test to see if the tool has ever been run before
    sfirst = GetINISetting("Software\SteamyDockSettings", "First", dockSettingsFile)
    
    If sfirst = "True" Or sfirst = "" Then
    
        sfirst = "False"
        
        'write the updated test of first run to false
        PutINISetting "Software\SteamyDockSettings", "First", sfirst, dockSettingsFile
        
    End If

'    If IsUserAnAdmin() = 0 And requiresAdmin = True Then
'        MsgBox "This tool requires to be run as administrator on Windows 8 and above in order to function. Admin access is NOT required on Win7 and below. If you aren't entirely happy with that then you'll need to remove the software now. This is a limitation imposed by Windows itself. To enable administrator access find this tool's exe and right-click properties, compatibility - run as administrator. YOU have to do this manually, I can't do it for you."
'    End If
    
   On Error GoTo 0
   Exit Sub

testFirstRun_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure testFirstRun of Form rDIconConfigForm"
    
End Sub

''---------------------------------------------------------------------------------------
'' Procedure : locateDockSettingsFiles
'' Author    : beededea
'' Date      : 17/10/2019
'' Purpose   : get this tool's settings file
''---------------------------------------------------------------------------------------
''
'Private Sub locateDockSettingsFiles()
'    Dim dockSettingsDir As String
'
'    On Error GoTo locateDockSettingsFiles_Error
'    'If debugflg = 1 Then debugLog "%locateDockSettingsFiles"
'
'    dockSettingsDir = SpecialFolder(SpecialFolder_AppData) & "\steamyDock" ' just for this user alone
'    dockSettingsFile = dockSettingsDir & "\docksettings.ini" ' the third config option for steamydock alone
'
'    'if the folder does not exist then create the folder
'    If Not fDirExists(dockSettingsDir) Then
'        MkDir dockSettingsDir
'    End If
'
'    'if the settings.ini does not exist then create the file by copying
'    If Not fFExists(dockSettingsFile) Then
'        If fFExists(App.Path & "\defaultDockSettings.ini") Then
'            FileCopy App.Path & "\defaultDockSettings.ini", dockSettingsFile
'            MsgBox ("Creating default sample dock, feel free to Edit/Delete items as you require.")
'        End If
'    End If
'
'    'confirm the settings file exists, if not use the version in the app itself
'    If Not fFExists(dockSettingsFile) Then
'            dockSettingsFile = App.Path & "\settings.ini"
'    End If
'
'   On Error GoTo 0
'   Exit Sub
'
'locateDockSettingsFiles_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure locateDockSettingsFiles of Form dockSettings"
'
'End Sub





    
'---------------------------------------------------------------------------------------
' Procedure : readThemeConfiguration
' Author    : beededea
' Date      : 09/07/2020
' Purpose   : ' read the background theme settings from INI
'---------------------------------------------------------------------------------------
'
Private Sub readThemeConfiguration()

    On Error GoTo readThemeConfiguration_Error
    'If debugflg = 1 Then debugLog "%readThemeConfiguration"
    
    'background.ini
    
'    [Background]
'    Image = Milk2.png
'    LeftMargin = 8
'    TopMargin = 8
'    RightMargin = 8
'    BottomMargin = 8
'    Outside-LeftMargin = 8
'    Outside-TopMargin = 8
'    Outside-RightMargin = 8
'    Outside-BottomMargin = 8

    If validTheme = False Then Exit Sub

    rDThemeImage = GetINISetting("Background", "Image", rdThemeSkinFile)
    rDThemeLeftMargin = Val(GetINISetting("Background", "LeftMargin", rdThemeSkinFile))
    rDThemeTopMargin = Val(GetINISetting("Background", "TopMargin", rdThemeSkinFile))
    rDThemeRightMargin = Val(GetINISetting("Background", "RightMargin", rdThemeSkinFile))
    rDThemeBottomMargin = Val(GetINISetting("Background", "BottomMargin", rdThemeSkinFile))
    rDThemeOutsideLeftMargin = Val(GetINISetting("Background", "Outside-LeftMargin", rdThemeSkinFile))
    rDThemeOutsideTopMargin = Val(GetINISetting("Background", "Outside-TopMargin", rdThemeSkinFile))
    rDThemeOutsideRightMargin = Val(GetINISetting("Background", "Outside-RightMargin", rdThemeSkinFile))
    rDThemeOutsideBottomMargin = Val(GetINISetting("Background", "Outside-BottomMargin", rdThemeSkinFile))
    
    'validate the inputs
    
'    rDThemeImage ' must not be empty, set to a default
     'If rDThemeImage = "" Then
'    rDThemeLeftMargin ' must be a n ineteger value less than 20
'    rDThemeTopMargin ' must be an integer value less than 20
'    rDThemeRightMargin  ' must be an integer value less than 20
'    rDThemeBottomMargin  ' must be an integer value less than 20
'    rDThemeOutsideLeftMargin  ' must be an integer value less than 20
'    rDThemeOutsideTopMargin  ' must be an integer value less than 20
'    rDThemeOutsideRightMargin  ' must be an integer value less than 20
'    rDThemeOutsideBottomMargin ' must be an integer value less than 20

    ' separator.ini
    
'    [Separator]
'    Image = Separator.png
'    TopMargin = 3
'    BottomMargin = 3
    
    rDSeparatorImage = GetINISetting("Separator", "Image", rdThemeSeparatorFile)
    rDSeparatorTopMargin = Val(GetINISetting("Separator", "TopMargin", rdThemeSeparatorFile))
    rDSeparatorBottomMargin = Val(GetINISetting("Separator", "BottomMargin", rdThemeSeparatorFile))

'    rDSeparatorImage  '  must not be empty
'    rDSeparatorTopMargin  ' must be an integer value less than 20
'    rDSeparatorBottomMargin  ' must be an integer value less than 20

    ' the skin size is validated here as it is a skin variable, however, it is stored in the main configuration file and currently not the theme file.
    ' I am unsure whether we will continue to support the RD theme methods.
    
    If Val(rDSkinSize) <= 0 Or Val(rDSkinSize) > 177 Then
        sDSkinSize = 1
    End If

On Error GoTo 0
   Exit Sub

readThemeConfiguration_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure readThemeConfiguration of Form dock"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : locateThemeSettingsFile
' Author    : beededea
' Date      : 09/07/2020
' Purpose   : get the location of the dock's theme settings file
'---------------------------------------------------------------------------------------
'
Private Sub locateThemeSettingsFile()

    validTheme = False

    On Error GoTo locateThemeSettingsFile_Error
    'If debugflg = 1 Then debugLog "%readThemeConfiguration"
    
    ' read the default theme name from the setting file
    If rDtheme = vbNullString Then
        MsgBox ("Theme not set")
        Exit Sub
    End If
    
    ' if it exists set the theme file to the settings file found
    rdThemeSkinFile = App.Path & "\Skins\" & rDtheme & "\background.ini"
    rdThemeSeparatorFile = App.Path & "\Skins\" & rDtheme & "\separator.ini"
    ' test existence of the set theme file
    If Not fFExists(rdThemeSkinFile) Then
        validTheme = False
        Exit Sub
    End If
    If Not fFExists(rdThemeSeparatorFile) Then
        validTheme = False
        Exit Sub
    End If
 
    validTheme = True ' if we arrived this far the theme exists
    If validTheme = False Then
        MsgBox ("Selected Theme " & rDtheme & " does not exist within Steamydock")
    End If
    On Error GoTo 0
   Exit Sub

locateThemeSettingsFile_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure locateThemeSettingsFile of Form dock"
End Sub






' test on Win10
'
'    Dim ab As String
'    Dim b As Boolean
'
'    ab = "true"
'    b = CBool(ab)
'
'    ab = "True"
'    b = CBool(ab)
'
'    ab = "True"
'    b = CBool(LCase(ab))


'---------------------------------------------------------------------------------------
' Procedure : applyThemeSkinToDock
' Author    : beededea
' Date      : 13/08/2020
' Purpose   : draw the theme or skin behind the icons this method is not compatible with Rocketdock skins
'---------------------------------------------------------------------------------------
'
' Rocket Dock themeing method described for future implementation and improvement.
'
' In Rocketdock, the bg is used thusly;
' Starting from the original 118x 118 image it extracts a left hand crop of approx. 37 pixels and uses that as the left hand image
' then it takes a small sliver of three or so pixels from that same crop and scales it (stretches it rightward) for 150 pixels or so
' it appears that this image is blended or a gradient fade out is applied to the right hand portion
' it appears as if this is place on top of image 2 and the left is blended...
' from the original image the central section is taken, approx. another 18-20 pixels from the left hand side to the middle of the image
' this is then stretched to the centre of the dock.
' Either all of these GDI+ functions are carried out or these stetching, blending operations are carried out using a 3rd party graphics library
' the same is then performed for the right hand side of the dock.

' Needless overkill, it has been replaced with a left hand image, a right hand image and a centre image, rectangular and 2000px wide that is cropped to fit.

'Private Sub applyThemeSkinToDock(Optional ByRef shortdock As Boolean = False)
'
'    Dim thiskey As String: thiskey = vbNullString
'    Dim bgThemeTopPxls As Long: bgThemeTopPxls = 0
'    Dim themeSkinLeft  As Long: themeSkinLeft = 0
'    Dim themeSkinWidth  As Long: themeSkinWidth = 0
'    Dim themeSkinRight  As Long: themeSkinRight = 0
'    Dim themeSkinTop  As Long: themeSkinTop = 0
'    Dim dockSkinStart As Long: dockSkinStart = 0
'    Dim dockSkinWidth As Long: dockSkinWidth = 0
'
'    On Error GoTo applyThemeSkinToDock_Error
'
'    dockSkinStart = iconPosLeftPxls - (sDSkinSize)
'    If shortdock = False Then
'        dockSkinWidth = (rdIconUpperBound * iconSizeSmallPxls) + iconSizeLargePxls * 2
'    Else
'        dockSkinWidth = (rdIconUpperBound * iconSizeSmallPxls)
'    End If
'
'    ' .49 DAEB 01/04/2021 frmMain.frm added the vertical adjustment for sliding in and out STARTS
'    If autoSlideMode = "slideout" Then
'        If dockPosition = vbtop Then
'            ' set the skin to a position above the icons and modified in the Y axis by the slideTimer
'            bgThemeTopPxls = (dockDrawingYPositionPxls) - xAxisModifier '.nn
'        Else ' dockPosition = vbBottom
'            ' set the skin to a position above the small icons and modified in the Y axis by the slideTimer if the slider timer is running
'            bgThemeTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) + xAxisModifier
'        End If
'    ElseIf autoSlideMode = "slidein" Then
'        If dockPosition = vbtop Then
'            ' set the skin to a position above the icons and modified in the Y axis by the slideTimer
'            bgThemeTopPxls = (dockDrawingYPositionPxls) + xAxisModifier '.nn
'        Else ' dockPosition = vbBottom
'            ' set the skin to a position above the small icons and modified in the Y axis by the slideTimer if the slider timer is running
'            bgThemeTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls)) - xAxisModifier
'        End If
'    Else
'        If dockPosition = vbtop Then
'            ' set the skin to a position above the icons
'            bgThemeTopPxls = (dockDrawingYPositionPxls)  '.nn
'        Else ' dockPosition = vbBottom
'            ' set the skin to a position above the small icons
'            bgThemeTopPxls = ((dockDrawingYPositionPxls + iconSizeLargePxls - iconSizeSmallPxls))
'        End If
'    End If
'    ' .49 DAEB 01/04/2021 frmMain.frm added the vertical adjustment for sliding in and out ENDS
'
'    themeSkinLeft = (dockSkinStart + sDSkinSize)
'    themeSkinWidth = dockSkinWidth
'    themeSkinRight = themeSkinLeft + dockSkinWidth
'    themeSkinTop = ((bgThemeTopPxls + iconSizeSmallPxls / 2) - sDSkinSize / 2)
'
'    ' display the start theme left hand
'    thiskey = "sDSkinLeft" & "ResizedImg" & LTrim$(Str$(sDSkinSize))
'    updateDisplayFromIconClass thiskey, (dockSkinStart), themeSkinTop, (sDSkinSize), (sDSkinSize), 4
'
'    ' display the middle theme background
'    thiskey = "sDSkinMid" & "ResizedImg" & LTrim$(Str$(sDSkinSize))
'    updateDisplayFromIconClass thiskey, themeSkinLeft, themeSkinTop, dockSkinWidth, sDSkinSize, 4
'
'    ' display the end theme background
'    thiskey = "sDSkinRight" & "ResizedImg" & LTrim$(Str$(sDSkinSize))
'    '                           thisCollection, strFilename ,  key,      Left          Top            Width,        Height
'    updateDisplayFromIconClass thiskey, themeSkinRight, themeSkinTop, sDSkinSize, sDSkinSize, 4
'
'    If IsUserAnAdmin() = 1 Then
'        If dockPosition = vbBottom Then updateDisplayFromIconClass "smallGoldCoinResizedImg128", (themeSkinLeft), (themeSkinTop - 17), (128), (128), 4
'        DrawTheText "Administrator Mode ", dockDrawingYPositionPxls, themeSkinLeft - 100, 300, rDFontName, Val(Abs(rDFontSize))
'    End If
'
'   On Error GoTo 0
'   Exit Sub
'
'applyThemeSkinToDock_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure applyThemeSkinToDock of Form dock"
'
'End Sub


'---------------------------------------------------------------------------------------
' Procedure : BounceIn
' Author    : Olaf Schmidt
' Date      : 13/09/2020
' Purpose   :
'---------------------------------------------------------------------------------------
'
Function BounceIn(ByVal t As Double) As Double
   On Error GoTo BounceIn_Error

  BounceIn = 1 - BounceOut(1 - t) ' return

   On Error GoTo 0
   Exit Function

BounceIn_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure BounceIn of Form dock"
End Function
'---------------------------------------------------------------------------------------
' Procedure : BounceOut
' Author    : Olaf Schmidt
' Date      : 13/09/2020
' Purpose   :
'---------------------------------------------------------------------------------------
'
Function BounceOut(ByVal t As Double) As Double
   On Error GoTo BounceOut_Error

  If (t < (1 / 2.75)) Then BounceOut = 7.5625 * t ^ 2: Exit Function
  If (t < (2 / 2.75)) Then t = t - 1.5 / 2.75: BounceOut = 7.5625 * t ^ 2 + 0.75: Exit Function
  If (t < (2.5 / 2.75)) Then t = t - 2.25 / 2.75: BounceOut = 7.5625 * t ^ 2 + 0.9375: Exit Function
  t = t - 2.625 / 2.75: BounceOut = 7.5625 * t ^ 2 + 0.984375 ' return

   On Error GoTo 0
   Exit Function

BounceOut_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure BounceOut of Form dock"
End Function

'Function BounceOut2(t)

' The above function runs faster than this one...

'    If (t < 1 / 2.75) Then BounceOut2 = 7.5625 * t * t: Exit Function
'    If (t < 2 / 2.75) Then BounceOut2 = 7.5625 * (t = t - 1.5 / 2.75) * t + 0.75: Exit Function
'    If (t < 2.5 / 2.75) Then BounceOut2 = 7.5625 * (t = t - 2.25 / 2.75) * t + 0.9375: Exit Function
'    BounceOut2 = 7.5625 * (t = t - 2.625 / 2.75) * t + 0.984375: Exit Function


'End Function




''---------------------------------------------------------------------------------------
'' Procedure : BounceInOut
'' Author    : Olaf Schmidt
'' Date      : 13/09/2020
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Function BounceInOut(t)
'   On Error GoTo BounceInOut_Error
'
'  If t < 0.5 Then BounceInOut = BounceIn(t * 2) / 2 Else BounceInOut = (BounceOut(t * 2 - 1) + 1) / 2
'
'   On Error GoTo 0
'   Exit Function
'
'BounceInOut_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure BounceInOut of Form dock"
'End Function






'---------------------------------------------------------------------------------------
' Procedure : resolveVB6SizeBug
' Author    : beededea
' Date      : 18/09/2020
' Purpose   : VB6 has a bug - it should return 28800 on my screen but often returns 16200 when a game runs full screen, changing the resolution
'             the screen width determination is incorrect, the API call below resolves this.
'             NOTE: the dock program is the size of the whole screen
'---------------------------------------------------------------------------------------
'
Private Sub resolveVB6SizeBug()

   On Error GoTo resolveVB6SizeBug_Error
   
    If debugflg = 1 Then debugLog "% sub resolveVB6SizeBug"
                 
'    Me.Height = Screen.Height '16200 correct
'    Me.Width = Screen.Width ' 16200 < VB6 bug here

    ' pixels for Cairo and GDI
    screenHeightPixels = GetDeviceCaps(hDCScreen, VERTRES)
    screenWidthPixels = GetDeviceCaps(hDCScreen, HORZRES)
    
    'twips for VB6 forms and controls
    screenHeightTwips = screenHeightPixels * screenTwipsPerPixelY
    screenWidthTwips = screenWidthPixels * screenTwipsPerPixelX
    
    oldScreenHeightPixels = screenHeightPixels
    oldScreenWidthPixels = screenWidthPixels
    
   On Error GoTo 0
   Exit Sub

resolveVB6SizeBug_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure resolveVB6SizeBug of Form dock"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : setMainFormDimensions
' Author    : beededea
' Date      : 31/10/2025
' Purpose   : set the main form upon which the dock resides to the size of the whole monitor, has to be done in twips
'---------------------------------------------------------------------------------------
'
Private Sub setMainFormDimensions()
    '
    On Error GoTo setMainFormDimensions_Error

    Me.Height = screenHeightTwips
    Me.Width = screenWidthTwips

    On Error GoTo 0
    Exit Sub

setMainFormDimensions_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure setMainFormDimensions of Form dock"

End Sub

'---------------------------------------------------------------------------------------
' Procedure : setLocalConfigurationVars
' Author    : beededea
' Date      : 18/09/2020
' Purpose   : configuration private numeric vars that are easier to manipulate throughout the program than the string equivalents
'---------------------------------------------------------------------------------------
'
Private Sub setLocalConfigurationVars()
   On Error GoTo setLocalConfigurationVars_Error
   
    If debugflg = 1 Then debugLog "% sub setLocalConfigurationVars"

    iconSizeSmallPxls = Val(rDIconMin) ' in dock icon size to display
    iconSizeLargePxls = Val(rdIconMax)  ' maximum dock icon size to display
    
    'iconGrowthModifier = iconSizeLargePxls

   On Error GoTo 0
   Exit Sub

setLocalConfigurationVars_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure setLocalConfigurationVars of Form dock"

End Sub



'---------------------------------------------------------------------------------------
' Procedure : initialiseGDIPStartup
' Author    : beededea
' Date      : 18/09/2020
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub initialiseGDIPStartup()
    ' Initialises GDI Plus
   On Error GoTo initialiseGDIPStartup_Error
   
    If debugflg = 1 Then debugLog "% sub initialiseGDIPStartup"

    gdipInit.GdiplusVersion = 1
    If GdiplusStartup(lngGDI, gdipInit, ByVal 0&) <> 0 Then
        MsgBox "Error loading GDI+", vbCritical
        Unload Me
    End If

   On Error GoTo 0
   Exit Sub

initialiseGDIPStartup_Error:

    If debugflg = 1 Then debugLog "Error " & Err.Number & " (" & Err.Description & ") in procedure initialiseGDIPStartup of Form dock"

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure initialiseGDIPStartup of Form dock"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : createIconDictionaryCollections
' Author    : beededea
' Date      : 18/09/2020
' Purpose   :  This initialises each VB collection object where the image bitmaps and icons will be stored
'              This method of using the scripting dictionary as an object collection was suggested by Olaf Schmidt.
'---------------------------------------------------------------------------------------
'

Private Sub createIconDictionaryCollections()
    
   On Error GoTo createIconDictionaryCollections_Error
   
    If debugflg = 1 Then debugLog "% sub createIconDictionaryCollections"
   
    ' dictionary for the larger icons
    'Set collLargeIcons = CreateObject("Scripting.Dictionary")
    ' Set collLargeIcons = New Dictionary
    
    Set collAdditionalImages = New Collection
    
    'Set collLargeIcons = New Collection
    
    'collLargeIcons.CompareMode = 1 'case-insenitive Key-Comparisons only for scripting dictionary
    
    'dictionary for the smaller icons
    'Set collSmallIcons = CreateObject("Scripting.Dictionary")
    
    'Set collSmallIcons = New Collection
    
    'collSmallIcons.CompareMode = 1 'case-insenitive Key-Comparisons
        
'    'third temporary dictionary that is used for temporary storage whilst generating large sized, transparent disabled images on the fly
'    Set collLargeTransparentIcons = CreateObject("Scripting.Dictionary")
'    collLargeTransparentIcons.CompareMode = 1 'case-insenitive Key-Comparisons
'
'    'third temporary dictionary that is used for temporary storage whilst generating small sized, transparent disabled images on the fly
'    Set collSmallTransparentIcons = CreateObject("Scripting.Dictionary")
'    collSmallTransparentIcons.CompareMode = 1 'case-insenitive Key-Comparisons
    
    ' dictionary to contain the icons (will eventually replace the above image dictionaries)
    Set sDockIcons = New Collection
    'sDockIcons.CompareMode = 1 'case-insenitive Key-Comparisons only for scripting dictionary

   On Error GoTo 0
   Exit Sub

createIconDictionaryCollections_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure createIconDictionaryCollections of Form dock"
End Sub



'---------------------------------------------------------------------------------------
' Procedure : createGDIStructures
' Author    : beededea
' Date      : 18/09/2020
' Purpose   : sets bmpInfo object to create a bitmap the whole screen size and get a handle to the Device Context
'---------------------------------------------------------------------------------------
'
Private Sub createGDIStructures()
    ' sets the bmpInfo object containing data to create a bitmap the whole screen size
    ' used later when creating DIB section of the correct size, width &c
    On Error GoTo createGDIStructures_Error
   
    If debugflg = 1 Then debugLog "% sub createGDIStructures"

    bmpInfo.bmpHeader.Size = Len(bmpInfo.bmpHeader)
    bmpInfo.bmpHeader.BitCount = 32
    bmpInfo.bmpHeader.Height = Me.ScaleHeight
    bmpInfo.bmpHeader.Width = screenWidthPixels  ' .59 DAEB 26/04/2021 frmMain.frm changed to use pixels alone, removed all unnecesary twip conversion
    bmpInfo.bmpHeader.Planes = 1
    bmpInfo.bmpHeader.SizeImage = bmpInfo.bmpHeader.Width * bmpInfo.bmpHeader.Height * (bmpInfo.bmpHeader.BitCount / 8)
    
    ' A handle to the Device Context (HDC) is obtained before output is written and then released after elements have been written.
    ' Get a device context compatible with the screen
    dcMemory = CreateCompatibleDC(hDCScreen)

    ' A device context is a generalized rendering abstraction. It serves as a proxy between your rendering code and the output device.
    ' It allows you to use the same rendering code, regardless of the destination; the low-level details are handled for you,
    ' depending on the output device, including clipping, scaling, and viewport translation.
    
   On Error GoTo 0
   Exit Sub

createGDIStructures_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure createGDIStructures of Form dock"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : setAutoHide
' Author    : beededea
' Date      : 18/09/2020
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub setAutoHide()
    ' allows the autohide check timer to lower the dock after a short delay during startup
   On Error GoTo setAutoHide_Error
   
    If debugflg = 1 Then debugLog "% sub setAutoHide"

    If rDAutoHide = "1" Then
        autoHideChecker.Interval = 1
        dockLoweredTime = TimeValue(Now)
    End If

   On Error GoTo 0
   Exit Sub

setAutoHide_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure setAutoHide of Form dock"
End Sub



'---------------------------------------------------------------------------------------
' Procedure : setUpProcessTimers
' Author    : beededea
' Date      : 18/09/2020
' Purpose   : set up the timers that check to see if each process is running
'---------------------------------------------------------------------------------------
'
Private Sub setUpProcessTimers()
    
    On Error GoTo setUpProcessTimers_Error
   
    If debugflg = 1 Then debugLog "% sub setUpProcessTimers"

    ' start the 10s timer that checks to see if each process is running
    processTimer.Interval = Val(rDRunAppInterval) * 1000
    explorerTimer.Interval = Val(rDRunAppInterval) * 1000
    
    If rDShowRunning = "1" Then
        Call enableProcessTimer
        Call enableExplorerTimer
    Else
        processTimer.Enabled = False
        explorerTimer.Enabled = False
    End If
    
    Call enableInitiatedProcessTimer  ' 130,944 - 135,640 ' this was enabled by default on a 5 second timer but is now here with a reduced interval, this manual start giving time to the whole tool to get its stuff done before it runs.
    Call enableInitiatedExplorerTimer ' 131,276 - 142,608 overnight with a sleep
    Call enabledTargetExistsTimer ' 131,600
    
   On Error GoTo 0
   Exit Sub

setUpProcessTimers_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure setUpProcessTimers of Form dock"

End Sub



'---------------------------------------------------------------------------------------
' Procedure : GetMonitorCount
' Author    : beededea
' Date      : 02/03/2020
' Purpose   : The number of monitors is known by RD
'---------------------------------------------------------------------------------------
'
Private Function GetMonitorCount() As Integer

    ' variables declared
   Dim NumberOfMonitors As Integer: NumberOfMonitors = 0


   NumberOfMonitors = 1

   On Error GoTo GetMonitorCount_Error
   'If debugflg = 1 Then debugLog "%GetMonitorCount"

   NumberOfMonitors = GetSystemMetrics(SM_CMONITORS)

   GetMonitorCount = NumberOfMonitors

   On Error GoTo 0
   Exit Function

GetMonitorCount_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure GetMonitorCount of Form dockSettings"

End Function



'---------------------------------------------------------------------------------------
' Procedure : autoHideChecker_Timer
' Author    : beededea
' Date      : 01/05/2020
' Purpose   : checks to see if the dock needs to be hidden, if so, initiates one of the hider timers
'             runs from the outset on a half second interval controls when the dock is lowered
'---------------------------------------------------------------------------------------
'
Private Sub autoHideChecker_Timer()
   Dim secondDiff As Long: secondDiff = 0
   'On Error GoTo autoHideChecker_Error
   ''If debugflg = 1 Then debugLog "%autoHideChecker"

        If rDAutoHide = "1" And animatedIconsRaised = False And dockHidden = False Then
            autoHideChecker.Interval = 500
            If dockLoweredTime <> "00:00:00" Then
                secondDiff = DateDiff("s", dockLoweredTime, TimeValue(Now))
            End If
            ' time since the dock was lowered
            If secondDiff > (Val(rDAutoHideDelay) / 1000) Then
                If Val(sDAutoHideType) = 0 Then ' fade animation
                    autoHideMode = "fadeout"
                    autoFadeOutTimer.Enabled = True ' .nn
                ElseIf Val(sDAutoHideType) = 1 Then ' slide animation as per Rocketdock
                    'xAxisModifier = 0 ' .nn not needed and commented out to prevent slider oscillating
                    autoSlideMode = "slideout"
                    autoSlideOutTimer.Enabled = True
                ElseIf Val(sDAutoHideType) = 2 Then 'instant invisible
                    ' set the opacity of the whole dock, used to display solidly and for instant autohide
                    funcBlend32bpp.SourceConstantAlpha = 0
                    bDrawn = False
                    smallDockBeenDrawn = False ' allows the dock to redraw on the next response cycle
                    Exit Sub
                End If
            End If
        End If

   On Error GoTo 0
   Exit Sub

autoHideChecker_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure autoHideChecker of Form dock"
End Sub
' 24/01/2021 .09 DAEB created a separate fade in timer and function
'---------------------------------------------------------------------------------------
' Procedure : autoFadeInTimer
' Author    : beededea
' Date      : 18/05/2020
' Purpose   : the timer's interval is set as a slider within dock settings
'             this routine simply gradually sets the opacity of the dock when triggered using funcBlend32bpp.SourceConstantAlpha
'---------------------------------------------------------------------------------------
'
Private Sub autoFadeInTimer_Timer()
    Dim newDockOpacity As Integer: newDockOpacity = 0
    Dim autoHideGranularity  As Double: autoHideGranularity = 0
    
    On Error GoTo autoFadeInTimer_Error
    
    newDockOpacity = 0
    dockOpacity = 100
    
    autoHideChecker.Enabled = False
    autoFadeOutTimer.Enabled = False
    
    tmrInsideDockTester.Interval = 4  ' this frequency is also maintained within the tmrInsideDockTester event. This event does the animation that actually
                                ' accomplishes the fade
                                ' it stays at this frequency until the fadeTimer is done when it reverts to 200
                                ' it is important as this maintains the smoothness of the fadeout.
    autoFadeInTimerCount = autoFadeInTimerCount + 10  ' .10 DAEB 25/01/2021 Added new parameter autoFadeInTimerCount for the new fade in timer

    If rDPopupDelay = 0 Then rDPopupDelay = 1 ' .24 DAEB frmMain.frm 09/02/2021 handling any potential divide by zero

    autoHideGranularity = dockOpacity / rDPopupDelay ' set the factor by which the timer should decrease the opacity
    newDockOpacity = 1 + (autoFadeInTimerCount * autoHideGranularity) ' .10 DAEB 25/01/2021 Added new parameter autoFadeInTimerCount for the new fade in timer
    
    If newDockOpacity > 100 Then newDockOpacity = 100 ' funcBlend32bpp.SourceConstantAlpha does not like values less than 0
    
    ' set the increasingly increased opacity of the whole dock
    funcBlend32bpp.SourceConstantAlpha = 255 * newDockOpacity / 100
    
    If autoFadeInTimerCount >= Val(rDPopupDelay) Then ' .10 DAEB 25/01/2021 Added new parameter autoFadeInTimerCount for the new fade in timer
        ' ensure the opacity of the whole dock is solid
        funcBlend32bpp.SourceConstantAlpha = 255
        dockHidden = False
    
        tmrInsideDockTester.Interval = 200 ' return the tmrInsideDockTester interval to normal, may not be necessary here
        autoFadeInTimer.Enabled = False
        autoFadeInTimerCount = 0 ' .10 DAEB 25/01/2021 Added new parameter autoFadeInTimerCount for the new fade in timer
        autoHideChecker.Enabled = True
    End If
    
    bDrawn = False
    smallDockBeenDrawn = False ' set a flag to allow the animation to redraw
            
   On Error GoTo 0
   Exit Sub

autoFadeInTimer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure autoFadeInTimer of Form dock"
    
End Sub

' .01 24/01/2021 DAEB modified to handle the new timer name
'---------------------------------------------------------------------------------------
' Procedure : autoFadeOutTimer
' Author    : beededea
' Date      : 18/05/2020
' Purpose   : the timer's interval is set as a slider within dock settings
'             this routine simply gradually sets the opacity of the dock when triggered using funcBlend32bpp.SourceConstantAlpha
'---------------------------------------------------------------------------------------
'
Private Sub autoFadeOutTimer_Timer()

    Dim newDockOpacity As Integer: newDockOpacity = 0
    Dim autoHideGranularity  As Double: autoHideGranularity = 0
    
    On Error GoTo autoFadeOutTimer_Error
    
    newDockOpacity = 0
    dockOpacity = 100
    
    autoHideChecker.Enabled = False
    
    If animatedIconsRaised = True Then
        autoFadeOutTimer.Enabled = False
        Exit Sub
    End If
    
    If autoFadeInTimer.Enabled = True Then
        autoFadeOutTimer.Enabled = False
        Exit Sub
    End If
        
    tmrInsideDockTester.Interval = 4  ' this frequency is also maintained within the tmrInsideDockTester event. This event does the animation that actually
                                ' accomplishes the fade
                                ' it stays at this frequency until the fadeTimer is done when it reverts to 200
                                ' it is important as this maintains the smoothness of the fadeout.
    autoFadeOutTimerCount = autoFadeOutTimerCount + 10
    If rDAutoHideDuration = 0 Then rDAutoHideDuration = 1 ' .24 DAEB frmMain.frm 09/02/2021 handling any potential divide by zero
    autoHideGranularity = dockOpacity / rDAutoHideDuration ' set the factor by which the timer should decrease the opacity
    
    ' 24/01/2021 .08 DAEB removed the fade in functions from the fade out subroutine

    newDockOpacity = 100 - (autoFadeOutTimerCount * autoHideGranularity)
    If newDockOpacity < 0 Then newDockOpacity = 0 ' funcBlend32bpp.SourceConstantAlpha does not like values less than 0
    
    ' set the increasingly reduced/increased opacity of the whole dock
    funcBlend32bpp.SourceConstantAlpha = 255 * newDockOpacity / 100
    
    If autoFadeOutTimerCount >= Val(rDAutoHideDuration) Then
        ' ensure the opacity of the whole dock is zero
        funcBlend32bpp.SourceConstantAlpha = 0
        dockHidden = True
    
        tmrInsideDockTester.Interval = 200 ' return the tmrInsideDockTester interval to normal, may not be necessary here
        autoFadeOutTimer.Enabled = False
        autoFadeOutTimerCount = 0
        'autoHideChecker.Enabled = True
        
        dockYEntrancePoint = screenHeightPixels - 10
    End If
    
    bDrawn = False
    smallDockBeenDrawn = False ' set a flag to allow the animation to redraw
            
   On Error GoTo 0
   Exit Sub

autoFadeOutTimer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure autoFadeOutTimer of Form dock"
    
End Sub
''---------------------------------------------------------------------------------------
'' Procedure : autoFadeOutTimer
'' Author    : beededea
'' Date      : 18/05/2020
'' Purpose   : the timer's interval is set as a slider within dock settings
''             this routine simply gradually sets the opacity of the dock when triggered using funcBlend32bpp.SourceConstantAlpha
''---------------------------------------------------------------------------------------
''
'Private Sub autoFadeOutTimer_Timer()
'
'    Dim newDockOpacity As Integer : = 0
'    Dim autoHideGranularity  As double: = 0
'
'    On Error GoTo autoFadeOutTimer_Error
'
'
'    newDockOpacity = 0
'    dockOpacity = 100
'
'    If autoHideMode = "fadeout" And animatedIconsRaised = True Then
'        autoHideMode = "fadein" 'if the cursor enters the dock during a fade out this will turn it into a fade in
'    End If
'
'    tmrInsideDockTester.Interval = 5  ' this frequency is also maintained within the tmrInsideDockTester event. This event does the animation that actually
'                                ' accomplishes the fade
'                                ' it stays at this frequency until the fadeTimer is done when it reverts to 200
'                                ' it is important as this maintains the smoothness of the fadeout.
'    autoFadeOutTimerCount = autoFadeOutTimerCount + 10
'    autoHideGranularity = dockOpacity / rDAutoHideDuration ' set the factor by which the timer should decrease the opacity
'
'    If autoHideMode = "fadeout" Then
'        newDockOpacity = 100 - (autoFadeOutTimerCount * autoHideGranularity)
'    Else
'        newDockOpacity = 1 + (autoFadeOutTimerCount * autoHideGranularity)
'    End If
'
'    If newDockOpacity < 0 Then newDockOpacity = 0 ' funcBlend32bpp.SourceConstantAlpha does not like values less than 0
'    If newDockOpacity > 100 Then newDockOpacity = 100 ' funcBlend32bpp.SourceConstantAlpha does not like values less than 0
'
'    ' set the increasingly reduced/increased opacity of the whole dock
'    funcBlend32bpp.SourceConstantAlpha = 255 * newDockOpacity / 100
'
'    If autoFadeOutTimerCount >= Val(rDAutoHideDuration) Then
'        If autoHideMode = "fadeout" Then
'            ' ensure the opacity of the whole dock is zero
'            funcBlend32bpp.SourceConstantAlpha = 0
'            dockHidden = True
'        Else
'            ' ensure the opacity of the whole dock is solid
'            funcBlend32bpp.SourceConstantAlpha = 255
'            dockHidden = False
'        End If
'
'        tmrInsideDockTester.Interval = 200 ' return the tmrInsideDockTester interval to normal, may not be necessary here
'        autoFadeOutTimer.Enabled = False
'        autoFadeOutTimerCount = 0
'    End If
'
'    bDrawn = False
'    smallDockBeenDrawn = False ' set a flag to allow the animation to redraw
'
'   On Error GoTo 0
'   Exit Sub
'
'autoFadeOutTimer_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure autoFadeOutTimer of Form dock"
'
'End Sub

' .28 DAEB frmMain.frm 16/02/2021 Seperated the autoSlide Timers to in and out versions STARTS
'---------------------------------------------------------------------------------------
' Procedure : autoSlideOutTimer
' Author    : beededea
' Date      : 25/09/2020
' Purpose   : slide the dock in the Y axis
'---------------------------------------------------------------------------------------
'
Private Sub autoSlideOutTimer_Timer()
    Dim autoSlideGranularity  As Double: autoSlideGranularity = 0
    Dim amountToSlidePxls As Integer: amountToSlidePxls = 0
    
    amountToSlidePxls = 25

    On Error GoTo autoSlideOutTimer_Error

    autoHideChecker.Enabled = False

    If animatedIconsRaised = True Then
        autoSlideOutTimer.Enabled = False
        Exit Sub
    End If
    
    If autoSlideInTimer.Enabled = True Then
        autoSlideOutTimer.Enabled = False
        Exit Sub
    End If
        
    amountToSlidePxls = 25

    'If animatedIconsRaised = True Then autoSlideMode = "slidein" 'if the cursor enters the dock during a fade out this will turn it into a fade in

    tmrInsideDockTester.Interval = 4  ' this frequency is also maintained within the tmrInsideDockTester event. This event does the animation that actually
                                ' accomplishes the fade
                                ' it stays at this frequency until the fadeTimer is done when it reverts to 200
                                ' it is important as this maintains the smoothness of the slideout.
    autoSlideOutTimerCount = autoSlideOutTimerCount + 5  '10ms
    If rDAutoHideDuration = 0 Then rDAutoHideDuration = 1 ' .24 DAEB frmMain.frm 09/02/2021 handling any potential divide by zero
    autoSlideGranularity = amountToSlidePxls / rDAutoHideDuration ' set the factor by which the timer should slide out the dock
    
    ' modify the whole dock in the Y axis here using
    xAxisModifier = xAxisModifier + (autoSlideOutTimerCount * autoSlideGranularity)
    
    ' check whether the sliding dock is below the level of the screen
    If iconCurrentTopPxls - 10 > (screenHeightPixels) Then ' the extra 10 pixels is to ensure the theme is off screen too
        autoSlideOutTimer.Enabled = False
        autoSlideOutTimerCount = 0
        tmrInsideDockTester.Interval = 200 ' return the tmrInsideDockTester interval to normal, may not be necessary here
        dockSlidOut = True ' we need a flag to state that the dock has 'slidden' to determine the position just the first 10 pixels of the dock
        dockHidden = True
    End If
    
    If autoSlideOutTimerCount >= Val(rDAutoHideDuration) Then
        ' ensure the opacity of the whole dock is zero
        'funcBlend32bpp.SourceConstantAlpha = 0
        tmrInsideDockTester.Interval = 200 ' return the tmrInsideDockTester interval to normal, may not be necessary here
        autoSlideOutTimer.Enabled = False
        autoSlideOutTimerCount = 0
        dockSlidOut = True ' we need a flag to state that the dock has 'slidden'
        dockHidden = True
    End If

    bDrawn = False
    smallDockBeenDrawn = False ' set a flag to allow the animation to redraw

    On Error GoTo 0
    Exit Sub

autoSlideOutTimer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure autoSlideOutTimer_ of Form dock"

End Sub
' .28 DAEB frmMain.frm 16/02/2021 Seperated the autoSlide Timers to in and out versions ENDS


' .28 DAEB frmMain.frm 16/02/2021 Seperated the autoSlide Timers to in and out versions STARTS
'---------------------------------------------------------------------------------------
' Procedure : autoSlideInTimer_Timer
' Author    : beededea
' Date      : 25/09/2020
' Purpose   : slide the dock in the Y axis
'---------------------------------------------------------------------------------------
'
Private Sub autoSlideInTimer_Timer()
    Dim autoSlideGranularity  As Double: autoSlideGranularity = 0
    Dim amountToSlidePxls As Integer: amountToSlidePxls = 0
    
    On Error GoTo autoSlideInTimer_Error
    
    amountToSlidePxls = 25
    autoSlideOutTimer.Enabled = False
    dockSlidOut = False
 
    autoHideChecker.Enabled = False
 
    'animateTimer.Enabled = True
 
    tmrInsideDockTester.Interval = 4  ' this frequency is also maintained within the tmrInsideDockTester event. This event does the animation that actually
                                ' accomplishes the fade
                                ' it stays at this frequency until the fadeTimer is done when it reverts to 200
                                ' it is important as this maintains the smoothness of the slideout.
    autoSlideInTimerCount = autoSlideInTimerCount + 5  '10ms
    If rDAutoHideDuration = 0 Then rDAutoHideDuration = 1 ' .24 DAEB frmMain.frm 09/02/2021 handling any potential divide by zero

    autoSlideGranularity = amountToSlidePxls / rDAutoHideDuration ' set the factor by which the timer should slide out the dock
    
    If iconCurrentTopPxls < 860 Then ' .nn this is the bug just here
        iconCurrentTopPxls = 860 '.nn
        autoSlideInTimer.Enabled = False
        autoSlideInTimerCount = 0
        tmrInsideDockTester.Interval = 200 ' return the tmrInsideDockTester interval to normal, may not be necessary here
        dockHidden = False
        autoSlideMode = vbNullString 'nn Set to nothing to ensure that the modifiedslide position is not taken into account when redrawing the static loop
    Else
        ' modify the whole dock in the Y axis here using .nn
        xAxisModifier = xAxisModifier + (autoSlideInTimerCount * autoSlideGranularity)
    End If
    
    If autoSlideInTimerCount >= Val(rDAutoHideDuration) Then
        ' ensure the opacity of the whole dock is zero
        'funcBlend32bpp.SourceConstantAlpha = 0
        tmrInsideDockTester.Interval = 200 ' return the tmrInsideDockTester interval to normal, may not be necessary here
        autoSlideInTimer.Enabled = False
        autoSlideInTimerCount = 0
        dockSlidOut = True ' we need a flag to state that the dock
        dockHidden = True
    End If

    bDrawn = False
    smallDockBeenDrawn = False ' set a flag to allow the animation to redraw

    On Error GoTo 0
    Exit Sub

autoSlideInTimer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure autoSlideInTimer of Form dock"

End Sub
' .28 DAEB frmMain.frm 16/02/2021 Seperated the autoSlide Timers to in and out versions ENDS


' .14 DAEB frmMain.frm 27/01/2021 Add new subroutine to make the dock transparent and shutdown timers
'---------------------------------------------------------------------------------------
' Procedure : HideDockNow
' Author    : beededea
' Date      : 25/01/2021
' Purpose   : hides the dock when the user presses F11 or when the menu option is selected to hide, sets the alpha and
'             stops all timers
'---------------------------------------------------------------------------------------
'
Public Sub HideDockNow()
   On Error GoTo HideDockNow_Error
    
    dock.nMinuteExposeTimer.Enabled = True ' timers are associated with forms, stupid VB6
    hideDockForNMinutes = True
    
    funcBlend32bpp.SourceConstantAlpha = 0
    
    ' now update the screen image using win32 API to update the all the placed GDiP elements
    Call updateScreenUsingGDIPBitmap
    
    dockHidden = True
    
    tmrInsideDockTester.Enabled = False
    animateTimer.Enabled = False
    autoFadeOutTimer.Enabled = False
    autoFadeInTimer.Enabled = False
    autoSlideOutTimer.Enabled = False
    autoSlideInTimer.Enabled = False

   On Error GoTo 0
   Exit Sub

HideDockNow_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure HideDockNow of Form dock"
    
End Sub
' .14 DAEB frmMain.frm 27/01/2021 Add new subroutine to make the dock transparent and shutdown timers

' .15 frmMain.frm STARTS DAEB 27/01/2021 Add new subroutine to show the dock after it has been manually hidden by the user
'---------------------------------------------------------------------------------------
' Procedure : ShowDockNow
' Author    : beededea
' Date      : 26/01/2021
' Purpose   : Shows the dock after it has been manually hidden by the user
'---------------------------------------------------------------------------------------
'
Public Sub ShowDockNow()
   On Error GoTo ShowDockNow_Error

        nMinuteExposeTimer.Enabled = False ' timers are associated with forms, stupid VB6
        nMinuteExposeTimerCount = 0
        hideDockForNMinutes = False
        
        funcBlend32bpp.SourceConstantAlpha = 255
        
        ' now update the screen image using win32 API to update the all the placed GDiP elements
        Call updateScreenUsingGDIPBitmap
        
        tmrInsideDockTester.Enabled = True

   On Error GoTo 0
   Exit Sub

ShowDockNow_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure ShowDockNow of Form dock"
End Sub
' .15 frmMain.frm ENDS DAEB 27/01/2021 Add new subroutine to show the dock after it has been manually hidden by the user


'---------------------------------------------------------------------------------------
' Procedure : nMinuteExposeTimer
' Author    : beededea
' Date      : 25/01/2021
' Purpose   : Causes the dock to re-appear in its default state after N mins
'             Shows the dock after it has been manually hidden by the user
'---------------------------------------------------------------------------------------
'
Private Sub nMinuteExposeTimer_Timer()
    Dim itIs As Boolean: itIs = False         ' .84 DAEB 20/07/2021 frmMain.frm Added prevention of the dock returning until the hiding application is no longer running.

    On Error GoTo nMinuteExposeTimer_Error

    ' when a timer is initiated it runs immediately, we want it to do nothing until the 10 mins is up
    
    ' the default timer interval is 60000 milliseconds or 60 seconds,
    ' every 60 seconds it increments the nMinuteExposeTimerCount by one
    
    ' reason for this is that a VB6 timer can only extend up to 65 secs/65000 millisecs,
    
    ' .52 DAEB 09/04/2021 frmMain.frm add code to increase the timer to 120 minutes
        
    ' if both the timer set value is greater than 65 and the current count is at the max then
    ' stop and restart the timer
    If Val(sDContinuousHide) >= 65 And nMinuteExposeTimerCount = 65 Then
        nMinuteExposeTimer.Enabled = False
        nMinuteExposeTimerCount = 0
        nMinuteExposeTimer.Enabled = True
        Exit Sub ' exit as the timer will start immediately and the count will be incremented on that very same run
    End If

    If nMinuteExposeTimerCount <= Val(sDContinuousHide) - 1 Then  ' .16 DAEB frmMain.frm 27/01/2021 Added the user set parameter sDContinuousHide
        If Not nMinuteExposeTimerCount = 65 Then     ' .52 DAEB 09/04/2021 frmMain.frm add code to increase the timer to 120 minutes
            nMinuteExposeTimerCount = nMinuteExposeTimerCount + 1
        End If
        Exit Sub
    Else
        ' .84 DAEB 20/07/2021 frmMain.frm Added prevention of the dock returning until the hiding application is no longer running.
        
        ' .nn DAEB 16/04/2022 frmMain.frm was the dock hidden by the running of a utility with the hide dock flag set?
        If autoHideProcessName <> vbNullString Then
            ' check to see if the process that hid the dock is still running
            ' the dock will not automatically appear until the process that hid it has finished (full screen games)
            itIs = IsRunning(autoHideProcessName)
            If itIs = True Then
                ' the timer will continue to run
                Exit Sub
            Else
                autoHideProcessName = vbNullString
                Call ShowDockNow
            End If
        Else
            Call ShowDockNow ' normal timed run, just show the dock
        End If
    End If
    

   On Error GoTo 0
   Exit Sub

nMinuteExposeTimer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure nMinuteExposeTimer of Form dock"
    
End Sub




'---------------------------------------------------------------------------------------
' Procedure : disableAdmin
' Author    : beededea
' Date      : 28/01/2021
' Purpose   : turn off the run as administrator option for XP
'---------------------------------------------------------------------------------------
'
Private Sub disableAdmin()
   On Error GoTo disableAdmin_Error
   
    If debugflg = 1 Then debugLog "% sub disableAdmin"

    If InStr(WindowsVer, "Windows XP") <> 0 Then
        menuForm.mnuAdmin.Enabled = False
    End If

   On Error GoTo 0
   Exit Sub

disableAdmin_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure disableAdmin of Form dock"
End Sub





'---------------------------------------------------------------------------------------
' Procedure : Retn
' Author    : La Volpe
' Date      : 22/02/2021
' Purpose   : ' .31 DAEB 03/03/2021 frmMain.frm Check return value from any GDI++ function
'---------------------------------------------------------------------------------------
'
'Private Sub Retn(GdipReturn As Long)
'    ' Just to check for any errors.
'    '
'   On Error GoTo Retn_Error
'
'    If GdipReturn = OK Then Exit Sub
'                                        Debug.Print "GDI+ Error:  ";
'    Select Case GdipReturn
'    Case GenericError:                  Debug.Print "Generic Error"
'    Case InvalidParameter:              Debug.Print "Invalid Parameter/Argument"
'    Case OutOfMemory:                   Debug.Print "Out Of Memory"
'    Case ObjectBusy:                    Debug.Print "Object Busy, already in use in another thread"
'    Case InsufficientBuffer:            Debug.Print "Insufficient Buffer, buffer specified as an argument in the API call is not large enough"
'    Case NotImplemented:                Debug.Print "Method Not Implemented"
'    Case Win32Error:                    Debug.Print "Win32 Error"
'    Case WrongState:                    Debug.Print "Wrong State"
'    Case Aborted:                       Debug.Print "Method Aborted"
'    Case FileNotFound:                  Debug.Print "File Not Found"
'    Case ValueOverflow:                 Debug.Print "Value Overflow, arithmetic operation that produced a numeric overflow"
'    Case AccessDenied:                  Debug.Print "Access Denied"
'    Case UnknownImageFormat:            Debug.Print "Unknown Image Format"
'    Case FontFamilyNotFound:            Debug.Print "Font Family Not Found"
'    Case FontStyleNotFound:             Debug.Print "Font Style Not Found"
'    Case NotTrueTypeFont:               Debug.Print "Not TrueType Font"
'    Case UnsupportedGdiplusVersion:     Debug.Print "Unsupported Gdiplus Version"
'    Case GdiplusNotInitialized:         Debug.Print "Gdiplus Not Initialized"
'    Case PropertyNotFound:              Debug.Print "Property Not Found, does not exist in the image"
'    Case PropertyNotSupported:          Debug.Print "Property Not Supported, not supported by the format of the image"
'    Case ProfileNotFound:               Debug.Print "Profile Not Found, color profile required to save an image in CMYK format was not found"
'    Case Else:                          Debug.Print "Error Not Specified"
'    End Select
'    '
'    Stop
'
'   On Error GoTo 0
'   Exit Sub
'
'Retn_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Retn of Form dock"
'End Sub




'
'
'
'
'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
'<assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0" xmlns:asmv3="urn:schemas-microsoft-com:asm.v3">
'    <assemblyIdentity
'        Version = "2002.10.0.25"
'        processorArchitecture = "X86"
'        name = "vb6.exe"
'        type="win32" />
'    <description>WindowsExecutable</description>
'    <dependency>
'        <dependentAssembly>
'            <assemblyIdentity
'                type="win32"
'                name = "Microsoft.Windows.Common-Controls"
'                Version = "6.0.0.0"
'                processorArchitecture = "X86"
'                publicKeyToken = "6595b64144ccf1df"
'                language="*" />
'        </dependentAssembly>
'    </dependency>
'    <asmv3:application>
'        <asmv3:windowsSettings xmlns="http://schemas.microsoft.com/SMI/2005/WindowsSettings">
'            <dpiAware>true</dpiAware>
'        </asmv3:windowsSettings>
'    </asmv3:application>
'    <compatibility xmlns="urn:schemas-microsoft-com:compatibility.v1">
'        <application>
'            <supportedOS Id="{e2011457-1546-43c5-a5fe-008deee3d3f0}" />
'            <supportedOS Id="{35138b9a-5d96-4fbd-8e2d-a2440225f93a}" />
'            <supportedOS Id="{4a2f28e3-53b9-4441-ba9c-d69d4a4a6e38}" />
'            <supportedOS Id="{1f676c76-80e1-4239-95bb-83d0f6d0da78}" />
'            <supportedOS Id="{8e0f7a12-bfb3-4fe8-b9a5-48fd50a15a9a}" />
'        </application>
'    </compatibility>
'</assembly>

'Private Sub sleepTimer_Timer()
'        ' .nn
'    ' The device went to sleep with the use of the sleep command, therefore
'    ' the dock has been raised but when the system restarted the mouse ended up outside
'    ' of the dock area. So, lower dock by redrawing the small icons.
'    If outsideDock = True And animatedIconsRaised = True Then
'        If msgCnt = 0 Then MsgBox "1. just woke from sleep"
'        msgCnt = 1
'    End If
'End Sub




'Private Function WindowProc(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
'
'   ' // capture messages //
'
'   Select Case wMsg
'
'         Case WM_POWERBROADCAST ' Sent to an application to notify it of power-management events.
'
'            ' show messages in listbox for testing
'            'FMsgSink.List1.AddItem "WM_POWERBROADCAST, wParam = " & wParam & " lParam = " & lParam
'
'            ' coming out of sleep mode would be...?
'            If wParam = enPowerBroadcastType.PBT_APMRESUMESUSPEND Then
'                ' do something here
'                'MsgBox "2. just woke from sleep"
'            End If
'
'            ' going in to sleep mode would be...?
'            If wParam = enPowerBroadcastType.PBT_APMSUSPEND Then
'
'
'                ' do something here
'            End If
'
'            ' .Do Not Remove!
'            WindowProc = DefWindowProc(hWnd, wMsg, wParam, lParam)
'
'      Case Else
'         ' Default processing...Do Not Remove!
'         WindowProc = DefWindowProc(hWnd, wMsg, wParam, lParam)
'
'   End Select
'
'End Function








' .58 DAEB 21/04/2021 frmMain.frm added timer and vars to check to see if the system has just emerged from sleep
'---------------------------------------------------------------------------------------
' Procedure : sleepTimer_Timer
' Author    : beededea
' Date      : 21/04/2021
' Purpose   : timer that stores the last time
' if the current time is greater than the last time stored by more than 30 seconds we can assume the system
' has been sent to sleep, if the two are significantly different then we reorganise the dock
'---------------------------------------------------------------------------------------
'
Private Sub sleepTimer_Timer()
    Dim strTimeNow As Date: strTimeNow = #1/1/2000 12:00:00 PM#  'set a variable to compare for the NOW time
    Dim lngSecondsGap As Long: lngSecondsGap = 0  ' set a variable for the difference in time
    
    On Error GoTo sleepTimer_Timer_Error

    sleepTimer.Enabled = False
    strTimeNow = Now()
    
    lngSecondsGap = DateDiff("s", strTimeThen, strTimeNow)
    strTimeThen = Now()

    If lngSecondsGap > 30 Then
        'MsgBox "System has just woken up from a sleep"
        'MessageBox Me.hwnd, "System has just woken up from a sleep - animatedIconsRaised =" & animatedIconsRaised, "SteamyDock Information Message", vbOKOnly

        ' close and re-open the database to test RAM reduction
'        Call closeDatabase
'        Call connectSQLDatabase
'
'        Sleep 2000
        
        ' at this point we lower the dock and redraw the small icons.
        Call animateTimer_Timer
    End If
    
    sleepTimer.Enabled = True

    On Error GoTo 0
    Exit Sub

sleepTimer_Timer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure sleepTimer_Timer of Form dock"

End Sub


''---------------------------------------------------------------------------------------
'' Procedure : transit
'' Author    : beededea
'' Date      : 17/05/2021
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Private Sub transit(fromX, fromY, toX, toY)
'
'    On Error GoTo transit_Error
'
'
'
'    On Error GoTo 0
'    Exit Sub
'
'transit_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure transit of Form dock"
'End Sub

' .86 DAEB 08/12/2022 frmMain.frm Added new timer to inspect each target command in turn and highlight if missing.
'---------------------------------------------------------------------------------------
' Procedure : targetExistsTimer_Timer
' Author    : beededea
' Date      : 08/12/2022
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub targetExistsTimer_Timer()
    On Error GoTo targetExistsTimer_Timer_Error

    Call checkTargetCommandValidity

    On Error GoTo 0
    Exit Sub

targetExistsTimer_Timer_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure targetExistsTimer_Timer of Form dock"
            Resume Next
          End If
    End With
End Sub
' .86 DAEB 08/12/2022 frmMain.frm Added new timer to inspect each target command in turn and highlight if missing.
'---------------------------------------------------------------------------------------
' Procedure : checkTargetCommandValidity
' Author    : beededea
' Date      : 08/12/2022
' Purpose   : Checks each target command for validity and sets a flag in an array to place a red X on the icon.
'             Written using GOTOs as VB6 does not have a CONTINUE command, I will rewrite this.
'---------------------------------------------------------------------------------------
'
Private Sub checkTargetCommandValidity()
    
    On Error GoTo checkTargetCommandValidity_Error

    Dim useloop As Integer: useloop = 0
    Dim thisCommand As String: thisCommand = vbNullString
    Dim userprof As String: userprof = vbNullString
    Dim folderPath As String: folderPath = vbNullString
    Dim fileSuffixArray() As String: ' fileSuffixArray() = vbNullString
    Dim executableFileString As String: executableFileString = vbNullString
    Dim suffixElement As Variant
    Dim testURL As String: testURL = vbNullString
    Dim pathString As String: pathString = vbNullString
    Dim pathArray() As String: ' pathArray() = vbNullString
    Dim pathElement As Variant ' you cannot initialise a variant
    Dim currentCommand As String: currentCommand = vbNullString
    ' Dim stringKeyValue As String
    
    executableFileString = "com cmd msc cpl bat exe"
    pathString = Environ$("path")
    
    For useloop = 1 To rdIconUpperBound
        ' stringKeyValue =  CStr(useloop)
        sDockIcons(useloop).TargetExists = "0"

        ' instead of looping through all the command stored in the docksettings.ini file, we now store all the current commands in an array
        ' we loop through the array much quicker than looping through the temporary settings file and extracting the commands from each

        ' if the array location is empty then use GOTO to jump to the next iteration, ' sorry! VB6 has no continue.
        If sDockIcons(useloop).Command = vbNullString Then GoTo l_next_iteration
        thisCommand = sDockIcons(useloop).Command

        If fFExists(thisCommand) Then
            GoTo l_next_iteration ' when we match a condition we loop over the subsequent conditions to iterate over the next item.
        End If
                    
        If fDirExists(thisCommand) Then         ' is it a folder?
            GoTo l_next_iteration
        End If

        If InStr(thisCommand, "::{") Then      ' is it a folder?
            GoTo l_next_iteration
        End If
                        
        If InStr(thisCommand, "%userprofile%") Then
            userprof = Environ$("USERPROFILE")
            thisCommand = Replace(thisCommand, "%userprofile%", userprof)
            If fFExists(thisCommand) Then
                GoTo l_next_iteration
            End If
        End If
        
        If InStr(thisCommand, "%systemroot%") Then
            userprof = Environ$("SYSTEMROOT")
            thisCommand = Replace(thisCommand, "%systemroot%", userprof)
            If fFExists(thisCommand) Then
                GoTo l_next_iteration
            End If
        End If
        
        If fDirExists(thisCommand) Then         ' is it a folder? for the second time
            GoTo l_next_iteration
        End If
        
        ' Rocketdock commands compatibility
        If thisCommand = "[Quit]" Then
            GoTo l_next_iteration
        End If

        If thisCommand = "[Settings]" Then
            GoTo l_next_iteration
        End If

        If thisCommand = "[Icons]" Then
            GoTo l_next_iteration
        End If

        If thisCommand = "[RecycleBin]" Then
            GoTo l_next_iteration
        End If
        
        ' is the target a URL?
        testURL = Left(thisCommand, 3)
        If testURL = "htt" Or testURL = "www" Then
            GoTo l_next_iteration
        End If

        ' check in the windows folder, this is also done in the PATH check below but this one is quicker.
        If fDirExists(Environ$("windir") & thisCommand) Then
            GoTo l_next_iteration
        End If
        
        ' contains "start" so a settings command
        If InStr(LCase$(Left$(thisCommand, 5)), "start") <> 0 Then
            GoTo l_next_iteration
        End If
    
        ' check in the windows folder, this is also done in the PATH check below but this one is quicker.
        If fDirExists(Environ$("windir") & thisCommand) Then
            GoTo l_next_iteration
        End If
        
        ' these next two splits are meant to be at this location, to minimise them occurring
        
        'Use Split function to divide up the individual parts of the environment PATH string
        ' we do not want to do this every time, only when necessary and only once.
        If Not IsArrayInitialized(pathArray) Then pathArray = Split(pathString, ";")
        
        ' Use Split function to divide up the component parts of the suffix string
        ' we do not want to do this every time, only when necessary and only once.
        If Not IsArrayInitialized(fileSuffixArray) Then fileSuffixArray = Split(executableFileString)

        'iterate through the array created to work on each value, admin tools ends with .msc, .cpl, bat or exe
        For Each suffixElement In fileSuffixArray
            ' extract the suffix
            ' if the suffix is valid
            
            If InStr(thisCommand, "." & suffixElement) = 0 Then
                currentCommand = thisCommand & "." & suffixElement
            Else
                currentCommand = thisCommand
            End If
            
            If fFExists(currentCommand) Then ' if the file exists and is valid
                    GoTo l_next_iteration
            Else
                For Each pathElement In pathArray
                    If fFExists(pathElement & "\" & currentCommand) Then
                        GoTo l_next_iteration
                    End If
                Next pathElement
            End If
        Next suffixElement

l_set_flag:
        ' set a flag to enable a small 'x' on this icon
        sDockIcons(useloop).TargetExists = "1"

l_next_iteration:
    Next useloop
    
    On Error GoTo 0
    Exit Sub

checkTargetCommandValidity_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure checkTargetCommandValidity of Form dock"
            Resume Next
          End If
    End With

End Sub
' .90 DAEB 08/12/2022 frmMain.frm Added routine to check for an array that has already been initialised
'---------------------------------------------------------------------------------------
' Procedure : IsArrayInitialized
' Author    : beededea
' Date      : 09/12/2022
' Purpose   :
'---------------------------------------------------------------------------------------
'
Function IsArrayInitialized(arr As Variant) As Boolean
    On Error GoTo IsArrayInitialized_Error

    If Not IsArray(arr) Then Err.Raise 13
    On Error Resume Next
    IsArrayInitialized = (LBound(arr) <= UBound(arr))

    On Error GoTo 0
    Exit Function

IsArrayInitialized_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure IsArrayInitialized of Form dock"
            Resume Next
          End If
    End With
End Function



'---------------------------------------------------------------------------------------
' Procedure : ScreenResolutionTimer_Timer
' Author    : beededea
' Date      : 17/05/2021
' Purpose   : for handling rotation of the screen in tablet mode or a resolution change
'             possibly due to an old game in full screen mode.
'---------------------------------------------------------------------------------------
'
Private Sub ScreenResolutionTimer_Timer()

    On Error GoTo ScreenResolutionTimer_Timer_Error
    
    screenHeightPixels = GetDeviceCaps(dock.hDC, VERTRES)
    screenWidthPixels = GetDeviceCaps(dock.hDC, HORZRES)
    
    If Not (screenHeightPixels = oldScreenHeightPixels) Or Not (screenWidthPixels = oldScreenWidthPixels) Then
        ' only restart the dock if the resolution has changed and the dock has not been deliberately hidden
        ' this prevents SD restarting and taking focus when a game changes the screen resolution.
        If dockHidden = False Then
            Call restartSteamydock
        End If
        
        'store the resolution change
        oldScreenHeightPixels = screenHeightPixels
        oldScreenWidthPixels = screenWidthPixels
        
    End If
    
    On Error GoTo 0
    Exit Sub

ScreenResolutionTimer_Timer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure ScreenResolutionTimer_Timer of Form dock"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : hourglassTimer_Timer
' Author    : beededea
' Date      : 30/04/2021
' Purpose   : ' .63 DAEB 29/04/2021 frmMain.frm load a small rotating hourglass image into the collection, used to signify running actions
'---------------------------------------------------------------------------------------
'
Private Sub hourglassTimer_Timer()
' load a small rotating hourglass image into the collection, used to signify running actions
    On Error GoTo hourglassTimer_Timer_Error

    hourglassTimerCount = hourglassTimerCount + 1
    If hourglassTimerCount > 5 Then hourglassTimerCount = 1
    
    hourglassimage = "hourglass" & hourglassTimerCount & "resizedImg128"

    On Error GoTo 0
    Exit Sub

hourglassTimer_Timer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure hourglassTimer_Timer of Form dock"

End Sub

'---------------------------------------------------------------------------------------
' Procedure : fValidateComponents
' Author    : beededea
' Date      : 21/12/2022
' Purpose   : exits immediately if a component is missing
'---------------------------------------------------------------------------------------
'
Private Function fValidateComponents() As Boolean
    On Error GoTo fValidateComponents_Error

    ' folder checks
    fValidateComponents = reportMissingDir(sdAppPath & "\sounds")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingDir(sdAppPath & "\icons")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingDir(sdAppPath & "\skins")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingDir(sdAppPath & "\dockSettings")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingDir(sdAppPath & "\help")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingDir(sdAppPath & "\iconSettings")
    If fValidateComponents = False Then Exit Function
'    fValidateComponents = reportMissingDir(sdAppPath & "\arse")
'    If fValidateComponents = False Then Exit Function
'
    
    fValidateComponents = reportMissingFile(sdAppPath & "\appIdent.csv")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\busy-F1-32x32x24.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\busy-F2-32x32x24.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\busy-F3-32x32x24.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\busy-F4-32x32x24.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\busy-F5-32x32x24.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\busy-F6-32x32x24.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\red.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\SteamyDock-splash.jpg")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\red-X.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\blank.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\separator.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\busycog.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\tinyCircle.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\nixietubelargeQ.png")
    If fValidateComponents = False Then Exit Function
    fValidateComponents = reportMissingFile(sdAppPath & "\smallGoldCoin.png")
    If fValidateComponents = False Then Exit Function
    
    On Error GoTo 0
    Exit Function

fValidateComponents_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure fValidateComponents of Form dock"
            Resume Next
          End If
    End With
End Function


'---------------------------------------------------------------------------------------
' Procedure : reportMissingDir
' Author    : beededea
' Date      : 09/01/2023
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Function reportMissingDir(ByVal folderToCheck As String) As Boolean
    On Error GoTo reportMissingDir_Error

    reportMissingDir = True
    If Not fDirExists(folderToCheck) Then
        MsgBox "Essential component missing. Unable to find this folder: " & vbCr & vbCr & folderToCheck & vbCr & _
             vbCr & "Please re-install as some functions may not work properly." & _
             vbCr & "SteamyDock will now attempt to run but you may have to kill the steamydock process manually."
        reportMissingDir = False
    End If

    On Error GoTo 0
    Exit Function

reportMissingDir_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure reportMissingDir of Form dock"
            Resume Next
          End If
    End With
End Function


'---------------------------------------------------------------------------------------
' Procedure : reportMissingFile
' Author    : beededea
' Date      : 09/01/2023
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Function reportMissingFile(ByVal fileToCheck As String) As Boolean
    On Error GoTo reportMissingFile_Error

    reportMissingFile = True
    If Not fFExists(fileToCheck) Then
        MsgBox "Essential component missing. Unable to find this folder: " & vbCr & vbCr & fileToCheck & vbCr & _
             vbCr & "Please re-install as some functions may not work properly." & _
             vbCr & "SteamyDock will now attempt to run but you may have to kill the steamydock process manually."
        reportMissingFile = False
    End If

    On Error GoTo 0
    Exit Function

reportMissingFile_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure reportMissingFile of Form dock"
            Resume Next
          End If
    End With
End Function

'---------------------------------------------------------------------------------------
' Procedure : selectBubbleType
' Author    : beededea
' Date      : 09/01/2023
' Purpose   : there are three animation subroutines for the bubble animation
'---------------------------------------------------------------------------------------
'
Private Sub selectBubbleType(ByVal animationType As Integer)

    On Error GoTo selectBubbleType_Error

    Select Case animationType
        Case 1
            Call sequentialBubbleAnimation ' the main animation
            'Call updateDisplayFromIconCollection
        Case 2
            Call drawDockByCursorEntryPosition ' only when dockJustEntered = True
        Case 3
            Call drawSmallStaticIcons ' simple static redraw of the small icons
    End Select

    On Error GoTo 0
    Exit Sub

selectBubbleType_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure selectBubbleType of Form dock"
            Resume Next
          End If
    End With
    
End Sub



' .nn DAEB 16/04/2022 frmMain.frm new timer to force reveal the dock when the hiding process has ended
'---------------------------------------------------------------------------------------
' Procedure : forceHideRevealTimer_Timer
' DateTime  : 16/04/2022 12:59
' Author    : beededea
' Purpose   : Reveals the dock 0 - 1.5 secs after the hiding process has ended
'---------------------------------------------------------------------------------------
'
Private Sub forceHideRevealTimer_Timer()
    Dim itIs As Boolean: itIs = False

   On Error GoTo forceHideRevealTimer_Timer_Error

        'if the dock has been manually revealed by the user and another app has been run in the meantime
        ' then the autoHideProcessName will be blank
        If autoHideProcessName = vbNullString Then
            forceHideRevealTimer.Enabled = False
            Exit Sub
        End If
        
        ' check to see if the process that hid the dock is still running
        ' the dock will not automatically appear until the process that hid it has finished (full screen games)
        itIs = IsRunning(autoHideProcessName)
        If itIs = True Then
            ' the timer will continue to run
            Exit Sub
        Else
            autoHideProcessName = vbNullString
            forceHideRevealTimer.Enabled = False
            Call ShowDockNow
        End If

   On Error GoTo 0
   Exit Sub

forceHideRevealTimer_Timer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure forceHideRevealTimer_Timer of Form dock"
    
End Sub


Private Sub setSounds()
    
    If rDSoundSelection = "0" Then
        soundtoplay = vbNullString
    ElseIf rDSoundSelection = "1" Then
        soundtoplay = sdAppPath & "\sounds\ting.wav"
    ElseIf rDSoundSelection = "2" Then
        soundtoplay = sdAppPath & "\sounds\click.wav"
    End If
End Sub


Private Sub setSomeValues()
    dockOpacity = 100
    dockLoweredTime = Now
    rdDefaultYPos = 6
    dockJustEntered = True
    bounceZone = 75 ' .82 DAEB 12/07/2021 frmMain.frm Add the BounceZone as a configurable variable.
    msgBoxOut = True
    msgLogOut = True
    strTimeThen = Now()
    autoHideMode = "fadeout"
    selectedIconIndex = 999 ' sets the icon to bounce index to something that will never occur
    bounceTimerRun = 1
    sDBounceStep = 4 ' we can add a slider for this in the dockSettings later
    sDBounceInterval = 5
    
End Sub


 '---------------------------------------------------------------------------------------
' Procedure : setDPIAware
' Author    : beededea
' Date      : 28/03/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub setDPIAware()
    Const S_OK = &H0&, E_INVALIDARG = &H80070057, E_ACCESSDENIED = &H80070005

   On Error GoTo setDPIAware_Error

    Select Case SetProcessDpiAwareness(Process_System_DPI_Aware)
        'Case S_OK:           MsgBox "The current process is set as dpi aware.", vbInformation
        Case E_INVALIDARG:   MsgBox "The value passed in is not valid.", vbCritical
        Case E_ACCESSDENIED: MsgBox "The DPI awareness is already set, either by calling this API " & _
                                    "previously or through the application (.exe) manifest.", vbCritical
    End Select

   On Error GoTo 0
   Exit Sub

setDPIAware_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure setDPIAware of Form rDIconConfigForm"
End Sub

    
'---------------------------------------------------------------------------------------
' Procedure : tmrWriteDatabase_Timer
' Author    : beededea
' Date      : 17/10/2026
' Purpose   : only writes the database when the dock is not in use
'---------------------------------------------------------------------------------------
'
Private Sub tmrWriteDatabase_Timer()

    On Error GoTo tmrWriteDatabase_Timer_Error
    
    'if the dock has been idle for three seconds write the database
    
'    Dim lastInputVar As LASTINPUTINFO
'    Dim currentIdleTime As Long: currentIdleTime = 0
'
'    ' check to see if the app has not been used for a while, ie it has been idle
'
'    lastInputVar.cbSize = Len(lastInputVar)
'    Call GetLastInputInfo(lastInputVar)
'    currentIdleTime = GetTickCount - lastInputVar.dwTime
'
'    'MsgBox "current idle time " & currentIdleTime
'
'    ' only allows the function to continue only if the dock has been idle for more than 3 secs
'    If currentIdleTime < 5 Then Exit Sub

    If animatedIconsRaised = True Then Exit Sub
        
    Call writeIconStateToDatabase
    
    tmrWriteDatabase.Enabled = False
    
    'MsgBox "database written"

    On Error GoTo 0
    Exit Sub

tmrWriteDatabase_Timer_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure tmrWriteDatabase_Timer of Form dock"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : tmrWriteCache_Timer
' Author    : beededea
' Date      : 02/07/2025
' Purpose   : writing the in-memory cache to disc. The data relating to the icons is written to an array to avoid any user delay,
'             the writing to disc is VERY slow resulting in 15 seconds pause. However, we still need to write the data to disc.
'---------------------------------------------------------------------------------------
'
'Private Sub tmrWriteCache_Timer()
'
'    On Error GoTo tmrWriteCache_Timer_Error
'
'    Dim useloop As Integer: useloop = 0
'    Dim startRecord As Integer: startRecord = 0
'    Dim fromArray As Boolean: fromArray = False
'    Dim toArray As Boolean: toArray = False
'    Dim lngReturn As Long: lngReturn = 0
'    Static startTime As Date
'    Dim EndTime As Date: EndTime = 0
'    Dim duration As Long: duration = 0
'    Static interruptions As Integer
'    Static lastRecordCommitted As Integer
'
'    If gblRequiresCommitToDisc = False Then Exit Sub
'    If gblOutsideDock = False Then Exit Sub ' if we are inside the dock then exit immediately
'
'    If startTime = "00:00:00" Then startTime = time()
'
'    ' just for safety's sake we stop this timer, so VB6 does not even attempt to initiate a send run whilst it is doing its thing
'    tmrWriteCache.Enabled = False
'
'    ' here we determine the start record where the write to disc should start, this is the point at which the add or delete operation has occurred
'    startRecord = 0
'    If lastRecordCommitted = 0 Then
'        lastRecordCommitted = glbStartRecord
'    Else
'        startRecord = lastRecordCommitted + 1
'    End If
'
'    ' we set the boolean values for writing from the array and out to the disc
'    fromArray = True
'    toArray = False
'
'    'loop from the start operation value to the end
'    For useloop = startRecord To rdIconUpperBound
'        If (useloop) Mod 2 = 0 Then
'
'            'check idle state every 2 writes - as the dock is a full screen app this test only worked when the cursor was active within another application
''            lastInputVar.cbSize = Len(lastInputVar)
''            Call GetLastInputInfo(lastInputVar)
''            currentIdleTime = GetTickCount - lastInputVar.dwTime
''            If currentIdleTime < 500 Then
'
'            ' during the slow writing of the details we regulalry test the position of the cursor, if it is within the dock boundaries then we leave the routine straight away
'            lngReturn = GetCursorPos(apiMouse) ' return the mouse position every 4 - 200ms - sufficient
'            gblOutsideDock = fTestCursorWithinDockYPosition()
'
'            If gblOutsideDock = False Then
'                tmrWriteCache.Enabled = True ' we exit early but the data still needs to be written to disc
'                interruptions = interruptions + 1
'                Exit Sub
'            End If
'        End If
'        ' read from the arrays
'        Call readIconParamsFromDb( useloop, dockSettingsFile, fromArray)
'
'        ' very slow using writeinifile APIs, needs improvement.
'        Call writeIconSettingsIni( useloop, dockSettingsFile, toArray)
'
'        lastRecordCommitted = useloop
'        gblRecordsToCommit = rdIconUpperBound - lastRecordCommitted
'    Next useloop
'
'    ' calculate the write timing variables and report
'    EndTime = time()
'    duration = DateDiff("s", startTime, EndTime)
'    MsgBox "Written settings to file - Done. " & lastRecordCommitted - glbStartRecord & " records, last run taking " & duration & " seconds with " & interruptions & " interruptions"
'    startTime = #1/1/2000 12:00:00 PM#
'
'    'set the final cache variables back to default
'    gblRequiresCommitToDisc = False
'    glbStartRecord = 0
'    lastRecordCommitted = 0
'
'   On Error GoTo 0
'   Exit Sub
'
'tmrWriteCache_Timer_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure tmrWriteCache_Timer of Form dock"
'
'End Sub

'---------------------------------------------------------------------------------------
' Procedure : wallpaperTimer_Timer
' Author    : beededea
' Date      : 06/05/2025
' Purpose   : derive the next wallpaper from the current, alphabetically returned by Dir(), sort not guaranteed - but fine for this, no need to be quick
'             if background auto-switching is enabled and the interval exceeds the specified timer then change the wallpaper
'---------------------------------------------------------------------------------------
'
Private Sub wallpaperTimer_Timer()
    Dim wallpaperLastTimeChangedInSecs As Double: wallpaperLastTimeChangedInSecs = 0
    Dim intervalInSecs As Double: intervalInSecs = 0
    Dim currentTimeInSecs As Double: currentTimeInSecs = 0
    Dim MyPath  As String: MyPath = vbNullString
    Dim myName As String: myName = vbNullString
    Dim wallpaperFileArray() As String
    Dim fileCount As Integer: fileCount = 0
    Dim wallpaperIndex As Integer: wallpaperIndex = 0
    Dim currentWallpaperIndex As Integer: currentWallpaperIndex = 0
    Dim wallpaperFullPath As String: wallpaperFullPath = vbNullString

    On Error GoTo wallpaperTimer_Timer_Error
    
    ' re-read the values of this switch as this value may change dynamically using dockSettings
    rDAutomaticWallpaperChange = GetINISetting("Software\SteamyDock\DockSettings", "AutomaticWallpaperChange", dockSettingsFile)
    If rDAutomaticWallpaperChange <> "1" Then Exit Sub
    
    ' re-read the values of these values as theymay change dynamically using dockSettings
    rDWallpaperTimerInterval = GetINISetting("Software\SteamyDock\DockSettings", "WallpaperTimerInterval", dockSettingsFile)
    
    ' derive the last wallpaper change and other values in seconds
    wallpaperLastTimeChangedInSecs = fSecondsFromDateString(rDWallpaperLastTimeChanged) ' eg. rDWallpaperLastTimeChanged="2022-02-03 13:18:08.185"
    currentTimeInSecs = fSecondsFromDateString(Now())
    
    intervalInSecs = CDbl(rDWallpaperTimerInterval * 60)
    
    ' compare current time to the last changed time along with the specified interval
    If currentTimeInSecs > (wallpaperLastTimeChangedInSecs + intervalInSecs) Then
    
        ' re-read the values of these values as theymay change dynamically using dockSettings
        rDWallpaper = GetINISetting("Software\SteamyDock\DockSettings", "Wallpaper", dockSettingsFile)
        rDWallpaperStyle = GetINISetting("Software\SteamyDock\DockSettings", "WallpaperStyle", dockSettingsFile)
    
        MyPath = sdAppPath & "\Wallpapers"
        If Not fDirExists(MyPath) Then
            MsgBox "WARNING - The Wallpapers folder is not present in the correct location " & App.Path
        End If
        
        fileCount = fCountFilesDir(MyPath)
        ReDim wallpaperFileArray(fileCount - 1)
        
        ' derive a list of the files in the wallpaper folder
        myName = Dir(MyPath & "\", vbDirectory)   ' Retrieve the first entry.
        Do While myName <> ""   ' Start the loop.
           ' Ignore the current directory and the encompassing directory.
           If myName <> "." And myName <> ".." Then
              ' Use bitwise comparison to make sure MyName is a directory.
              If (GetAttr(MyPath & "\" & myName) And vbDirectory) = vbDirectory Then
                 'Debug.Print MyName   ' Display entry only if it
              End If   ' it represents a directory.
           End If
           myName = Dir   ' Get next entry.
           If myName <> "." And myName <> ".." And myName <> "" Then
                wallpaperFileArray(wallpaperIndex) = myName
                
               
                'if the current wallpaper is found in the list then store the current index
                If wallpaperFileArray(wallpaperIndex) = rDWallpaper Then
                    currentWallpaperIndex = wallpaperIndex
                End If
        
                wallpaperIndex = wallpaperIndex + 1
           End If
        Loop
        
        ' increment the wallpaper index by one and select that wallpaper file
        currentWallpaperIndex = currentWallpaperIndex + 1
        If currentWallpaperIndex >= fileCount - 1 Then currentWallpaperIndex = 0
        rDWallpaper = wallpaperFileArray(currentWallpaperIndex)
    
        wallpaperFullPath = sdAppPath & "\wallpapers\" & rDWallpaper
            
        ' save the last time the wallpaper changed
        rDWallpaperLastTimeChanged = CStr(Now())
        
        ' change the wallpaper
        If fFExists(wallpaperFullPath) Then
            Call changeWallpaper(wallpaperFullPath, rDWallpaperStyle)
        End If
        
        ' save the new wallpaper name
        PutINISetting "Software\SteamyDock\DockSettings", "Wallpaper", rDWallpaper, dockSettingsFile
        PutINISetting "Software\SteamyDock\DockSettings", "WallpaperLastTimeChanged", rDWallpaperLastTimeChanged, dockSettingsFile
    End If

   On Error GoTo 0
   Exit Sub

wallpaperTimer_Timer_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure wallpaperTimer_Timer of Form dock"

End Sub

'---------------------------------------------------------------------------------------
' Procedure : fCountFilesDir
' Author    : beededea
' Date      : 06/05/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Function fCountFilesDir(ByVal thisFolder As String) As Long
   Dim s As String: s = vbNullString
   Dim z As Long: z = 0

   On Error GoTo fCountFilesDir_Error

      s = Dir(thisFolder & "\*.*")
      Do
         If Len(s) = 0 Then
            Exit Do
         End If
         If (GetAttr(thisFolder & "\" & s) And vbDirectory) = 0 Then
            z = z + 1
          End If
         s = Dir()
      Loop
      
      fCountFilesDir = z

   On Error GoTo 0
   Exit Function

fCountFilesDir_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure fCountFilesDir of Form dock"
End Function
'---------------------------------------------------------------------------------------
' Procedure : fSecondsFromDateString
' Author    : Olaf Schmidt
' Date      : 18/03/2022
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Function fSecondsFromDateString(ByVal dateString As String, Optional msFrac As Integer) As Currency
Const Estart As Double = #1/1/1970#

    Dim c As String
    Dim e As String
    Dim d As Date
    
    c = mID$(dateString, 1, 19)
    d = CDate(c)
    msFrac = Val(mID$(dateString, 21, 3))
    
    fSecondsFromDateString = CLng((d - Estart) * 86400) '  1643899670

    On Error GoTo 0
    Exit Function

fSecondsFromDateString_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure fSecondsFromDateString of Module modCommon"
            Resume Next
          End If
    End With
End Function



'---------------------------------------------------------------------------------------
' Procedure : validateInputs
' Author    : beededea
' Date      : 17/06/2020
' Purpose   : validate the relevant entries from the settings.ini file in user appdata
'---------------------------------------------------------------------------------------
'
Private Sub validateInputs()
    
   On Error GoTo validateInputs_Error
                    
    'If gblFormPrimaryHeightTwips = vbNullString Then gblFormPrimaryHeightTwips = CStr(gblStartFormHeight)
        
   On Error GoTo 0
   Exit Sub

validateInputs_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure validateInputs of form modMain"
End Sub

' on the process timer that tests for running proceses and if it makes a match , placing a cog above the  icon

' isRunning can return an optional processID
' store the process id in an array

' 'store the hwnd of the process


Private Sub mySub()
    Dim windowHwnd As Long
    Dim processID As Long
    
    ' see if the thumbnail image is already in the collection, if so, extract that and display it
    ' if cThumbnail(location) = true then
        'look in the processID array for this icon to see if there is a processID, if there is, then use it
        'if icoProcessIDArray(selectediconindex) <> 0 then
            'look in the hwnd array for this icon to see if there is a hwnd, if there is, then use it
            'if icoHWNDArray(selectediconindex) <> 0 then
            
                ' obtain the handle from the processID, bypass if windowHWND is already in the array
                windowHwnd = getProcessWindowHandle(processID)
                
                ' drop the windowHWND in the hwnd array (cache)
                '  icoHWNDArray(selectediconindex)=windowHwnd
                
                ' capture the current window image into a hidden picturebox
                Call captureWindow(windowHwnd)
                
                'use GDI+ to resize
                ' resizeAndLoadImgToCollection
                
                ' drop the image in a collection
                'cThumbnail(location) =
            'endif
        ' endif
    ' endif
    
End Sub

Private Function getProcessWindowHandle(ByVal processID As Long) As Long
    Dim windowHwnd As Long
    ' enumerate all windows and find the associated pid of each, returning the hWnd of the window associated with the given PID
    Call fEnumWindows(processID)
    windowHwnd = storeWindowHwnd

End Function

Private Sub captureWindow(ByVal thisWindowHWND As Long)
    Dim lhDC            As Long
    Dim lhWnd As Long
    Dim udtWndRect      As RECT
    Dim lWidth          As Long
    Dim lHeight         As Long
 
    'lhWnd = FindWindow("Notepad", vbNullString)
    lhWnd = thisWindowHWND
    lhDC = GetWindowDC(lhWnd)
 
    GetWindowRect lhWnd, udtWndRect
 
    lWidth = udtWndRect.Right - udtWndRect.Left
    lHeight = udtWndRect.Bottom - udtWndRect.Top
 
    picture1.Cls
 
    BitBlt picture1.hDC, _
             0, 0, _
             lWidth, _
             lHeight, _
           lhDC, _
             0, _
             0, _
             vbSrcCopy
 
    ReleaseDC Me.hWnd, lhDC
    picture1.Refresh
End Sub




''---------------------------------------------------------------------------------------
'' Procedure : idleTimer_Timer
'' Author    : beededea
'' Date      : 28/03/2025
'' Purpose   :
''---------------------------------------------------------------------------------------
''
'Private Sub idleTimer_Timer()
'
'    On Error GoTo idleTimer_Timer_Error
'
'    Dim lastInputVar As LASTINPUTINFO
'    Dim currentIdleTime As Long: currentIdleTime = 0
'
'    ' check to see if the app has not been used for a while, ie it has been idle
'
'    lastInputVar.cbSize = Len(lastInputVar)
'    Call GetLastInputInfo(lastInputVar)
'    currentIdleTime = GetTickCount - lastInputVar.dwTime
'
'    ' only allows the function to continue only if the dock has been idle for more than 3 secs
'    If currentIdleTime < 3000 Then Exit Sub
'
'   On Error GoTo 0
'   Exit Sub
'
'idleTimer_Timer_Error:
'
'    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure idleTimer_Timer of Form rDIconConfigForm"
'
'End Sub



Private Sub clickBlankTimer_Timer()
' In VB6 you cannot obtain a 1 millisecond timer. The clock resolution on Windows is not high enough.
' By default it increments 64 times per second. The smallest interval you can get is therefore 16 milliseconds.
    
    ' set the current icon key to that of the blank icon
    blankClickEvent = False
    clickBlankTimer.Enabled = False
End Sub

'---------------------------------------------------------------------------------------
' Procedure : clearAllMessageBoxRegistryEntries
' Author    : beededea
' Date      : 11/04/2023
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub clearAllMessageBoxRegistryEntries()
    On Error GoTo clearAllMessageBoxRegistryEntries_Error

    SaveSetting App.EXEName, "Options", "Show message" & "dragAndDeleteThisIcon", 0
    SaveSetting App.EXEName, "Options", "Show message" & "deleteThisIcon", 0
    SaveSetting App.EXEName, "Options", "Show message" & "confirmEachKill", 0
    SaveSetting App.EXEName, "Options", "Show message" & "confirmEachKillPutWindowBehind", 0
    

    On Error GoTo 0
    Exit Sub

clearAllMessageBoxRegistryEntries_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure clearAllMessageBoxRegistryEntries of Form dock"
            Resume Next
          End If
    End With
    
End Sub

'---------------------------------------------------------------------------------------
' Procedure : explorerTimer_Timer
' Author    : beededea
' Date      : 10/04/2023
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub explorerTimer_Timer()
    On Error GoTo explorerTimer_Timer_Error

    Call checkExplorerRunning

    On Error GoTo 0
    Exit Sub

explorerTimer_Timer_Error:

    With Err
         If .Number <> 0 Then
            MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure explorerTimer_Timer of Form dock"
            Resume Next
          End If
    End With
End Sub




