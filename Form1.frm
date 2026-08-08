VERSION 5.00
Begin VB.Form Kello 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Kello"
   ClientHeight    =   8760
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   10290
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8760
   ScaleWidth      =   10290
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   735
      Left            =   10680
      TabIndex        =   1
      Top             =   1440
      Width           =   1575
   End
   Begin VB.PictureBox Picture1 
      AutoRedraw      =   -1  'True
      Height          =   8775
      Left            =   0
      ScaleHeight     =   600
      ScaleMode       =   0  'User
      ScaleWidth      =   600
      TabIndex        =   0
      Top             =   0
      Width           =   10335
   End
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   12240
      Top             =   10920
   End
End
Attribute VB_Name = "Kello"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' API declaration for playing WAV files
Private Declare Function sndPlaySound Lib "winmm.dll" Alias "sndPlaySoundA" _
    (ByVal lpszSoundName As Long, ByVal uFlags As Long) As Long

' Sound constants
Private Const SND_ASYNC = &H1
Private Const SND_MEMORY = &H4

' Module-level buffer to hold WAV data
Private wavData() As Byte

Private Sub Form_Load()
    ' Load WAV from resource once
    wavData = LoadResData(101, "WAVE")
    
    Picture1.AutoRedraw = True
    Picture1.ScaleMode = vbPixels
    Picture1.BackColor = vbWhite
    
    Timer1.Interval = 1000 ' 1 second
    Timer1.Enabled = True
    
    DrawClock
End Sub

Private Sub Timer1_Timer()
    PlayTick
    DrawClock
End Sub

Private Sub Picture1_Resize()
    DrawClock
End Sub

Private Sub PlayTick()
    ' Ensure the buffer is loaded
    If UBound(wavData) > 0 Then
        sndPlaySound VarPtr(wavData(0)), SND_ASYNC Or SND_MEMORY
    End If
End Sub

Private Sub DrawClock()
    Dim cx As Integer, cy As Integer, r As Integer
    Dim hourAngle As Double, minAngle As Double, secAngle As Double
    Dim t As Date, i As Integer, angle As Double

    Picture1.Cls
    cx = Picture1.ScaleWidth \ 2
    cy = Picture1.ScaleHeight \ 2
    r = IIf(cx < cy, cx, cy) - 10

    ' Draw clock face
    Picture1.ForeColor = vbBlack
    Picture1.DrawWidth = 2
    Picture1.Circle (cx, cy), r

    ' Draw hour marks
    For i = 0 To 11
        angle = (i / 12) * 2 * 3.14159265358979 - 3.14159265358979 / 2
        Picture1.DrawWidth = 3
        Picture1.Line (cx + Cos(angle) * (r - 8), cy + Sin(angle) * (r - 8)) _
                     -(cx + Cos(angle) * (r - 2), cy + Sin(angle) * (r - 2)), vbBlack
    Next i

    ' Draw hour numbers 1 to 12
    Dim tx As Single, ty As Single
    Dim numRadius As Single
    Picture1.FontSize = 18
    numRadius = r - 38
    For i = 1 To 12
        angle = (i / 12) * 2 * 3.14159265358979 - 3.14159265358979 / 2
        tx = cx + Cos(angle) * numRadius
        ty = cy + Sin(angle) * numRadius
        Picture1.CurrentX = tx - Picture1.TextWidth(CStr(i)) / 2
        Picture1.CurrentY = ty - Picture1.TextHeight(CStr(i)) / 2
        Picture1.Print CStr(i)
    Next i

    ' Get current time
    t = Now

    ' Calculate hand angles
    hourAngle = ((Hour(t) Mod 12) + Minute(t) / 60) * 30 * 3.14159265358979 / 180 - 3.14159265358979 / 2
    minAngle = (Minute(t) + Second(t) / 60) * 6 * 3.14159265358979 / 180 - 3.14159265358979 / 2
    secAngle = Second(t) * 6 * 3.14159265358979 / 180 - 3.14159265358979 / 2

    ' Draw hour hand
    Picture1.DrawWidth = 25
    Picture1.ForeColor = vbBlack
    Picture1.Line (cx, cy)-(cx + Cos(hourAngle) * r * 0.65, cy + Sin(hourAngle) * r * 0.65)

    ' Draw minute hand
    Picture1.DrawWidth = 20
    Picture1.ForeColor = vbBlue
    Picture1.Line (cx, cy)-(cx + Cos(minAngle) * r * 0.85, cy + Sin(minAngle) * r * 0.85)

    ' Draw second hand
    Picture1.DrawWidth = 10
    Picture1.ForeColor = vbRed
    Picture1.Line (cx, cy)-(cx + Cos(secAngle) * r * 0.95, cy + Sin(secAngle) * r * 0.95)

    ' Draw center circle
    Picture1.DrawWidth = 1
    Picture1.ForeColor = vbBlack
    Picture1.Circle (cx, cy), 10
End Sub


