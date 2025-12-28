VERSION 5.00
Begin VB.Form frmSensorInput 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Choose Test Input"
   ClientHeight    =   7230
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4965
   Icon            =   "frmSensorInput.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7230
   ScaleWidth      =   4965
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkHprox 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Horizontal Position Present"
      Height          =   285
      Left            =   2565
      TabIndex        =   42
      ToolTipText     =   "Check if system has Horizontal position sensors (proximity)"
      Top             =   135
      Value           =   1  'Checked
      Width           =   2325
   End
   Begin VB.CheckBox chkHgeophones 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Horizontal Velocity Present"
      Height          =   285
      Left            =   2565
      TabIndex        =   41
      ToolTipText     =   "Check if system has horizontal velocity sensors (geophones)"
      Top             =   540
      Width           =   2325
   End
   Begin VB.CheckBox chkZgeophones 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Vertical Velocity Present"
      Height          =   285
      Left            =   2565
      TabIndex        =   40
      ToolTipText     =   "Check if system has vertical velocity sensors (geophones)"
      Top             =   945
      Width           =   2325
   End
   Begin VB.OptionButton optSystemType 
      BackColor       =   &H000080FF&
      Caption         =   "Non standard Layout"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   2
      Left            =   90
      TabIndex        =   39
      ToolTipText     =   "Isolators have non stardard sensors layout"
      Top             =   945
      Value           =   -1  'True
      Width           =   2370
   End
   Begin VB.OptionButton optSystemType 
      BackColor       =   &H00FFC0FF&
      Caption         =   "Y1-X2-Y3 Horiz Sensors"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   1
      Left            =   90
      TabIndex        =   38
      ToolTipText     =   "Isolator #1 has sensor Y, Iso#2 has sensor X, Iso #3 has sensor Y"
      Top             =   540
      Width           =   2370
   End
   Begin VB.OptionButton optSystemType 
      BackColor       =   &H00FFC0C0&
      Caption         =   "X1-Y2-X3 Horiz Sensors"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Index           =   0
      Left            =   90
      TabIndex        =   37
      ToolTipText     =   "Isolator #1 has sensor X, Iso#2 has sensor Y, Iso #3 has sensor X"
      Top             =   135
      Width           =   2370
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Z axis Vel"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   43
      Left            =   3330
      TabIndex        =   36
      Tag             =   "GA_Z"
      ToolTipText     =   "Input signal from a velocity axis (combined geophones value)"
      Top             =   6705
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFC0&
      Caption         =   "tY axis Vel"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   42
      Left            =   1755
      TabIndex        =   35
      Tag             =   "GATY"
      ToolTipText     =   "Input signal from a velocity axis (combined geophones value)"
      Top             =   6705
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFC0&
      Caption         =   "tX axis Vel"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   41
      Left            =   180
      TabIndex        =   34
      Tag             =   "GATX"
      ToolTipText     =   "Input signal from a velocity axis (combined geophones value)"
      Top             =   6705
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFFF&
      Caption         =   "tZ axis Vel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   40
      Left            =   3330
      TabIndex        =   33
      Tag             =   "GATZ"
      ToolTipText     =   "Input signal from a velocity axis (combined geophones value)"
      Top             =   6300
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Y axis Vel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   39
      Left            =   1755
      TabIndex        =   32
      Tag             =   "GA_Y"
      ToolTipText     =   "Input signal from a velocity axis (combined geophones value)"
      Top             =   6300
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Z axis Pos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   37
      Left            =   3330
      TabIndex        =   31
      Tag             =   "PA_Z"
      ToolTipText     =   "Input signal from a position axis (combined proximity value)"
      Top             =   5895
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "tY axis Pos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   36
      Left            =   1755
      TabIndex        =   30
      Tag             =   "PATY"
      ToolTipText     =   "Input signal from a position axis (combined proximity value)"
      Top             =   5895
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "tX axis Pos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   35
      Left            =   180
      TabIndex        =   29
      Tag             =   "PATX"
      ToolTipText     =   "Input signal from a position axis (combined proximity value)"
      Top             =   5895
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Inp Pressure"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   22
      Left            =   2565
      TabIndex        =   22
      Tag             =   "P_I0"
      ToolTipText     =   "Input signal from a pressure sensor"
      Top             =   4590
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Pressure 4"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   21
      Left            =   990
      TabIndex        =   21
      Tag             =   "P_I4"
      ToolTipText     =   "Input signal from a pressure sensor"
      Top             =   4590
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Pressure 3"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   20
      Left            =   3330
      TabIndex        =   20
      Tag             =   "P_I3"
      ToolTipText     =   "Input signal from a pressure sensor"
      Top             =   4185
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Pressure 2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   19
      Left            =   1755
      TabIndex        =   19
      Tag             =   "P_I2"
      ToolTipText     =   "Input signal from a pressure sensor"
      Top             =   4185
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0C0FF&
      Caption         =   "Pressure 1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   18
      Left            =   180
      TabIndex        =   18
      Tag             =   "P_I1"
      ToolTipText     =   "Input signal from a pressure sensor"
      Top             =   4185
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Velocity Z3"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   17
      Left            =   3330
      TabIndex        =   17
      Tag             =   "G_Z3"
      ToolTipText     =   "Input signal from a velocity sensor (geophone)"
      Top             =   3780
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Velocity Y3"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   16
      Left            =   3330
      TabIndex        =   16
      Tag             =   "G_Y3"
      ToolTipText     =   "Input signal from a velocity sensor (geophone)"
      Top             =   3375
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFFF&
      Caption         =   "X axis Vel"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   38
      Left            =   180
      TabIndex        =   27
      Tag             =   "GA_X"
      ToolTipText     =   "Input signal from a velocity axis (combined geophones value)"
      Top             =   6300
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "tZ axis Pos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   34
      Left            =   3330
      TabIndex        =   24
      Tag             =   "PATZ"
      ToolTipText     =   "Input signal from a position axis (combined proximity value)"
      Top             =   5490
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Y axis Pos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   33
      Left            =   1755
      TabIndex        =   23
      Tag             =   "PA_Y"
      ToolTipText     =   "Input signal from a position axis (combined proximity value)"
      Top             =   5490
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "X axis Pos "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   32
      Left            =   180
      TabIndex        =   28
      Tag             =   "PA_X"
      ToolTipText     =   "Input signal from a position axis (combined proximity value)"
      Top             =   5490
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Velocity X3"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   15
      Left            =   3330
      TabIndex        =   15
      Tag             =   "G_X3"
      ToolTipText     =   "Input signal from a velocity sensor (geophone)"
      Top             =   2970
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Velocity Z2"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   14
      Left            =   1755
      TabIndex        =   14
      Tag             =   "G_Z2"
      ToolTipText     =   "Input signal from a velocity sensor (geophone)"
      Top             =   3780
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Velocity Y2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   13
      Left            =   1755
      TabIndex        =   13
      Tag             =   "G_Y2"
      ToolTipText     =   "Input signal from a velocity sensor (geophone)"
      Top             =   3375
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Velocity X2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   12
      Left            =   1755
      TabIndex        =   12
      Tag             =   "G_X2"
      ToolTipText     =   "Input signal from a velocity sensor (geophone)"
      Top             =   2970
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFC0&
      Caption         =   "Velocity Z1"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   11
      Left            =   180
      TabIndex        =   11
      Tag             =   "G_Z1"
      ToolTipText     =   "Input signal from a velocity sensor (geophone)"
      Top             =   3780
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Velocity Y1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   10
      Left            =   180
      TabIndex        =   10
      Tag             =   "G_Y1"
      ToolTipText     =   "Input signal from a velocity sensor (geophone)"
      Top             =   3375
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Velocity X1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   9
      Left            =   180
      TabIndex        =   9
      Tag             =   "G_X1"
      ToolTipText     =   "Input signal from a velocity sensor (geophone)"
      Top             =   2970
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Position Z3"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   8
      Left            =   3330
      TabIndex        =   8
      Tag             =   "PRZ3"
      ToolTipText     =   "Input signal from a position (proximity) sensor"
      Top             =   2520
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Position Y3"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   7
      Left            =   3330
      TabIndex        =   7
      Tag             =   "PRY3"
      ToolTipText     =   "Input signal from a position (proximity) sensor"
      Top             =   2115
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Position X3"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   6
      Left            =   3330
      TabIndex        =   6
      Tag             =   "PRX3"
      ToolTipText     =   "Input signal from a position (proximity) sensor"
      Top             =   1710
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Position Z2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   5
      Left            =   1755
      TabIndex        =   5
      Tag             =   "PRZ2"
      ToolTipText     =   "Input signal from a position (proximity) sensor"
      Top             =   2520
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Position X2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   3
      Left            =   1755
      TabIndex        =   4
      Tag             =   "PRX2"
      ToolTipText     =   "Input signal from a position (proximity) sensor"
      Top             =   1710
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Position Z1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   2
      Left            =   180
      TabIndex        =   3
      Tag             =   "PRZ1"
      ToolTipText     =   "Input signal from a position (proximity) sensor"
      Top             =   2520
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Position Y2"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   4
      Left            =   1755
      TabIndex        =   2
      Tag             =   "PRY2"
      ToolTipText     =   "Input signal from a position (proximity) sensor"
      Top             =   2115
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Position Y1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   1
      Left            =   180
      TabIndex        =   1
      Tag             =   "PRY1"
      ToolTipText     =   "Input signal from a position (proximity) sensor"
      Top             =   2115
      Width           =   1450
   End
   Begin VB.OptionButton optSensorInput 
      BackColor       =   &H00FFFFC0&
      Caption         =   "Position X1"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Index           =   0
      Left            =   180
      TabIndex        =   0
      Tag             =   "PRX1"
      ToolTipText     =   "Input signal from a position (proximity) sensor"
      Top             =   1710
      Width           =   1450
   End
   Begin VB.Label lblSensors 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Caption         =   "I  N  D  I  V  I  D  U  A  L        S E  N  S  O  R  S"
      ForeColor       =   &H80000008&
      Height          =   3615
      Left            =   45
      TabIndex        =   26
      ToolTipText     =   "Double-click updates input and closes window"
      Top             =   1395
      Width           =   4875
   End
   Begin VB.Label lblAxes 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Caption         =   "S E  N  S  I  N  G      A  X  E  S"
      ForeColor       =   &H80000008&
      Height          =   1995
      Left            =   45
      TabIndex        =   25
      ToolTipText     =   "Double-click updates input and closes window"
      Top             =   5175
      Width           =   4875
   End
End
Attribute VB_Name = "frmSensorInput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Dim InputChosen As Long

Private Sub Form_Load()
    LTFtestInputName = optSensorInput(InputChosen).Tag
    Me.Caption = "Choose Test Input. Now = " & optSensorInput(InputChosen).Caption
End Sub

Private Sub Form_click()
    LTFtestInputName = optSensorInput(InputChosen).Tag
    Me.Caption = "Choose Test Input. Now = " & optSensorInput(InputChosen).Caption
End Sub

Private Sub Form_LostFocus()
    LTFtestInputName = optSensorInput(InputChosen).Tag
    Me.Caption = "Choose Test Input. Now = " & optSensorInput(InputChosen).Caption
    LTFtestInputName = optSensorInput(InputChosen).Tag
    Analyzer.CmdChooseInputSignal.Caption = "Choose Input" & vbCrLf & "Now = " & optSensorInput(InputChosen).Caption
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Call Leaving_Form
End Sub

Private Sub optSensorInput_Click(Index As Integer)
    InputChosen = Index
    Me.Caption = "Choose Test Input. Now = " & optSensorInput(Index).Caption
End Sub

Private Sub optSensorInput_DblClick(Index As Integer)
    InputChosen = Index
    Call Leaving_Form
End Sub

Sub Leaving_Form()
    LTFtestInputName = optSensorInput(InputChosen).Tag
    Me.Caption = "Choose Test Input. Now = " & optSensorInput(InputChosen).Caption
    If (InputChosen >= 32) Then DiagnosticAxis = InputChosen - 32 ' 32 is the index of "X axis Pos" choice
    Analyzer.CmdChooseInputSignal.Caption = "Input = " & optSensorInput(InputChosen).Caption
    Me.Hide
End Sub

Private Sub optSystemType_Click(Index As Integer)
    If Index = 0 Then 'X1-Y2-X3
      If chkHprox.Value = Checked Then 'Horizontal Proximity Present
        optSensorInput(0).Enabled = True 'X1 prox
        optSensorInput(1).Enabled = False 'Y1 prox
        optSensorInput(3).Enabled = False 'X2 prox
        optSensorInput(4).Enabled = True 'Y2 prox
        optSensorInput(6).Enabled = True 'X3 prox
        optSensorInput(7).Enabled = False 'Y3 prox
      Else ' No horiz prox
        optSensorInput(0).Enabled = False 'X1 prox
        optSensorInput(1).Enabled = False 'Y1 prox
        optSensorInput(3).Enabled = False 'X2 prox
        optSensorInput(4).Enabled = False 'Y2 prox
        optSensorInput(6).Enabled = False 'X3 prox
        optSensorInput(7).Enabled = False 'Y3 prox
      End If
      If chkHgeophones.Value = Checked Then 'Horizontal Geophones Present
        optSensorInput(9).Enabled = True 'X1 geo
        optSensorInput(10).Enabled = False 'Y1 geo
        optSensorInput(12).Enabled = False 'X2 geo
        optSensorInput(13).Enabled = True 'Y2 geo
        optSensorInput(15).Enabled = True 'X3 geo
        optSensorInput(16).Enabled = False 'Y3 geo
      Else ' no horiz geo
        optSensorInput(9).Enabled = False 'X1 geo
        optSensorInput(10).Enabled = False 'Y1 geo
        optSensorInput(12).Enabled = False 'X2 geo
        optSensorInput(13).Enabled = False 'Y2 geo
        optSensorInput(15).Enabled = False 'X3 geo
        optSensorInput(16).Enabled = False 'Y3 geo
      End If
   End If

   If Index = 1 Then 'Y1-X2-Y3
      If chkHprox.Value = Checked Then 'Horizontal Proximity Present
        optSensorInput(0).Enabled = False 'X1 prox
        optSensorInput(1).Enabled = True 'Y1 prox
        optSensorInput(3).Enabled = True 'X2 prox
        optSensorInput(4).Enabled = False 'Y2 prox
        optSensorInput(6).Enabled = False 'X3 prox
        optSensorInput(7).Enabled = True 'Y3 prox
      Else
        optSensorInput(0).Enabled = False 'X1 prox
        optSensorInput(1).Enabled = False 'Y1 prox
        optSensorInput(3).Enabled = False 'X2 prox
        optSensorInput(4).Enabled = False 'Y2 prox
        optSensorInput(6).Enabled = False 'X3 prox
        optSensorInput(7).Enabled = False 'Y3 prox
      End If
      If chkHgeophones.Value = Checked Then 'Horizontal Geophones Present
        optSensorInput(9).Enabled = False 'X1 geo
        optSensorInput(10).Enabled = True 'Y1 geo
        optSensorInput(12).Enabled = True 'X2 geo
        optSensorInput(13).Enabled = False 'Y2 geo
        optSensorInput(15).Enabled = False 'X3 geo
        optSensorInput(16).Enabled = True 'Y3 geo
      Else ' no horiz geo
        optSensorInput(9).Enabled = False 'X1 geo
        optSensorInput(10).Enabled = False 'Y1 geo
        optSensorInput(12).Enabled = False 'X2 geo
        optSensorInput(13).Enabled = False 'Y2 geo
        optSensorInput(15).Enabled = False 'X3 geo
        optSensorInput(16).Enabled = False 'Y3 geo
      End If
   End If

   If Index = 2 Then 'Non standard
      If chkHprox.Value = Checked Then 'Horizontal Proximity Present
        optSensorInput(0).Enabled = True 'X1 prox
        optSensorInput(1).Enabled = True 'Y1 prox
        optSensorInput(3).Enabled = True 'X2 prox
        optSensorInput(4).Enabled = True 'Y2 prox
        optSensorInput(6).Enabled = True 'X3 prox
        optSensorInput(7).Enabled = True 'Y3 prox
      Else ' no horiz present
        optSensorInput(0).Enabled = False 'X1 prox
        optSensorInput(1).Enabled = False 'Y1 prox
        optSensorInput(3).Enabled = False 'X2 prox
        optSensorInput(4).Enabled = False 'Y2 prox
        optSensorInput(6).Enabled = False 'X3 prox
        optSensorInput(7).Enabled = False 'Y3 prox
      End If
      If chkHgeophones.Value = Checked Then 'Horizontal Geophones Present
        optSensorInput(9).Enabled = True 'X1 geo
        optSensorInput(10).Enabled = True 'Y1 geo
        optSensorInput(12).Enabled = True 'X2 geo
        optSensorInput(13).Enabled = True 'Y2 geo
        optSensorInput(15).Enabled = True 'X3 geo
        optSensorInput(16).Enabled = True 'Y3 geo
      Else
        optSensorInput(9).Enabled = False 'X1 geo
        optSensorInput(10).Enabled = False 'Y1 geo
        optSensorInput(12).Enabled = False 'X2 geo
        optSensorInput(13).Enabled = False 'Y2 geo
        optSensorInput(15).Enabled = False 'X3 geo
        optSensorInput(16).Enabled = False 'Y3 geo
      End If
    End If

    If chkZgeophones.Value = Checked Then 'Vertical Geophones Present
        optSensorInput(11).Enabled = True 'Z1
        optSensorInput(14).Enabled = True 'Z2
        optSensorInput(17).Enabled = True 'Z3
        optSensorInput(41).Enabled = True 'velocity tX
        optSensorInput(42).Enabled = True 'velocity tY
        optSensorInput(43).Enabled = True 'velocity Z
    Else  'NO Vertical Geophones
        optSensorInput(11).Enabled = False 'Z1
        optSensorInput(14).Enabled = False 'Z2
        optSensorInput(17).Enabled = False 'Z3
        optSensorInput(41).Enabled = False 'velocity tX
        optSensorInput(42).Enabled = False 'velocity tY
        optSensorInput(43).Enabled = False 'velocity Z
    End If
End Sub

Private Sub chkZgeophones_Click()
    If chkZgeophones.Value = Checked Then 'Vertical Geophones Present
        optSensorInput(11).Enabled = True 'Z1
        optSensorInput(14).Enabled = True 'Z2
        optSensorInput(17).Enabled = True 'Z3
        optSensorInput(41).Enabled = True 'velocity tX
        optSensorInput(42).Enabled = True 'velocity tY
        optSensorInput(43).Enabled = True 'velocity Z
    Else  'NO Vertical Geophones
        optSensorInput(11).Enabled = False 'Z1
        optSensorInput(14).Enabled = False 'Z2
        optSensorInput(17).Enabled = False 'Z3
        optSensorInput(41).Enabled = False 'velocity tX
        optSensorInput(42).Enabled = False 'velocity tY
        optSensorInput(43).Enabled = False 'velocity Z
    End If
End Sub

Private Sub chkHgeophones_Click()
    If chkHgeophones.Value = Checked Then 'Horizontal Geophones Present
        optSensorInput(9).Enabled = True 'X1
        optSensorInput(10).Enabled = True 'Y1
        optSensorInput(12).Enabled = True 'X2
        optSensorInput(13).Enabled = True 'Y2
        optSensorInput(15).Enabled = True 'X3
        optSensorInput(16).Enabled = True 'Y3
        optSensorInput(38).Enabled = True 'velocity X
        optSensorInput(39).Enabled = True 'velocity Y
        optSensorInput(40).Enabled = True 'velocity tZ
    Else  'NO horix geophones
        optSensorInput(9).Enabled = False 'X1
        optSensorInput(10).Enabled = False 'Y1
        optSensorInput(12).Enabled = False 'X2
        optSensorInput(13).Enabled = False 'Y2
        optSensorInput(15).Enabled = False 'X3
        optSensorInput(16).Enabled = False 'Y3
        optSensorInput(38).Enabled = False 'velocity X
        optSensorInput(39).Enabled = False 'velocity Y
        optSensorInput(40).Enabled = False 'velocity tZ
    End If
End Sub
Private Sub chkHprox_Click()
    If chkHprox.Value = Checked Then 'Horizontal Proximity Present
        optSensorInput(0).Enabled = True 'X1
        optSensorInput(1).Enabled = True 'Y1
        optSensorInput(3).Enabled = True 'X2
        optSensorInput(4).Enabled = True 'Y2
        optSensorInput(6).Enabled = True 'X3
        optSensorInput(7).Enabled = True 'Y3
        optSensorInput(32).Enabled = True 'position X
        optSensorInput(33).Enabled = True 'position Y
        optSensorInput(34).Enabled = True 'position tZ
    Else  'NO horix geophones
        optSensorInput(0).Enabled = False 'X1
        optSensorInput(1).Enabled = False 'Y1
        optSensorInput(3).Enabled = False 'X2
        optSensorInput(4).Enabled = False 'Y2
        optSensorInput(6).Enabled = False 'X3
        optSensorInput(7).Enabled = False 'Y3
        optSensorInput(32).Enabled = False 'position X
        optSensorInput(33).Enabled = False 'position Y
        optSensorInput(34).Enabled = False 'position tZ
    End If
End Sub

