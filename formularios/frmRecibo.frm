VERSION 5.00
Begin VB.Form frmRecibo 
   BackColor       =   &H00C8D0D4&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Recibo da venda"
   ClientHeight    =   8100
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8100
   ScaleWidth      =   6000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmRecibo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Recibo da venda, sem valor fiscal (item 4 do projeto).
