VERSION 5.00
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H8000000C&
   Caption         =   "MDIForm1"
   ClientHeight    =   3015
   ClientLeft      =   225
   ClientTop       =   1170
   ClientWidth     =   4560
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   3  'Windows Default
   Begin VB.Menu Service 
      Caption         =   "SERVICE"
      Begin VB.Menu AC 
         Caption         =   "A/C"
      End
      Begin VB.Menu NonAC 
         Caption         =   "Non A/c"
      End
   End
   Begin VB.Menu Booking 
      Caption         =   "BOOKING"
      Begin VB.Menu TeckBook 
         Caption         =   "AC Booking"
      End
      Begin VB.Menu TickCancel 
         Caption         =   "NonAc Booking"
      End
   End
   Begin VB.Menu Ticcancel 
      Caption         =   "Ticket Cancel"
      Begin VB.Menu ACCancel 
         Caption         =   "AC "
      End
      Begin VB.Menu NonACCancel 
         Caption         =   "Non AC"
      End
   End
   Begin VB.Menu Report 
      Caption         =   "REPORT"
      Begin VB.Menu Passenger 
         Caption         =   "AC Passenger List"
      End
      Begin VB.Menu Seat 
         Caption         =   "NonAC Passenger List"
      End
   End
   Begin VB.Menu Exit 
      Caption         =   "EXIT"
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Ac_Click()
MDIForm1.Hide
Form3.Show
End Sub

Private Sub ACCancel_Click()
MDIForm1.Hide
Form10.Show
End Sub

Private Sub Exit_Click()
End
End Sub
Private Sub Nonac_Click()
MDIForm1.Hide
Form4.Show
End Sub

Private Sub NonACCancel_Click()
MDIForm1.Hide
Form11.Show
End Sub

Private Sub Passenger_Click()
MDIForm1.Hide
Form7.Show
End Sub

Private Sub Seat_Click()
MDIForm1.Hide
Form8.Show
End Sub

Private Sub TeckBook_Click()
MDIForm1.Hide
Form5.Show
End Sub

Private Sub TickCancel_Click()
MDIForm1.Hide
Form2.Show
End Sub
