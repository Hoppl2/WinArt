Attribute VB_Name = "modKundenDbRepair"
Option Explicit

Public KundenDB As Database
Public KundenRec As Recordset

Public user$
Public UserSection$

Private Const DefErrModul = "KUNDENDBREPAIR.BAS"

Sub Main()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Main")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, ErrNumber%, iUpdate%

If (Dir$("fistam.dat") = "") Then ChDir "\user"

user$ = Environ$("USER")
UserSection$ = "Computer" + Format(Val(user$))

On Error Resume Next
Set KundenDB = OpenDatabase("kunden.mdb", False, False)
ErrNumber% = Err.Number
On Error GoTo DefErr
If (ErrNumber% > 0) Then
    Call MsgBox("Kein Zugriff auf kunden.mdb", vbCritical)
    End
End If

Set KundenRec = KundenDB.OpenRecordset("Kunden", dbOpenTable)
KundenRec.Index = "KundenNr"

If (KundenRec.RecordCount > 0) Then
    KundenRec.MoveFirst
    Do
        If (KundenRec.EOF) Then
            Exit Do
        End If
        
        iUpdate% = 0
        If (IsNull(KundenRec!KontoInhaber)) Then
            If (iUpdate% = 0) Then
                iUpdate% = True
                KundenRec.Edit
            End If
            KundenRec!KontoInhaber = ""
        End If
        If (IsNull(KundenRec!PayBackNr)) Then
            If (iUpdate% = 0) Then
                iUpdate% = True
                KundenRec.Edit
            End If
            KundenRec!PayBackNr = ""
        End If
        If (IsNull(KundenRec!HappyDigitsNr)) Then
            If (iUpdate% = 0) Then
                iUpdate% = True
                KundenRec.Edit
            End If
            KundenRec!HappyDigitsNr = ""
        End If
        
        If (iUpdate%) Then
            KundenRec.Update
        End If
        
        KundenRec.MoveNext
    Loop
End If

KundenDB.Close

Call MsgBox("Vorgang abgeschlossen!")
End

Call DefErrPop
End Sub
