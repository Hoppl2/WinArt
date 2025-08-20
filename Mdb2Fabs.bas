Attribute VB_Name = "modMain"
'1.0.1  AE  IsNull-Prüfung eingebaut bei Bestelldatum, Lieferdatum

Option Explicit

Public MerkzettelDB As Database
Public MerkzettelRec As Recordset
Public MerkzettelParaRec As Recordset

Public besorgt As clsBesorgt
'Public Merkzettel As clsMerkzettel

Private Const DefErrModul = "MDB2FABS.BAS"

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
Dim i%, j%, ErrNumber%
Dim xrec!, xrec1!
Dim TaxeDbName$, match$, ch$

'ChDrive "C"
If (Dir$("fistam.dat") = "") Then ChDir "\user"

user$ = Environ$("USER")
UserSection$ = "Computer" + Format(Val(user$))

Call HoleIniWerte
Call HoleFirmenStamm
'Call InitMisc
   
Call DecodPfade
    
FabsErrf% = clsfabs.Cmnd("Y\2", FabsRecno&) 'früher 3
For i% = 20 To 0 Step -1
    IndexBelegt%(i%) = False
Next i%


On Error Resume Next
Kill "stammlos.dat"
On Error GoTo DefErr

Set besorgt = New clsBesorgt

besorgt.OpenDatei
If (besorgt.DateiLen = 0) Then
    besorgt.erstmax = 0
    besorgt.erstdruck = " "
    besorgt.erstversion = 2
    besorgt.erstrest = String(besorgt.DateiLen, 0)
    besorgt.PutRecord (1)
End If

INI_DATEI = CurDir + "\winop.ini"


On Error Resume Next
Err.Clear
Set MerkzettelDB = OpenDatabase("Merkzett.mdb", False, False)
ErrNumber% = Err.Number
On Error GoTo DefErr
If (ErrNumber% = 0) Then
    Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
    MerkzettelRec.Index = "Pzn"
    
    If (MerkzettelRec.RecordCount > 0) Then
        MerkzettelRec.MoveFirst
        i% = 0
        Do
            If (MerkzettelRec.EOF) Then
                Exit Do
            End If
            
            besorgt.pzn = MerkzettelRec!pzn
            besorgt.flag = " "
            besorgt.text = MerkzettelRec!txt
            besorgt.f1 = " "
            
            If (IsNull(MerkzettelRec!BestellDatum)) Then
                besorgt.dat = 0
            ElseIf (Year(MerkzettelRec!BestellDatum) = 1980) Then
                besorgt.dat = 0
            Else
                besorgt.dat = iDate(Format(MerkzettelRec!BestellDatum, "DDMMYY"))
            End If
            
            besorgt.Leer = String$(4, 0)
            besorgt.f2 = " "
            
            If (IsNull(MerkzettelRec!LieferDatum)) Then
                besorgt.dt = 0
            ElseIf (Year(MerkzettelRec!LieferDatum) = 1980) Then
                besorgt.dt = 0
            Else
                besorgt.dt = iDate(Format(MerkzettelRec!LieferDatum, "DDMMYY"))
            End If
           
            besorgt.Leer1 = String$(4, 0)
            besorgt.lief = MerkzettelRec!lief
            besorgt.lm = MerkzettelRec!lm
            besorgt.rest = Chr$(13) + Chr$(10)
    
            match$ = Left$(besorgt.text, 6) + besorgt.pzn + MKDate(besorgt.dat)
            
            'CHR$(0) und \ ersetzen durch Space
            For j% = 1 To Len(match$)
                ch$ = Mid$(match$, j%, 1)
                If (ch$ = Chr$(0)) Or (ch$ = "\") Then Mid$(match$, j%, 1) = " "
            Next j%
            
            FabsErrf% = besorgt.IndexInsert(0, besorgt.pzn, FabsRecno&)
            xrec! = FabsRecno&
        
            FabsErrf% = besorgt.IndexInsert(1, match$, FabsRecno&)
            xrec1! = FabsRecno&
        
            If (xrec! <> xrec1!) Then
                Call MsgBox("Unterschiedliche Records im Merkzettel!", vbOKOnly Or vbCritical, "FABSP")
            End If
        
            i% = i% + 1
            besorgt.PutRecord (i% + 1)
            
            MerkzettelRec.MoveNext
        Loop

        besorgt.SatzLock (1)
        besorgt.GetRecord (1)
        besorgt.erstmax = i%
        besorgt.PutRecord (1)
        besorgt.SatzUnLock (1)
    End If
    
    MerkzettelDB.Close
End If


'frmAction.Show 1

Call ProgrammEnde

Call DefErrPop
End Sub

Sub ProgrammEnde()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ProgrammEnde")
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

'TaxeDB.Close

besorgt.CloseDatei

Set besorgt = Nothing
    
FabsErrf% = clsfabs.Cmnd("K\20", FabsRecno&)
End

Call DefErrPop
End Sub

