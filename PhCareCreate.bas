Attribute VB_Name = "modPhCareCreate"
Option Explicit

Public KunBezugDB As Database
Public PhCareRec As Recordset

Sub Main()
Dim Td As TableDef
Dim idx As Index
Dim fld As Field
Dim ixFld As Field


If (Dir$("fistam.dat") = "") Then ChDir "\user"

Set KunBezugDB = OpenDatabase("KunBezug.mdb", False, False)
        
On Error Resume Next
KunBezugDB.TableDefs.Delete "PharmCareMask"
Err.Clear
On Error GoTo 0

'Tabelle PharmCareMask
Set Td = KunBezugDB.CreateTableDef("PharmCareMask")

Set fld = Td.CreateField("Id", dbLong)
fld.Attributes = dbAutoIncrField
Td.Fields.Append fld

Set fld = Td.CreateField("PZN", dbLong)
Td.Fields.Append fld

Set fld = Td.CreateField("LaufNr", dbInteger)
Td.Fields.Append fld

Set fld = Td.CreateField("Bezeichnung", dbText)
fld.Size = 20
fld.AllowZeroLength = True  'False
Td.Fields.Append fld

Set fld = Td.CreateField("Breite", dbInteger)
Td.Fields.Append fld

Set fld = Td.CreateField("Typ", dbByte)
Td.Fields.Append fld

Set fld = Td.CreateField("Default", dbText)
fld.Size = 30
fld.AllowZeroLength = True
Td.Fields.Append fld

' Indizes für PharmCareMask
Set idx = Td.CreateIndex()
idx.Name = "Unique"
idx.Primary = True
idx.Unique = True
Set ixFld = idx.CreateField("Id")
idx.Fields.Append ixFld
Td.Indexes.Append idx

Set idx = Td.CreateIndex()
idx.Name = "PZN"
idx.Primary = False
idx.Unique = False
Set ixFld = idx.CreateField("PZN")
idx.Fields.Append ixFld
Set ixFld = idx.CreateField("LaufNr")
idx.Fields.Append ixFld
Td.Indexes.Append idx

KunBezugDB.TableDefs.Append Td

KunBezugDB.Close

End

End Sub

