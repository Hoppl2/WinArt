Attribute VB_Name = "modMain"
Option Explicit

Public TaxeDB As Database
Public TaxeRec As Recordset
Public TaxeOk%

Public User$
Public TaxeLw$, CdLw$, LwK$

Dim RabattPZN&(11)
Dim ZuzFreiPZN&(357)

Private Const DefErrModul = "ZUZFREI.BAS"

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
Dim i%, ErrNumber%
Dim TaxeDbName$, SQLStr$

If (Dir$("fistam.dat") = "") Then ChDir "\user"

User$ = Environ$("USER")

Call DecodPfade
    
TaxeOk% = False
TaxeDbName$ = TaxeLw$ + ":\taxe\taxe.mdb"

On Error Resume Next
Set TaxeDB = OpenDatabase(TaxeDbName$, False, False)
ErrNumber% = Err.Number
On Error GoTo DefErr
If ((ErrNumber% = 3024) Or (ErrNumber% = 3044)) Then
    Call MsgBox("Die Windows-Taxe existiert auf Laufwerk " + TaxeLw$ + ": nicht !", vbCritical)
    End
End If
TaxeOk% = True

Call InitMisc

For i% = 0 To UBound(RabattPZN&)
    SQLStr$ = "SELECT * FROM Taxe WHERE Pzn =" + Str$(RabattPZN&(i%))
    Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    If (TaxeRec.RecordCount > 0) Then
        TaxeRec.Edit
        TaxeRec!ApoRabattKz = 0
        TaxeRec.Update
    End If
Next i%

For i% = 0 To UBound(ZuzFreiPZN&)
    SQLStr$ = "SELECT * FROM Taxe WHERE Pzn =" + Str$(ZuzFreiPZN&(i%))
    Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    If (TaxeRec.RecordCount > 0) Then
        TaxeRec.Edit
        TaxeRec!ZuzFrei = 1
        TaxeRec!ZzfreiFbKz = 1
        TaxeRec.Update
    End If
Next i%

TaxeDB.Close

Call MsgBox("Lauer-Datenkorrekturen eingearbeitet!")

Call DefErrPop
End Sub

Sub InitMisc()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitMisc")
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

ZuzFreiPZN&(0) = 8527
ZuzFreiPZN&(1) = 8533
ZuzFreiPZN&(2) = 17153
ZuzFreiPZN&(3) = 17176
ZuzFreiPZN&(4) = 17182
ZuzFreiPZN&(5) = 71796
ZuzFreiPZN&(6) = 71804
ZuzFreiPZN&(7) = 71810
ZuzFreiPZN&(8) = 88466
ZuzFreiPZN&(9) = 88472
ZuzFreiPZN&(10) = 88489
ZuzFreiPZN&(11) = 189641
ZuzFreiPZN&(12) = 189658
ZuzFreiPZN&(13) = 189664
ZuzFreiPZN&(14) = 189670
ZuzFreiPZN&(15) = 189687
ZuzFreiPZN&(16) = 189693
ZuzFreiPZN&(17) = 189701
ZuzFreiPZN&(18) = 189718
ZuzFreiPZN&(19) = 189724
ZuzFreiPZN&(20) = 197333
ZuzFreiPZN&(21) = 197356
ZuzFreiPZN&(22) = 197362
ZuzFreiPZN&(23) = 197379
ZuzFreiPZN&(24) = 197385
ZuzFreiPZN&(25) = 197391
ZuzFreiPZN&(26) = 197422
ZuzFreiPZN&(27) = 197439
ZuzFreiPZN&(28) = 197451
ZuzFreiPZN&(29) = 197468
ZuzFreiPZN&(30) = 239304
ZuzFreiPZN&(31) = 256892
ZuzFreiPZN&(32) = 361034
ZuzFreiPZN&(33) = 361040
ZuzFreiPZN&(34) = 378023
ZuzFreiPZN&(35) = 536143
ZuzFreiPZN&(36) = 536172
ZuzFreiPZN&(37) = 536189
ZuzFreiPZN&(38) = 536195
ZuzFreiPZN&(39) = 536203
ZuzFreiPZN&(40) = 536226
ZuzFreiPZN&(41) = 536255
ZuzFreiPZN&(42) = 536261
ZuzFreiPZN&(43) = 536278
ZuzFreiPZN&(44) = 536290
ZuzFreiPZN&(45) = 536309
ZuzFreiPZN&(46) = 651430
ZuzFreiPZN&(47) = 651447
ZuzFreiPZN&(48) = 651453
ZuzFreiPZN&(49) = 651476
ZuzFreiPZN&(50) = 651482
ZuzFreiPZN&(51) = 651513
ZuzFreiPZN&(52) = 659236
ZuzFreiPZN&(53) = 745852
ZuzFreiPZN&(54) = 745869
ZuzFreiPZN&(55) = 873426
ZuzFreiPZN&(56) = 881348
ZuzFreiPZN&(57) = 881934
ZuzFreiPZN&(58) = 881963
ZuzFreiPZN&(59) = 882916
ZuzFreiPZN&(60) = 882922
ZuzFreiPZN&(61) = 882939
ZuzFreiPZN&(62) = 882945
ZuzFreiPZN&(63) = 882951
ZuzFreiPZN&(64) = 884418
ZuzFreiPZN&(65) = 910239
ZuzFreiPZN&(66) = 910245
ZuzFreiPZN&(67) = 910251
ZuzFreiPZN&(68) = 910280
ZuzFreiPZN&(69) = 910297
ZuzFreiPZN&(70) = 993604
ZuzFreiPZN&(71) = 993610
ZuzFreiPZN&(72) = 1007636
ZuzFreiPZN&(73) = 1098314
ZuzFreiPZN&(74) = 1098320
ZuzFreiPZN&(75) = 1250207
ZuzFreiPZN&(76) = 1250236
ZuzFreiPZN&(77) = 1299828
ZuzFreiPZN&(78) = 1299834
ZuzFreiPZN&(79) = 1299840
ZuzFreiPZN&(80) = 1299857
ZuzFreiPZN&(81) = 1299863
ZuzFreiPZN&(82) = 1299886
ZuzFreiPZN&(83) = 1363041
ZuzFreiPZN&(84) = 1363058
ZuzFreiPZN&(85) = 1363070
ZuzFreiPZN&(86) = 1363101
ZuzFreiPZN&(87) = 1363147
ZuzFreiPZN&(88) = 1363153
ZuzFreiPZN&(89) = 1384356
ZuzFreiPZN&(90) = 1384362
ZuzFreiPZN&(91) = 1384379
ZuzFreiPZN&(92) = 1407927
ZuzFreiPZN&(93) = 1407933
ZuzFreiPZN&(94) = 1407956
ZuzFreiPZN&(95) = 1408051
ZuzFreiPZN&(96) = 1408068
ZuzFreiPZN&(97) = 1408074
ZuzFreiPZN&(98) = 1502011
ZuzFreiPZN&(99) = 1529139
ZuzFreiPZN&(100) = 1558661
ZuzFreiPZN&(101) = 1558678
ZuzFreiPZN&(102) = 1558684
ZuzFreiPZN&(103) = 1574016
ZuzFreiPZN&(104) = 1574022
ZuzFreiPZN&(105) = 1595774
ZuzFreiPZN&(106) = 1603918
ZuzFreiPZN&(107) = 1604326
ZuzFreiPZN&(108) = 1604591
ZuzFreiPZN&(109) = 1604616
ZuzFreiPZN&(110) = 1604622
ZuzFreiPZN&(111) = 1607678
ZuzFreiPZN&(112) = 1607684
ZuzFreiPZN&(113) = 1607690
ZuzFreiPZN&(114) = 1641563
ZuzFreiPZN&(115) = 1641586
ZuzFreiPZN&(116) = 1654057
ZuzFreiPZN&(117) = 1654063
ZuzFreiPZN&(118) = 1654086
ZuzFreiPZN&(119) = 1829829
ZuzFreiPZN&(120) = 1890616
ZuzFreiPZN&(121) = 2156700
ZuzFreiPZN&(122) = 2156717
ZuzFreiPZN&(123) = 2156723
ZuzFreiPZN&(124) = 2218536
ZuzFreiPZN&(125) = 2218542
ZuzFreiPZN&(126) = 2246900
ZuzFreiPZN&(127) = 2246917
ZuzFreiPZN&(128) = 2254124
ZuzFreiPZN&(129) = 2254130
ZuzFreiPZN&(130) = 2254176
ZuzFreiPZN&(131) = 2254199
ZuzFreiPZN&(132) = 2254207
ZuzFreiPZN&(133) = 2254213
ZuzFreiPZN&(134) = 2254236
ZuzFreiPZN&(135) = 2254259
ZuzFreiPZN&(136) = 2254265
ZuzFreiPZN&(137) = 2254271
ZuzFreiPZN&(138) = 2254288
ZuzFreiPZN&(139) = 2254294
ZuzFreiPZN&(140) = 2401795
ZuzFreiPZN&(141) = 2401803
ZuzFreiPZN&(142) = 2418407
ZuzFreiPZN&(143) = 2418471
ZuzFreiPZN&(144) = 2418488
ZuzFreiPZN&(145) = 2418494
ZuzFreiPZN&(146) = 2418519
ZuzFreiPZN&(147) = 2418525
ZuzFreiPZN&(148) = 2421964
ZuzFreiPZN&(149) = 2421970
ZuzFreiPZN&(150) = 2421987
ZuzFreiPZN&(151) = 2426571
ZuzFreiPZN&(152) = 2426588
ZuzFreiPZN&(153) = 2426594
ZuzFreiPZN&(154) = 2426602
ZuzFreiPZN&(155) = 2426619
ZuzFreiPZN&(156) = 2426625
ZuzFreiPZN&(157) = 2462064
ZuzFreiPZN&(158) = 2462070
ZuzFreiPZN&(159) = 2462093
ZuzFreiPZN&(160) = 2462101
ZuzFreiPZN&(161) = 2462118
ZuzFreiPZN&(162) = 2651428
ZuzFreiPZN&(163) = 2651434
ZuzFreiPZN&(164) = 2728734
ZuzFreiPZN&(165) = 2728740
ZuzFreiPZN&(166) = 2728757
ZuzFreiPZN&(167) = 2728763
ZuzFreiPZN&(168) = 2743202
ZuzFreiPZN&(169) = 2743219
ZuzFreiPZN&(170) = 2751638
ZuzFreiPZN&(171) = 2751644
ZuzFreiPZN&(172) = 2752448
ZuzFreiPZN&(173) = 2752454
ZuzFreiPZN&(174) = 2943869
ZuzFreiPZN&(175) = 2943898
ZuzFreiPZN&(176) = 3087668
ZuzFreiPZN&(177) = 3087734
ZuzFreiPZN&(178) = 3087786
ZuzFreiPZN&(179) = 3117530
ZuzFreiPZN&(180) = 3117547
ZuzFreiPZN&(181) = 3117576
ZuzFreiPZN&(182) = 3117582
ZuzFreiPZN&(183) = 3117607
ZuzFreiPZN&(184) = 3125268
ZuzFreiPZN&(185) = 3125274
ZuzFreiPZN&(186) = 3125280
ZuzFreiPZN&(187) = 3125297
ZuzFreiPZN&(188) = 3125305
ZuzFreiPZN&(189) = 3125328
ZuzFreiPZN&(190) = 3125334
ZuzFreiPZN&(191) = 3125340
ZuzFreiPZN&(192) = 3125357
ZuzFreiPZN&(193) = 3125363
ZuzFreiPZN&(194) = 3133902
ZuzFreiPZN&(195) = 3133919
ZuzFreiPZN&(196) = 3133931
ZuzFreiPZN&(197) = 3133948
ZuzFreiPZN&(198) = 3235100
ZuzFreiPZN&(199) = 3249504
ZuzFreiPZN&(200) = 3363909
ZuzFreiPZN&(201) = 3363915
ZuzFreiPZN&(202) = 3366859
ZuzFreiPZN&(203) = 3366865
ZuzFreiPZN&(204) = 3366871
ZuzFreiPZN&(205) = 3366888
ZuzFreiPZN&(206) = 3366894
ZuzFreiPZN&(207) = 3366919
ZuzFreiPZN&(208) = 3446311
ZuzFreiPZN&(209) = 3446328
ZuzFreiPZN&(210) = 3446570
ZuzFreiPZN&(211) = 3496970
ZuzFreiPZN&(212) = 3496987
ZuzFreiPZN&(213) = 3497254
ZuzFreiPZN&(214) = 3497478
ZuzFreiPZN&(215) = 3531867
ZuzFreiPZN&(216) = 3531873
ZuzFreiPZN&(217) = 3652648
ZuzFreiPZN&(218) = 3652654
ZuzFreiPZN&(219) = 3652660
ZuzFreiPZN&(220) = 3652677
ZuzFreiPZN&(221) = 3652683
ZuzFreiPZN&(222) = 3652708
ZuzFreiPZN&(223) = 3656422
ZuzFreiPZN&(224) = 3656439
ZuzFreiPZN&(225) = 3656480
ZuzFreiPZN&(226) = 3656534
ZuzFreiPZN&(227) = 3656586
ZuzFreiPZN&(228) = 3656617
ZuzFreiPZN&(229) = 3736931
ZuzFreiPZN&(230) = 3736960
ZuzFreiPZN&(231) = 3737132
ZuzFreiPZN&(232) = 3771608
ZuzFreiPZN&(233) = 3771614
ZuzFreiPZN&(234) = 3899886
ZuzFreiPZN&(235) = 3930076
ZuzFreiPZN&(236) = 4011779
ZuzFreiPZN&(237) = 4011785
ZuzFreiPZN&(238) = 4024262
ZuzFreiPZN&(239) = 4024285
ZuzFreiPZN&(240) = 4024316
ZuzFreiPZN&(241) = 4024339
ZuzFreiPZN&(242) = 4024351
ZuzFreiPZN&(243) = 4024397
ZuzFreiPZN&(244) = 4024405
ZuzFreiPZN&(245) = 4162840
ZuzFreiPZN&(246) = 4162857
ZuzFreiPZN&(247) = 4165732
ZuzFreiPZN&(248) = 4165749
ZuzFreiPZN&(249) = 4187946
ZuzFreiPZN&(250) = 4187952
ZuzFreiPZN&(251) = 4187969
ZuzFreiPZN&(252) = 4187981
ZuzFreiPZN&(253) = 4187998
ZuzFreiPZN&(254) = 4188006
ZuzFreiPZN&(255) = 4188012
ZuzFreiPZN&(256) = 4188029
ZuzFreiPZN&(257) = 4188035
ZuzFreiPZN&(258) = 4188041
ZuzFreiPZN&(259) = 4188058
ZuzFreiPZN&(260) = 4207726
ZuzFreiPZN&(261) = 4207732
ZuzFreiPZN&(262) = 4218090
ZuzFreiPZN&(263) = 4218109
ZuzFreiPZN&(264) = 4218144
ZuzFreiPZN&(265) = 4218173
ZuzFreiPZN&(266) = 4231400
ZuzFreiPZN&(267) = 4376819
ZuzFreiPZN&(268) = 4376825
ZuzFreiPZN&(269) = 4376831
ZuzFreiPZN&(270) = 4439721
ZuzFreiPZN&(271) = 4634552
ZuzFreiPZN&(272) = 4634569
ZuzFreiPZN&(273) = 4634575
ZuzFreiPZN&(274) = 4638366
ZuzFreiPZN&(275) = 4652320
ZuzFreiPZN&(276) = 4681020
ZuzFreiPZN&(277) = 4681037
ZuzFreiPZN&(278) = 4681043
ZuzFreiPZN&(279) = 4681066
ZuzFreiPZN&(280) = 4681072
ZuzFreiPZN&(281) = 4681089
ZuzFreiPZN&(282) = 4799804
ZuzFreiPZN&(283) = 4829037
ZuzFreiPZN&(284) = 4829043
ZuzFreiPZN&(285) = 4832424
ZuzFreiPZN&(286) = 4869396
ZuzFreiPZN&(287) = 4869404
ZuzFreiPZN&(288) = 4869410
ZuzFreiPZN&(289) = 4869427
ZuzFreiPZN&(290) = 4869433
ZuzFreiPZN&(291) = 4869456
ZuzFreiPZN&(292) = 4897530
ZuzFreiPZN&(293) = 4897547
ZuzFreiPZN&(294) = 4897553
ZuzFreiPZN&(295) = 4950419
ZuzFreiPZN&(296) = 4959142
ZuzFreiPZN&(297) = 6334363
ZuzFreiPZN&(298) = 6334386
ZuzFreiPZN&(299) = 6334400
ZuzFreiPZN&(300) = 6881438
ZuzFreiPZN&(301) = 6881444
ZuzFreiPZN&(302) = 7255157
ZuzFreiPZN&(303) = 7255163
ZuzFreiPZN&(304) = 7255186
ZuzFreiPZN&(305) = 7255192
ZuzFreiPZN&(306) = 7255200
ZuzFreiPZN&(307) = 7255217
ZuzFreiPZN&(308) = 7255223
ZuzFreiPZN&(309) = 7255246
ZuzFreiPZN&(310) = 7255252
ZuzFreiPZN&(311) = 7276432
ZuzFreiPZN&(312) = 7280089
ZuzFreiPZN&(313) = 7280095
ZuzFreiPZN&(314) = 7280103
ZuzFreiPZN&(315) = 7280126
ZuzFreiPZN&(316) = 7299189
ZuzFreiPZN&(317) = 7299195
ZuzFreiPZN&(318) = 7299203
ZuzFreiPZN&(319) = 7383872
ZuzFreiPZN&(320) = 7383889
ZuzFreiPZN&(321) = 7383961
ZuzFreiPZN&(322) = 7383978
ZuzFreiPZN&(323) = 7383984
ZuzFreiPZN&(324) = 7383990
ZuzFreiPZN&(325) = 7384009
ZuzFreiPZN&(326) = 7384015
ZuzFreiPZN&(327) = 7396001
ZuzFreiPZN&(328) = 7396018
ZuzFreiPZN&(329) = 7396024
ZuzFreiPZN&(330) = 7590281
ZuzFreiPZN&(331) = 7590298
ZuzFreiPZN&(332) = 7590306
ZuzFreiPZN&(333) = 7590312
ZuzFreiPZN&(334) = 7590329
ZuzFreiPZN&(335) = 7590335
ZuzFreiPZN&(336) = 7602908
ZuzFreiPZN&(337) = 7602920
ZuzFreiPZN&(338) = 7689068
ZuzFreiPZN&(339) = 7689074
ZuzFreiPZN&(340) = 8647959
ZuzFreiPZN&(341) = 8647965
ZuzFreiPZN&(342) = 8647971
ZuzFreiPZN&(343) = 8667092
ZuzFreiPZN&(344) = 8667100
ZuzFreiPZN&(345) = 8667117
ZuzFreiPZN&(346) = 8671946
ZuzFreiPZN&(347) = 8671952
ZuzFreiPZN&(348) = 8671969
ZuzFreiPZN&(349) = 8671975
ZuzFreiPZN&(350) = 8671981
ZuzFreiPZN&(351) = 8671998
ZuzFreiPZN&(352) = 8704309
ZuzFreiPZN&(353) = 8704315
ZuzFreiPZN&(354) = 8781043
ZuzFreiPZN&(355) = 8781072
ZuzFreiPZN&(356) = 8896728
ZuzFreiPZN&(357) = 8896734

RabattPZN&(0) = 100842
RabattPZN&(1) = 1300371
RabattPZN&(2) = 1971289
RabattPZN&(3) = 2805073
RabattPZN&(4) = 2805096
RabattPZN&(5) = 3025934
RabattPZN&(6) = 3026000
RabattPZN&(7) = 3892772
RabattPZN&(8) = 3892789
RabattPZN&(9) = 3975185
RabattPZN&(10) = 4674480
RabattPZN&(11) = 4674497

Call DefErrPop
End Sub

Sub DecodPfade()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DecodPfade")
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
Dim PDATEI%, erg%
Dim l&
Dim s$, h$, h2$

TaxeLw$ = "Y"
CdLw$ = "Y"
LwK$ = "K"

s$ = "pdatei.dat"
'PDATEI% = FileOpen%(s$, "R")
'If (PDATEI% = False) Then
If (Dir$(s$) = "") Then
    erg% = MsgBox("Datei " + s$ + " ist nicht vorhanden !", vbCritical)
    End
End If
PDATEI% = FileOpen(s$, "R")

Seek PDATEI%, 895
Get PDATEI%, , TaxeLw$
Seek PDATEI%, 1271
Get PDATEI%, , CdLw$
Seek PDATEI%, 1273
Get PDATEI%, , LwK$
Close PDATEI%

Call DefErrPop
End Sub

Function FileOpen%(fName$, fAttr$, Optional modus$ = "B", Optional SATZLEN% = 100)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FileOpen%")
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
Dim Handle%

On Error Resume Next
FileOpen% = False
Handle% = FreeFile

fAttr$ = UCase(fAttr$)

If (fAttr$ = "R") Then
    If (modus$ = "B") Then
        Open fName$ For Binary Access Read Shared As #Handle%
    Else
        Open fName$ For Random Access Read Shared As #Handle% Len = SATZLEN%
    End If
    If (Err = 0) Then
        If (LOF(Handle%) = 0) Then
            Close #Handle%
            Kill (fName$)
            Err.Raise 53
        Else
            Call iLock(Handle%, 1)
            Call iUnLock(Handle%, 1)
        End If
    End If
ElseIf (fAttr$ = "W") Then
    If (modus$ = "B") Then
        Open fName$ For Binary Access Write As #Handle%
    Else
        Open fName$ For Random Access Write As #Handle% Len = SATZLEN%
    End If
ElseIf (fAttr$ = "RW") Then
    If (modus$ = "B") Then
        Open fName$ For Binary Access Read Write Shared As #Handle%
    Else
        Open fName$ For Random Access Read Write Shared As #Handle% Len = SATZLEN%
    End If
    Call iLock(Handle%, 1)
    Call iUnLock(Handle%, 1)
ElseIf (fAttr$ = "RWL") Then
    If (modus$ = "B") Then
        Open fName$ For Binary Access Read Write Lock Read Write As #Handle%
    Else
        Open fName$ For Random Access Read Write Lock Read Write As #Handle% Len = SATZLEN%
    End If
ElseIf (fAttr$ = "I") Then
    Open fName$ For Input Access Read Shared As #Handle%
ElseIf (fAttr$ = "O") Then
    Open fName$ For Output Access Write Shared As #Handle%
ElseIf (fAttr$ = "A") Then
    Open fName$ For Append Access Write Shared As #Handle%
End If

If (Err = 0) Then
    FileOpen% = Handle%
Else
    Call DefErrAnswer(Err.Source, Err.Number, Err.Description + " (" + fName$ + ")", DefErrModul, 1)
    End
End If

Call DefErrPop
End Function

Sub iLock(file As Integer, SatzNr&)
Dim LockTime As Date
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("iLock")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:

If Err = 70 Or Err = 75 Then
  If LockTime = 0 Then LockTime = DateAdd("s", 20, Now)
  If LockTime > Now Then
    'Sleep (1)
    Resume
  End If
End If

Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

Lock #file, SatzNr&

Call DefErrPop
End Sub

Sub iUnLock(file As Integer, SatzNr&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("iUnLock")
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

Unlock #file, SatzNr&

Call DefErrPop
End Sub


