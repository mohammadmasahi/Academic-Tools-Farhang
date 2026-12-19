Attribute VB_Name = "NimFaselehFA"
Option Explicit
Private lex As Object, askLex As Object, stems As Object, tails As Object, grades As Object
Private alphabet As String, glyphs As String, joint As String
Private prefix1 As String, prefix2 As String, comp As String, super As String
Private extraCount As Long

Public Sub NimFaseleh_Review()
    ProcessCopy True
End Sub

Public Sub NimFaseleh_Auto()
    ProcessCopy False
End Sub

Private Sub LoadSet(ByVal target As Object, ByVal data As String)
    Dim item As Variant, i As Long, decoded As String
    For Each item In Split(data, " ")
        decoded = ""
        For i = 1 To Len(item)
            decoded = decoded & Mid$(glyphs, InStr(1, alphabet, Mid$(item, i, 1), vbBinaryCompare), 1)
        Next i
        target(decoded) = True
    Next item
End Sub

Private Sub InitLex()
    joint = ChrW(&H200C)
    prefix1 = ChrW(&H645) & ChrW(&H6CC)
    prefix2 = ChrW(&H646) & prefix1
    comp = ChrW(&H62A) & ChrW(&H631)
    super = comp & ChrW(&H6CC) & ChrW(&H646)
    alphabet = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
    glyphs = ""
    glyphs = glyphs & ChrW(1570) & ChrW(1571) & ChrW(1572) & ChrW(1574) & ChrW(1575) & ChrW(1576) & ChrW(1578) & ChrW(1579)
    glyphs = glyphs & ChrW(1580) & ChrW(1581) & ChrW(1582) & ChrW(1583) & ChrW(1584) & ChrW(1585) & ChrW(1586) & ChrW(1587)
    glyphs = glyphs & ChrW(1588) & ChrW(1589) & ChrW(1590) & ChrW(1591) & ChrW(1592) & ChrW(1593) & ChrW(1594) & ChrW(1601)
    glyphs = glyphs & ChrW(1602) & ChrW(1604) & ChrW(1605) & ChrW(1606) & ChrW(1607) & ChrW(1608) & ChrW(1662) & ChrW(1670)
    glyphs = glyphs & ChrW(1688) & ChrW(1705) & ChrW(1711) & ChrW(1740) & ChrW(8204)
    Set lex = CreateObject("Scripting.Dictionary")
    LoadSet lex, "ABvylKHBBlC ACenKImenJ ACenKfBlJ ADBDKeHpJl ADiKBIen ADiKpBi ADiKpBiJ ADiKpeo ADiKqHB ADyvJgKJefJ AHeBKJefJ AJeBKAlg AJeBKleBC AJeBKlpg AJeBKtfyC AJeBKyef AJkKHDfJ AJneKHBBlC AJzCKFeC AelnKFeC AgBKHeDJ AjzDzKpeoJ"
    LoadSet lex, "AkgregKlCJ AlzKpeoJ ApJnKImenJ ApJnKIoJBJ ApJnKJefJ ApJnKpeoJ ApdzCKAjDn ApdzCKqBepJ ApzjKpeoJ AvnxgKqBepJ AwoCKIJnJ AwoCKfnlenJ AxrzKfBlJ AyeDAKpeoJ AyezCKBDJpJ BADBCKIJnJ BADBCKfnlenJ BADBCKpeoJ BAHKEeqJ BAHKoleJJ BCeJJKpeoJ BDnKpBiJ"
    LoadSet lex, "BJACKHAJ BJACKIJnlen BJACKginfJ BJACKgneDe BJACKkqH BJACKnpeBe BJACKrzf BJACKvAn BJAKxerzC BJnDKAjDn BeAKImenJ BeBDKHeAEDoJg BeBDKmnC BeBDKmneg BeBDKpekgen BeBDKzDzC BeCAKxeo BeoHKHenJ BgJiCKIJnJ BnAKexoen BnAKexoenJ BnAKqlIJ"
    LoadSet lex, "BnAezKpeoJ BpkCKfnlenJ BqeBKlCBlC BqgKJef BqgKJefJ BqgKpBiJ BqpgKEmJnJ BqpgKpBi BqpgKpBiJ BueAKABl BunJCKEnleoJ BxDmKBeEmJn BxDmKBeEmJnJ BxDmKEmJn BxDmKEmJnJ BxDmKpBi BxDmKpBiJ ByqCKBIenJ ByqCKHqJ ByqCKfnlen ByqCKfnlenJ ByqCKkDeBJ"
    LoadSet lex, "ByqCKpeoJ BytCKImenJ CAIBKpeoJ CAKAjDn CAKAngfC CAKAvBJ CAKAyJep CAKBDv CAKBeA CAKEDqeB CAKEDqeBJ CAKEen CAKEenIJ CAKInDC CAKIneJJ CAKeno CAKenoJ CAKexoeJJ CAKfBlJ CAKfzDnJ CAKgneo CAKiCg"
    LoadSet lex, "CAKiDqJ CAKjiA CAKlAe CAKnepge CAKnepgeJJ CAKnpDfJ CAKoAeBJ CAKptj CAKwzug CAKxeo CAKxqen CApeBKpeoJ CDeKlCJ CDeKpBiJ CDeKqBepJ CleJgKpBiJ ClxKImenJ CoJBCKHnl CoJBCKJefJ CoJBCKfn CpgCKlDpg CpgCKlDpgJ"
    LoadSet lex, "CpgCKoeJJ DJGCKBeAC DJneJqKIn DeGCKBeAC DeGCKIoJBJ DeHBqKEmJn DeHBqKEmJnJ DeHBqKIn DeHBqKlCBlC DnyKHenJ DoBKpBiJ ECBCKfBlJ EDqqKlCJ EGDCqKAjDn EJAeBKpEenJ EJDBlKlCBlC EJDBlKoBJ EJKHBJ EJKnJoJ EJKpeoJ EJelCKnD EJelCKnDJ"
    LoadSet lex, "EJelCKneC EJelCKpeoJ EJoDAgnKkDeBJ EJqKBDJp EJqKBJeo EJqKEnleoq EJqKHqJlC EJqKHqJlIJ EJqKIxgen EJqKaoADB EJqKfJBJ EJqKgBJlC EJqKgBJlIJ EJqKgjHJAJ EJqKgjHJAKJexgIJ EJqKgrxJC EJqKoAJBC EJqKpekgIJ EJqKxns EeHKpeoJ EeJJBKlpgJ EeJeBKBeAC"
    LoadSet lex, "EenHKpBi EepkKIDJJ EepkKlCBlC EgeBpJzKpBiJ EnDGCKAjDn EnKafJ EneqKpBi EneqKpBiJ EngDKpBiJ EnpqKBeAC EpAeBlKpDoJ EpKEnleoq EpKHqJlC EpKHqJlIJ EpKaoADB EpKgBJlC EpKgBJlIJ EpKgrxJC EzJKDJBJz EzJKEnDEJzB EzJKHnfBeg EzJKaAJl"
    LoadSet lex, "EzJKeDngeB EzJKeHpJl EzJKegJzB EzJKepgeJnB EzJKepgn EzJKpeHenJl EzKpeoJ FBlKAgwJnC FBlKegAJ FBlKfvlJ FBlKfzDnJ FBlKunxJgJ FBlKveAzJ FBlKxeoJ FBlKzeJC FCenKEeJC FHKzJpg FIezJKpBiJ FeCKBIenJ FeCKEJAeJJ FeCKHBJ FezCKIJnJ"
    LoadSet lex, "FnfJKInJo FnfJKlDpg GnxeKpBiJ HAEDpgKpeoJ HAJKpeoJ HAKaf HAKafJ HAKfenqJ HAeBqKgef HDgeCKAlg HJxJKpeoJ HeBJKqBepJ HeCqKlCBlC HenaJJKpBiJ HeneJJKpBiJ HeqJKHenJ HgefKpBiJ HgefKqBepJ HlDngKpBiJ HnBqKpBi HnBqKpkgJ HxKHBJ"
    LoadSet lex, "HznKoBJ HznKoleJJ IAeBCKoBJ IBlKoleJJ IFKHenJ IeAKfCKIeA InAeKIJn InAeKlC InAeKpBiJ InDCKfBlJ IneBnDJKpBiJ JDBKEmJnJ JDBKoeJJ JDBKoleJJ JDBKpeoJ JHEenFCKpeoJ JHKpDJC JkKfBleB JkKolIJ JkKoleJJ aAelCKpeoJ aJJBKBeAC"
    LoadSet lex, "afKAeBlIJ afKBAH afKBAe afKBIenJ afKBIeqg afKDCDe afKDCDeJJ afKEDqJ afKEeq afKEeqJ afKEkqeB afKHenJ afKHqJ afKIJnBlC afKImn afKImnJ afKInJo afKInJoJ afKInxgIJ afKeBfen afKexgelIJ afKfBl"
    LoadSet lex, "afKfBlJ afKfBleB afKfCe afKfn afKfnInleB afKlDpg afKlDpgJ afKlnAeBJ afKnpeBJ afKolIJ afKpBi afKpBiJ afKpeo afKqBepJ afKqJnJBKHB afKqJnJBKHBJ afKqpgIJ agqKIJn agqKoe ainKFJBJ anAegDnKfBlJ apJfKEmJn"
    LoadSet lex, "apJfKEmJnJ apJfKqBepJ apxezgKHenJ apxezgKnJoJ azDlIJKoleJJ azeJBlCKoleJJ eAHeBKpBiJ eAgoeiKEmJnJ eBjzezKEmJnJ eBleoCKEmJnJ eBleoCKIJnJ eBnGJKIJn eBvtexKEmJn eBvtexKEmJnJ eDzDJgKfBlJ eDzDJgKlCJ eHpJGBKoleJJ eHpJlKEmJnJ eHpJlKHBBlC eJABKpeoJ ekgzetKEmJnJ enedCKlCBlC"
    LoadSet lex, "engveqKpBi enievKlCJ enoJefJKHBBlC epHzCKpeoJ epJlKpBiJ epgxelCKHBBlC eyzJAKqBekgJ eyzJAKqBepJ ezHgnDBKEmJn ezHgnDBKIJn ezHgnDBKkDeCJ ezHgnDBKlCBlC ezHgnDBKlDpg ezHgnDBKlDpgJ ezJexKlen fBlKpeoJ fBlnKpeoJ fCJBCKpeo fCJBCKpeoJ fCKHenIJnJ fCKnDonpeBJ fCnCKDnJ"
    LoadSet lex, "fCnCKIJnJ fCnCKfnlen fCnCKfnlenJ fDAJKpeoJ fDliCKfBlJ fJBKADzHDzJ fJBKegAJ fJBKptjJ fJBKxeoJ fJBKxzoJ fJKAvBJ fJKBCeJg fJKBJeo fJKBuAJ fJKCDeoJ fJKDeptC fJKEepk fJKHJxJg fJKeCAJg fJKeHpJGB fJKehn fJKengfet"
    LoadSet lex, "fJKfvl fJKgDiCJ fJKgbhJn fJKhfegJ fJKktn fJKktnpeoJ fJKlygJ fJKlzJz fJKnDJC fJKpefyC fJKtnx fJKtnxJ fJKyevlC fJeBKHBBlC fJqKgjHJAKJexgC felKpBi felKpBiJ fenKIJnJ fenKImenJ feneBKpBi feneBKpBiJ fenqKpBi"
    LoadSet lex, "fgBKEeqJ fgBKHB fgBKnJoJ fgBKpeoJ fkqKfBlJ fnBeACKBDJp fnBeACKBDJpJ fnBeACKnJo fnBeACKnJoJ fnDBKAjDn fnDBKInDCJ fnDBKJefJ fnDBKoe fnDBKpEenJ fnIqgKBeEmJn fnIqgKBeEmJnJ fnIqgKEmJn fnIqgKEmJnJ fnnpJKHBBlC fnqKEmJnJ fnxKpBi fnxKpBiJ"
    LoadSet lex, "fpEenKpeoJ fpEenqKEmJn fzDHKFJBJ fzDnKoeJJ fzDnKpeoJ gBqKoleJJ gBqKpBiJ gCKBqJB gCKBqJBJ gCKBqJBJKEmJnJ gDBzKoBJ gDBzKpeoJ gDnAKEmJnJ gDpvCKJexgC gHJCKIeC gHJCKIeCJ gHKAgwJnC gHKEJDBlJ gHKegAJ gHKfzDn gHKunxJgJ gHKveAzJ"
    LoadSet lex, "gHKxeoJ gHKzeJC gJnKnJoJ gbAJBKHBBlC geAJBKHBBlC gefKaDn gefKaDnJ gfkJnKpBi gfkJnKpBiJ gioJCKEmJn gioJCKEmJnJ gjHJAKEmJnJ gjHJAKJexgC gjzJzKIn gkzJCKIeC gnHKEmJnJ gnHKkDnlC gnHKkDnlIJ gnHKlen gnHKoeJJ gnJKeHpJl gneHAKEmJn"
    LoadSet lex, "gneHAKEmJnJ gneoKJefJ gneoKpBi gpzJAKqDBlC gqHJzKlCBlC grAJAKIJnJ grAJAKpeoJ grDJnKfnlenJ grDJnKpeoJ grxJCKkeBC gvJJBKHBBlC gvelzKJefJ gwJJnKEmJnJ gyetvKIJnJ iAvKfBlJ iCgKIJnJ iCgKJefJ iDqKEmJnJ iDqKHenJ iDqKkDnlC ieAlKpeoJ ieAvCKqBepJ"
    LoadSet lex, "ieJKImenJ iefCKieJJ imfKpBiJ inAKpBi inAKpBiJ inJeBKpBi inJeBKpBiJ jAzKDByz jiAKpBiJ jpepJgKEmJnJ jyKafC jzKEmJnJ jzyCKIqeJJ jzyCKfpgC jzyCKoeJJ kBhJKpeoJ kDnlIJKEmJnJ kDnlIJKpBiJ kDqCKfBlJ keHKDnoJ keHKnJoJ keHKpBI"
    LoadSet lex, "kezrKpeoJ kqHCKFJB kqHKHB kqHKpeoJ krDrJKpeoJ ktKAqJ ktKHqJ ktKaCB ktnKEmJnJ lDFnkCKpDenJ lDKEJDBlJ lDKegAJ lDKpDJC lDKunxJgJ lDKxeoJ lDfenCKHenJ lDnfJBKlen lJDenKFJBJ lJKAgJz lJKHznJl lJKeHpJl lJKegJz"
    LoadSet lex, "leBCKfBlJ leBCKpBiJ leBqKAjDn leBqKBeAC leBqKEGDC leBqKaADkgC leBqKaADo leBqKfBJeB lelCKAjDn lelCKHeDJ lenfpgKfBlJ lfJKpBi lfJKpBiJ lnDBKADzHDzJ lnDBKInDCJ lnDBKJefJ lnDBKoe lnJeKBIenJ lnJeKqBepJ lnoKIJnJ lnoKfBlJ lnqgKleBC"
    LoadSet lex, "lpgCKfBlJ lpgKBDqgC mJKBxv mJKjpef mJKnft mJKrzej mkJnCKpeoJ nBIKfnJ nBIKoleJJ nBIKpBi nBIKpBiJ nDeBKIneJJ nDeBKIneJJKEmJnJ nDeBKaf nDeBKqBepJ nDqKABl nDqKqBepJ nJoECBCKfBlJ nJoKECBCKfBlJ nJoKmnC nJqCKJefJ nJzKImenJ"
    LoadSet lex, "nJzKpeoJ neCKImn neCKJefJ neCKaCB neCKfBleB neCKlenJ neCKpeoJ nepgJKaoAeJJ ngfCKfBlJ npDfKIJnJ npDfKImenJ npDfKfnlenJ npDfKlCJ npDfKoleJJ npDfKpBiJ npDfKqBepJ npeBeJJKpBiJ ntDfgKpBi ntDfgKpBiJ nxgKDfnIqg nyDAJKpeoJ nyJyKpeoJ"
    LoadSet lex, "oAJBKaAen oAJBKaAenJ oAJBKnJkgKqBepJ oAJBKpekgJ oAJBKqBepJ oAJBKxJoJH oAJBKznoC oAJBKzwoC oAJBKzwoq oAeBKfBlJ oAeBKfn oAeBKpBi oAeBKpBiJ oBIKolIJ oCKHqJ oCKHqJKBqlC oJnKjDsC oJnKpeoJ oJpgKAjJtJ oJpgKEezeJJ oJpgKEmJnJ oJpgKfDA"
    LoadSet lex, "oJpgKgDlC oJpgKgknJfKEmJn oJpgKpeoIen oJpgKpeoIenJ oJpgKqJAJ oeDJCKpBiJ ofeBKqBepJ ofezCKpDoJ ofnJKpBiJ ozozCKkJo ozozCKolIJ ozozCKqBepJ pBIKFJBJ pBIKleBC pBIKnJoC pBIKqBepJ pBIKqHB pCKEeJC pCKunxJgJ pEnKHDfJ pJzKIJn pJzKIJnJ"
    LoadSet lex, "pJzKInxgIJ pJzKfBl pJzKkJo pJzKkJoJ pJzKolIJ pJzefKkJoJ pJzefKlqg pejzKfBlJ pejzKpeoJ pelCKpeoJ pfHKpeoJ pgDBKImenJ pkgJKIJnJ pkgJKoleJJ pkgKHBBlC pkgKexoen pkgKexoenJ pkgKqDBlIJ pkgKqlIJ plKfBlJ plKpeoJ pnAeJCKImenJ"
    LoadSet lex, "pnvgKpBi pnvgKpBiJ ptjKpBi ptjKpBiJ pxgKHenJ pxnKpBiJ pxnKpeoJ pzpzCKAnegf qAvKHDfJ qAvKfBlJ qAvKnJoJ qBKEeqJ qBeDnKpeoJ qHzKEmJn qHzKEmJnJ qJDCKBeAC qJfKfBlJ qJfKlen qJfKpBi qJfKpBiJ qekCKlen qfCKEeJlen"
    LoadSet lex, "qfCKepgegJHJ qfCKlJBeAJHJ qfHCKfBlJ qfHCKpeoJ qfJCKpeoJ qgefKBIen qgefKBIenJ qgefKBIeqg qgefKpBi qgefKpBiJ qnHgKHBBlC qvzCKDn qvzCKDnJ qvzCKEDqJ rDngKDsvJg rDngKfBlJ rDngKizpC rDngKjpef rejfKBun rjgKpBiJ tDzKJefJ tDzKpBiJ"
    LoadSet lex, "tDzeBJKAlg tJxKBIen tJxKBIenJ tJxKpBi tJxKpBiJ tfyCKfBlJ vAyKpBi vAyKpBiJ vAzHnlKAjDn vHpKfnlenJ veJyKHenJ vzAKpBiJ wJnKCAKptj wJnxvezKpeoJ wzJuKpeoJ wzugKpBiJ xCnpgKfCe xDyKeqfev xenwKezgjrJz xerzCKpBi xerzCKpBiJ xnpeJqKEmJn"
    LoadSet lex, "xnpeJqKEmJnJ xnsJCKaoAeJJ xnsJCKpeoJ xqenKpBi xqenKpBiJ xvezKHBBlC xvezKpeoJ yBegKEGDC yBegKEGDCJ yBegKHBJ yBegKlenJ yBegKpeoJ yefKfBlJ yezfKIJnJ yezfKfBlJ yezfKfnlenJ ytfJKpeoJ ytfqKEmJnJ ytfqKpBiJ ytnCKFHeB zDzCKHqJ zDzCKImenJ"
    LoadSet lex, "zHCKIJnJ zeJCKBqeBJ zeJKnDfJ zeoAKezeine zkgCKpeo zkgCKpeoJ znoCKBIen znoCKBIenJ znoCKEmJnJ znoCKIJn znoCKfn znoCKkJoJ znoCKpBi znoCKqBepJ zwgKBeAC"
    Set askLex = CreateObject("Scripting.Dictionary")
    LoadSet askLex, "ABtyCKeJ AJeBKtfyCKeJ AeCDenCKeJ AepCKeJ AiADvCKeJ AjJtKoJpg AjepfCKqlC AjlDlCKeJ AnjzCKeJ ApzjKqlC AqeClCKqlC AvelzCKeJ AyezCKeJ BADBCKeJ BeACKeJ BejJCKeJ BytCKeJ CAKoAeB CBlpCKeJ CoJBCKeJ CpgCKeJ EJFKDACnCKeJ"
    LoadSet askLex, "EJqBCelKqlC EJqKfJBJKqlC EJqKpekgC EeJCKeJ EeJJBKlpg EeJlenKpeoJ EmJnxgCKqlC EnDGCKeJ FBlKAnjzCKeJ FBlKxeo InlaDnJKqlC IoenqKqlC JHKfvlJ JHKtnxC afKIJn afKIJnJ eBgkefKqlC eBieAKqlC eBleoCKIJnJKqlC enedCKqlC epgkneiKqlC eqfevKqlC"
    LoadSet askLex, "erzejKqlC fCKCBIeA fCKnDo fJBKezAzzJ fJBKjDsCKeJ fJBKnqgCKeJ fJBKtfyCKeJ fenKImenJKqlC feoCKeJ flKleBCKfBlJKqlC fnBeACKnJoJKqlC fnDBKrxjCKeJ fnnpJKqlC fzBlKAlg gCJCKqlC gDlCKeJ gHKAnjzCKeJ gHKxeo ghfJgKqlC gpzJjKqlC gvJJBKqlC gvlJzKqlC"
    LoadSet askLex, "gvnJxKqlC gyDJgKqlC hfgKqlC jDsCKeJ jxenJKqlC jxnCKeJ kDfKleBCKfBlJKqlC keBCKeJ keHKfnlenJ lDKfvlJ lDKtnxC lDKxeo lDnCKeJ leBCKeJ leJnCKeJ lelCKeJ lnDBKjDsCKeJ lnDBKrxjCKeJ lnJFCKeJ mnCKeJ nDlkeBCKeJ neftCKeJ"
    LoadSet askLex, "nqgCKeJ nqgCKyBeg oAJBKpekg oBiJnCKeJ oCKHqJKqlC pBIKnJoCKeJ pCKfvlJ peBgnJxJDGKqlC pekgCKqlC peoCKeJ qBekgCKqlC qJqCKeJ qfHCKeJ qfJCKpeoJKqlC rxjCKeJ ytnCKeJ ytvCKeJ zeJCKeJ zeJKnDfJKqlC znoCKeJ"
    Set stems = CreateObject("Scripting.Dictionary")
    LoadSet stems, "AeBA AeBBl AeBJ AeBJA AeBJl AeBl AeBlA AeBlBl AeBlC AeBlJ AeBlJA AeBlJl BADl BADlA BADlBl BADlJ BADlJA BADlJl BAeJA BAeJBl BAeJJ BAeJJA"
    LoadSet stems, "BAeJJl BAeJl BDJpA BDJpBl BDJpJ BDJpJA BDJpJl BDJpl BDqg BDqgA BDqgBl BDqgC BDqgJ BDqgJA BDqgJl BInA BInBl BInJ BInJA BInJl BInJpg BInJpgA"
    LoadSet stems, "BInJpgBl BInJpgJ BInJpgJA BInJpgJl BInl BeAA BeABl BeAJ BeAJA BeAJl BeAJlA BeAJlBl BeAJlJ BeAJlJA BeAJlJl BeAl BqJBA BqJBBl BqJBJ BqJBJA BqJBJl BqJBl"
    LoadSet stems, "Bqpg BqpgA BqpgBl BqpgJ BqpgJA BqpgJl DoA DoBl DoJ DoJA DoJl DoJlA DoJlBl DoJlJ DoJlJA DoJlJl Dol EBlenA EBlenBl EBlenJ EBlenJA EBlenJl"
    LoadSet stems, "EBlenl EBleqg EBleqgA EBleqgBl EBleqgJ EBleqgJA EBleqgJl EDqeBA EDqeBBl EDqeBJ EDqeBJA EDqeBJl EDqeBl EDqeBlA EDqeBlBl EDqeBlJ EDqeBlJA EDqeBlJl EmJnA EmJnBl EmJnJ EmJnJA"
    LoadSet stems, "EmJnJl EmJnl EmJnxg EmJnxgA EmJnxgBl EmJnxgJ EmJnxgJA EmJnxgJl Enlekg EnlekgA EnlekgBl EnlekgC EnlekgJ EnlekgJA EnlekgJl EnleoA EnleoBl EnleoJ EnleoJA EnleoJl Enleol FHA"
    LoadSet stems, "FHBl FHJ FHJA FHJl FHJlA FHJlBl FHJlJ FHJlJA FHJlJl FHl FnkA FnkBl FnkJ FnkJA FnkJl FnkJlA FnkJlBl FnkJlJ FnkJlJA FnkJlJl Fnkl FpfA"
    LoadSet stems, "FpfBl FpfJ FpfJA FpfJl FpfJlA FpfJlBl FpfJlJ FpfJlJA FpfJlJl Fpfl HBA HBBl HBJ HBJA HBJl HBl HDqA HDqBl HDqJ HDqJA HDqJl HDqJlA"
    LoadSet stems, "HDqJlBl HDqJlJ HDqJlJA HDqJlJl HDql HeCA HeCBl HeCJ HeCJA HeCJl HeCl Hepg HepgA HepgBl HepgC HepgJ HepgJA HepgJl Hnl HnlA HnlBl HnlC"
    LoadSet stems, "HnlJ HnlJA HnlJl HqA HqBl HqJ HqJA HqJl HqJlA HqJlBl HqJlJ HqJlJA HqJlJl Hql IDJA IDJBl IDJJ IDJJA IDJJl IDJl IJnA IJnBl"
    LoadSet stems, "IJnJ IJnJA IJnJl IJnl ImenA ImenBl ImenJ ImenJA ImenJl Imenl Imeqg ImeqgA ImeqgBl ImeqgJ ImeqgJA ImeqgJl ImnA ImnBl ImnJ ImnJA ImnJl Imnl"
    LoadSet stems, "Imqg ImqgA ImqgBl ImqgJ ImqgJA ImqgJl InlA InlBl InlJ InlJA InlJl InlJlA InlJlBl InlJlC InlJlJ InlJlJA InlJlJl Inll Inxg InxgA InxgBl InxgC"
    LoadSet stems, "InxgJ InxgJA InxgJl Iqg IqgA IqgBl IqgJ IqgJA IqgJl Ixg IxgA IxgBl IxgC IxgJ IxgJA IxgJl JefA JefBl JefJ JefJA JefJl Jefl"
    LoadSet stems, "Jexg JexgA JexgBl JexgC JexgJ JexgJA JexgJl aADkg aADkgA aADkgBl aADkgJ aADkgJA aADkgJl aADoA aADoBl aADoJ aADoJA aADoJl aADol aAl aAlA aAlBl"
    LoadSet stems, "aAlC aAlJ aAlJA aAlJl aDnA aDnBl aDnJ aDnJA aDnJl aDnl aDnlA aDnlBl aDnlC aDnlJ aDnlJA aDnlJl aJA aJBl aJJ aJJA aJJl aJl"
    LoadSet stems, "aoADl aoADlA aoADlBl aoADlJ aoADlJA aoADlJl aoAeJA aoAeJBl aoAeJJ aoAeJJA aoAeJJl aoAeJl eBieAA eBieABl eBieAJ eBieAJA eBieAJl eBieAJlA eBieAJlBl eBieAJlJ eBieAJlJA eBieAJlJl"
    LoadSet stems, "eBieAl eBlJqA eBlJqBl eBlJqJ eBlJqJA eBlJqJl eBlJqJlA eBlJqJlBl eBlJqJlJ eBlJqJlJA eBlJqJlJl eBlJql eJpgA eJpgBl eJpgJ eJpgJA eJpgJl eJpgel eJpgelA eJpgelBl eJpgelJ eJpgelJA"
    LoadSet stems, "eJpgelJl eJpgl exgA exgBl exgJ exgJA exgJl exgel exgelA exgelBl exgelJ exgelJA exgelJl exgl exoDl exoDlA exoDlBl exoDlC exoDlJ exoDlJA exoDlJl exoeJA"
    LoadSet stems, "exoeJBl exoeJJ exoeJJA exoeJJl exoeJl fBlA fBlBl fBlJ fBlJA fBlJl fBll fDl fDlA fDlBl fDlC fDlJ fDlJA fDlJl fJBA fJBBl fJBJ fJBJA"
    LoadSet stems, "fJBJl fJBl feJl feJpg fenA fenBl fenJ fenJA fenJl fenJlA fenJlBl fenJlJ fenJlJA fenJlJl fenl feqA feqBl feqJ feqJA feqJl feql fkqA"
    LoadSet stems, "fkqBl fkqJ fkqJA fkqJl fkqJlA fkqJlBl fkqJlJ fkqJlJA fkqJlJl fkql fnA fnBl fnJ fnJA fnJl fnl fnlA fnlBl fnlC fnlJ fnlJA fnlJl"
    LoadSet stems, "fpg fpgA fpgBl fpgJ fpgJA fpgJl gDeB gDeBA gDeBBl gDeBJ gDeBJA gDeBJl gDeBl gDeBpg gDeBpgA gDeBpgBl gDeBpgC gDeBpgJ gDeBpgJA gDeBpgJl gefA gefBl"
    LoadSet stems, "gefJ gefJA gefJl gefJlA gefJlBl gefJlJ gefJlJA gefJlJl gefl iDJA iDJBl iDJJ iDJJA iDJJl iDJl iDqA iDqBl iDqJ iDqJA iDqJl iDqJlA iDqJlBl"
    LoadSet stems, "iDqJlJ iDqJlJA iDqJlJl iDql ipg ipgA ipgBl ipgJ ipgJA ipgJl kDeBA kDeBBl kDeBJ kDeBJA kDeBJl kDeBl kDeBlA kDeBlBl kDeBlC kDeBlJ kDeBlJA kDeBlJl"
    LoadSet stems, "kDeCA kDeCBl kDeCJ kDeCJA kDeCJl kDeCl kDefJl kDefJlA kDefJlBl kDefJlJ kDefJlJA kDefJlJl kDepg kDepgA kDepgBl kDepgC kDepgJ kDepgJA kDepgJl kDnA kDnBl kDnJ"
    LoadSet stems, "kDnJA kDnJl kDnl kDnlA kDnlBl kDnlJ kDnlJA kDnlJl knA knBl knJ knJA knJl knJlA knJlBl knJlJ knJlJA knJlJl knl kqHA kqHBl kqHJ"
    LoadSet stems, "kqHJA kqHJl kqHJlA kqHJlBl kqHJlJ kqHJlJA kqHJlJl kqHl lCA lCBl lCJ lCJA lCJl lCl lJl lJlA lJlBl lJlC lJlJ lJlJA lJlJl leBA"
    LoadSet stems, "leBBl leBJ leBJA leBJl leBl leBpg leBpgA leBpgBl leBpgC leBpgJ leBpgJA leBpgJl lel lelA lelBl lelC lelJ lelJA lelJl lenA lenBl lenJ"
    LoadSet stems, "lenJA lenJl lenl leqg leqgA leqgBl leqgC leqgJ leqgJA leqgJl nDA nDBl nDJ nDJA nDJl nDl nJkg nJkgA nJkgBl nJkgJ nJkgJA nJkgJl"
    LoadSet stems, "nJoA nJoBl nJoJ nJoJA nJoJl nJol npA npBl npJ npJA npJl npJlA npJlBl npJlC npJlJ npJlJA npJlJl npeBA npeBBl npeBJ npeBJA npeBJl"
    LoadSet stems, "npeBl npeBlA npeBlBl npeBlJ npeBlJA npeBlJl npl nxg nxgA nxgBl nxgC nxgJ nxgJA nxgJl oBA oBBl oBJ oBJA oBJl oBl ol olA"
    LoadSet stems, "olBl olJ olJA olJl pBiA pBiBl pBiJ pBiJA pBiJl pBiJlA pBiJlBl pBiJlC pBiJlJ pBiJlJA pBiJlJl pBil pDkg pDkgA pDkgBl pDkgJ pDkgJA pDkgJl"
    LoadSet stems, "pDoA pDoBl pDoJ pDoJA pDoJl pDol pekg pekgA pekgBl pekgC pekgJ pekgJA pekgJl peoA peoBl peoJ peoJA peoJl peol qAenA qAenBl qAenJ"
    LoadSet stems, "qAenJA qAenJl qAenl qAnl qAnlA qAnlBl qAnlJ qAnlJA qAnlJl qBekg qBekgA qBekgBl qBekgJ qBekgJA qBekgJl qBepA qBepBl qBepJ qBepJA qBepJl qBepl qDA"
    LoadSet stems, "qDBl qDJ qDJA qDJl qDl qHBA qHBBl qHBJ qHBJA qHBJl qHBl qHpg qHpgA qHpgBl qHpgJ qHpgJA qHpgJl ql qlA qlBl qlC qlJ"
    LoadSet stems, "qlJA qlJl tzfA tzfBl tzfJ tzfJA tzfJl tzfJlA tzfJlBl tzfJlJ tzfJlJA tzfJlJl tzfl xnDkg xnDkgA xnDkgBl xnDkgJ xnDkgJA xnDkgJl xnDqA xnDqBl xnDqJ"
    LoadSet stems, "xnDqJA xnDqJl xnDql xnpgA xnpgBl xnpgJ xnpgJA xnpgJl xnpgel xnpgelA xnpgelBl xnpgelJ xnpgelJA xnpgelJl xnpgl znoA znoBl znoJ znoJA znoJl znoJlA znoJlBl"
    LoadSet stems, "znoJlJ znoJlJA znoJlJl znol"
    Set tails = CreateObject("Scripting.Dictionary")
    LoadSet tails, "Ce CeJ CeJA CeJAeB CeJJ CeJg CeJgeB CeJq CeJqeB"
    Set grades = CreateObject("Scripting.Dictionary")
    LoadSet grades, "ABepf ACA ADhn Achn AgleDz AjgAz AjlDl AntDf AtzDf AyeDA BeAtzDf BeEeJlen BnA BolJH ECB EJFJlC EeJJB EeJlen HA HBl HDFH HDgeC"
    LoadSet grades, "HeAz HenaAl HenfnlJ InA IneB IpgnlC JHBDekg apeB eJAB enoeB fenJH feze fonI fzBl gJnC ilJl jpep kqH lDn lnqg lqDen lyJy"
    LoadSet grades, "nDqB nJo neJi nyJy oJel pBIJB pelC pfH pkg pnJv pnl qxex svJx vAJy wzJu yDJ ylJAJ"

End Sub

Private Function Norm(ByVal s As String) As String
    Norm = Replace(Replace(s, ChrW(&H64A), ChrW(&H6CC)), ChrW(&H643), ChrW(&H6A9))
End Function

Private Function IsFa(ByVal c As String) As Boolean
    If Len(c) = 0 Then Exit Function
    Select Case AscW(c)
    Case &H621 To &H63A, &H641 To &H64A, &H67E, &H686, &H698, &H6A9, &H6AF, &H6CC, &H6C0
        IsFa = True
    End Select
End Function

Private Function IsBreak(ByVal c As String) As Boolean
    If c = "" Then
        IsBreak = True
    Else
        Select Case AscW(c)
        Case 7, 9 To 13, 32, 33, 34, 40, 41, 44, 46, 58, 59, 63, 91, 93, 160, 171, 187, &H60C, &H61B, &H61F, &H2013, &H2014, &H201C, &H201D
            IsBreak = True
        End Select
    End If
End Function

Private Sub ReadExtra(ByVal fs As Object, ByVal folder As String)
    Dim fn As String, stream As Object, line As Variant, w As String, i As Long, ok As Boolean
    extraCount = 0
    fn = fs.BuildPath(folder, "NimFaseleh-User.txt")
    If Not fs.FileExists(fn) Then Exit Sub
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile fn
    For Each line In Split(Replace(stream.ReadText, vbCr, ""), vbLf)
        w = Norm(Trim$(CStr(line)))
        ok = InStr(w, joint) > 1 And Right$(w, 1) <> joint And InStr(w, joint & joint) = 0
        For i = 1 To Len(w)
            If Not IsFa(Mid$(w, i, 1)) And Mid$(w, i, 1) <> joint Then ok = False
        Next i
        If ok And UBound(Split(w, joint)) <= 3 Then
            askLex(w) = True
            extraCount = extraCount + 1
        End If
    Next line
    stream.Close
End Sub

Private Function MatchTerm(ByVal key As String, ByVal review As Boolean) As Boolean
    MatchTerm = lex.Exists(key)
    If review And Not MatchTerm Then MatchTerm = askLex.Exists(key)
End Function

Private Function Suggest(ByVal s As String, ByVal pos As Long, ByVal review As Boolean, ByRef lo As Long, ByRef hi As Long) As Boolean
    Dim a As Long, b As Long, i As Long, j As Long, c As String
    Dim lhs As String, rhs As String, key As String, cut As Long
    If pos <= 1 Or pos >= Len(s) Then Exit Function
    If Not IsFa(Mid$(s, pos - 1, 1)) Or Not IsFa(Mid$(s, pos + 1, 1)) Then Exit Function
    a = pos
    For i = 1 To 3
        Do While a > 1
            c = Mid$(s, a - 1, 1)
            If Not IsFa(c) And c <> joint Then Exit Do
            a = a - 1
        Loop
        If a > 1 Then
            If Not IsBreak(Mid$(s, a - 1, 1)) Then Exit Function
        End If
        lhs = Replace(Mid$(s, a, pos - a), " ", joint)
        b = pos + 1
        For j = 1 To 4 - i
            Do While b <= Len(s)
                c = Mid$(s, b, 1)
                If Not IsFa(c) And c <> joint Then Exit Do
                b = b + 1
            Loop
            If Not IsBreak(Mid$(s, b, 1)) Then Exit For
            rhs = Replace(Mid$(s, pos + 1, b - pos - 1), " ", joint)
            lo = a
            hi = b - 1
            If i = 1 And j = 1 Then
                If Len(lhs) >= 2 And tails.Exists(rhs) Then
                    If lhs <> prefix1 And lhs <> prefix2 Then Suggest = True
                End If
                If review Then
                    If (lhs = prefix1 Or lhs = prefix2) And stems.Exists(rhs) Then Suggest = True
                    If grades.Exists(lhs) And (rhs = comp Or rhs = super) Then Suggest = True
                End If
                If Suggest Then Exit Function
            End If
            key = lhs & joint & rhs
            cut = InStrRev(key, joint)
            If tails.Exists(Mid$(key, cut + 1)) Then key = Left$(key, cut - 1)
            If MatchTerm(key, review) Then
                Suggest = True
                Exit Function
            End If
            If Mid$(s, b, 1) <> " " Or Not IsFa(Mid$(s, b + 1, 1)) Then Exit For
            b = b + 1
        Next j
        If a <= 2 Then Exit For
        If Mid$(s, a - 1, 1) <> " " Or Not IsFa(Mid$(s, a - 2, 1)) Then Exit For
        a = a - 1
    Next i
End Function

Private Function ProtectedPara(ByVal r As Range) As Boolean
    On Error GoTo Blocked
    ProtectedPara = True
    If r.Information(wdWithInTable) Then Exit Function
    If r.Fields.Count > 0 Or r.Hyperlinks.Count > 0 Or r.OMaths.Count > 0 Then Exit Function
    If r.ContentControls.Count > 0 Or r.InlineShapes.Count > 0 Then Exit Function
    If r.Comments.Count > 0 Or r.Bookmarks.Count > 0 Or r.Revisions.Count > 0 Then Exit Function
    If r.Font.Hidden <> 0 Then Exit Function
    If Not (r.ParentContentControl Is Nothing) Then Exit Function
    ProtectedPara = False
Blocked:
End Function

Private Sub ProcessCopy(ByVal review As Boolean)
    Dim src As Document, work As Document, fs As Object, dest As String, mode As String
    Dim par As Paragraph, r As Range, hit As Range, checkRange As Range
    Dim s As String, raw As String, pos As Long, lo As Long, hi As Long
    Dim n As Long, skipped As Long, answer As VbMsgBoxResult, shown As String
    Dim oldScreen As Boolean, errText As String, idx As Long
    oldScreen = Application.ScreenUpdating
    On Error GoTo Failed
    If Documents.Count = 0 Then Exit Sub
    Set src = ActiveDocument
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not src.Saved Or src.Path = "" Or LCase$(Right$(src.Name, 5)) <> ".docx" Then
        MsgBox "Save the document as a local .docx first.", vbInformation
        Exit Sub
    End If
    If Not fs.FileExists(src.FullName) Then
        MsgBox "Please use a local file.", vbInformation
        Exit Sub
    End If
    If src.ProtectionType <> wdNoProtection Or src.TrackRevisions Or src.Revisions.Count > 0 Then
        MsgBox "Protected document, Track Changes or unresolved revisions. No edits made.", vbInformation
        Exit Sub
    End If
    InitLex
    mode = "Auto: dictionary and plural endings only."
    If review Then
        ReadExtra fs, src.Path
        mode = "Review each space. Extra entries: " & extraCount
    End If
    dest = fs.BuildPath(src.Path, fs.GetBaseName(src.Name) & "_Nim_" & Format$(Now, "yyyymmdd_hhnnss") & ".docx")
    If MsgBox(mode & vbCrLf & "Create a separate copy?" & vbCrLf & dest, vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
    fs.CopyFile src.FullName, dest, False
    Set work = Documents.Open(FileName:=dest, AddToRecentFiles:=False, ReadOnly:=False)
    If work.ReadOnly Or work.TrackRevisions Or work.ProtectionType <> wdNoProtection Then
        MsgBox "Copy is read-only, protected or tracking changes. No edits made."
        Exit Sub
    End If
    Application.ScreenUpdating = review
    For Each par In work.Content.Paragraphs
        idx = idx + 1
        Set r = par.Range.Duplicate
        If ProtectedPara(r) Then GoTo SkipPara
        raw = r.Text
        If Len(raw) <> r.End - r.Start Then GoTo SkipPara
        If InStr(raw, "@") Or InStr(raw, "://") Or InStr(LCase$(raw), "www.") Then GoTo SkipPara
        s = Norm(raw)
        pos = InStr(1, s, " ")
        Do While pos > 0
            If Suggest(s, pos, review, lo, hi) Then
                Set hit = work.Range(r.Start + pos - 1, r.Start + pos)
                Set checkRange = work.Range(r.Start + lo - 1, r.Start + hi)
                If hit.Text <> " " Or checkRange.Text <> Mid$(raw, lo, hi - lo + 1) Then GoTo NextSpace
                If hit.Information(wdInFieldCode) Or hit.Information(wdInFieldResult) Then GoTo NextSpace
                If hit.Information(wdWithInTable) Or hit.Font.Hidden <> 0 Then GoTo NextSpace
                If Not (hit.ParentContentControl Is Nothing) Then GoTo NextSpace
                If review Then
                    hit.Select
                    shown = Mid$(raw, lo, hi - lo + 1)
                    answer = MsgBox(shown & vbCrLf & Left$(shown, pos - lo) & joint & Mid$(shown, pos - lo + 2) & vbCrLf & "Yes = replace this space, No = skip, Cancel = stop", vbYesNoCancel + vbDefaultButton2, "NimFaseleh - paragraph " & idx)
                    If answer = vbCancel Then GoTo Finish
                    If answer <> vbYes Then GoTo NextSpace
                End If
                hit.Text = joint
                Mid$(raw, pos, 1) = joint
                Mid$(s, pos, 1) = joint
                n = n + 1
            End If
NextSpace:
            pos = InStr(pos + 1, s, " ")
        Loop
        GoTo NextPara
SkipPara:
        skipped = skipped + 1
NextPara:
    Next par
Finish:
    Application.ScreenUpdating = oldScreen
    If n > 0 Then work.Save
    MsgBox "Copy: " & work.Name & vbCrLf & "Replaced spaces: " & n & vbCrLf & "Excluded paragraphs: " & skipped & vbCrLf & "Original unchanged.", vbInformation
    Exit Sub
Failed:
    errText = Err.Description
    Application.ScreenUpdating = oldScreen
    MsgBox "Stopped. Original unchanged. Check the copy before saving." & vbCrLf & errText, vbExclamation
End Sub
