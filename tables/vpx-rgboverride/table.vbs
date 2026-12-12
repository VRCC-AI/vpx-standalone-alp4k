'==============================================================================
'  RGB OVERRIDE  -  table originale pour Visual Pinball X 10.8 (sans ROM)
'  PIX, un heros 8 bits, pirate les canaux RGB de la megacorporation NEXACORE.
'
'  Version  : 1.28
'  Auteurs  : ArcadePassion / Daniel (conception, dessins, tests) et Claude (script)
'
'  REMERCIEMENTS
'  Un grand merci a l'equipe VPin Workshop (VPW) pour sa table d'exemple
'  "VPin Workshop Example Resource Table", dont viennent la physique des
'  flippers et les sons mecaniques de cette table (script/vpw_physique.vbs) :
'    - nFozzy et Rothbauerw : physique et corrections des flippers
'    - nFozzy               : amortisseurs des caoutchoucs, roulement sur rampes
'    - Fleep                : sons mecaniques
'    - iaakki               : rubberizer
'    - apophis, Wylte, iaakki, Sixtoe et toute l'equipe VPW : table d'exemple
'  https://vpuniverse.com/files/file/7787-vpin-workshop-example-resource-table/
'  Merci aussi aux auteurs de Visual Pinball X, FlexDMD, B2S Server et
'  DirectOutput (DOF).
'
'  Dessins, jouets 3D, DMD et regles : originaux. Musiques et sons d'ambiance :
'  fournis par ArcadePassion.
'
'  Organisation du script (un module par partie, pour faire evoluer la table) :
'    1. Options          2. DOF / B2S        3. Affichage (FlexDMD + secours)
'    4. Sons             5. Initialisation   6. Clavier, flippers, tilt
'    7. Deroulement de partie (balles, ball save, bonus, fin de partie)
'    8. Regles (cibles, canaux RGB, HACK, cartouche...)
'    9. Lumieres et mode attract           10. Meilleurs scores
'==============================================================================
Option Explicit
Randomize

Const cGameName = "dan_rgboverride"
Const cVersion  = "1.28"

'==============================================================================
' 1. OPTIONS (modifiables par l'utilisateur)
'==============================================================================
' v1.28 : billes, ball save, tilt, credits, volumes, langue... se reglent dans le menu des reglages du DMD
' (START tenu 3 s hors partie, section 9b). Valeurs ci-dessous = valeurs d'usine.
Dim OptBallsPerGame : OptBallsPerGame = 3      ' balles par partie
Dim OptBallSaveTime : OptBallSaveTime = 10     ' secondes de ball save au debut de chaque balle
Dim OptTiltWarnings : OptTiltWarnings = 2      ' nombre d'avertissements avant le tilt
Const OptUseB2S         = 1      ' v1.23 : 1 = backglass B2S (RGB_Override.directb2s) ; DOF passe alors par le
                                 ' plugin DOF de B2S (une seule fois)
Const OptDOFDirect      = 1      ' v0.97 : 1 = sans B2S (absent ou OptUseB2S = 0), DOF pilote directement
                                 ' (DirectOutput.ComObject). Jamais les deux a la fois : pas de double DOF.
Dim OptVolume : OptVolume = 1.0                ' volume des effets (VolGeneral x VolEffets, menu des reglages)

'==============================================================================
' 2. DOF / B2S  (numeros d'evenements DOF - liste complete dans DOF_RGBOverride.txt)
'==============================================================================
Const DOF_FlipperG = 101, DOF_FlipperD = 102, DOF_SlingG = 103, DOF_SlingD = 104
Const DOF_BumperR = 105, DOF_BumperG = 106, DOF_BumperB = 107
Const DOF_KickerCPU = 108, DOF_KickerCart = 109, DOF_Cible = 110, DOF_Drop = 111, DOF_DropReset = 112
Const DOF_Lanceur = 113, DOF_Knocker = 114, DOF_Shaker = 115, DOF_Ventilo = 116, DOF_Beacon = 117
Const DOF_Spinner = 118, DOF_Rollover = 119, DOF_BallRelease = 120, DOF_RampeUpload = 121, DOF_RampeDownload = 122
Const DOF_DebutPartie = 130, DOF_Multiball = 131, DOF_Jackpot = 132, DOF_ExtraBall = 133
Const DOF_Tilt = 134, DOF_FinPartie = 135, DOF_BallSave = 136, DOF_RGBComplet = 137
Const DOF_CanalR = 140, DOF_CanalG = 141, DOF_CanalB = 142, DOF_Glitch = 143, DOF_Hack = 144
Const DOF_Attract = 150
Const DOF_ModeDebut = 145, DOF_ModeFin = 146, DOF_Override = 147
' v0.97 : jouets ajoutes depuis (DOF integre a la demande de Daniel)
Const DOF_KickbackG = 151, DOF_KickbackD = 152, DOF_SpinnerUSB = 153
Const DOF_NeonRun = 154, DOF_NeonRunGagne = 155, DOF_NeonRunCrash = 156     ' 154 : allume pendant le mini-jeu
Const DOF_Barrage = 157, DOF_Consoles = 158, DOF_Phone = 159, DOF_Borne = 160, DOF_SerieRampes = 161
Const DOF_Nexacore = 162                    ' allume pendant que le NEXACORE monte et tourne (moteur)
Const DOF_Trou = 163, DOF_GameOver = 164, DOF_Credit = 165, DOF_SkillShot = 166
Const DOF_ManetteG = 168, DOF_ManetteD = 169
' v1.17 (Daniel) : manettes retirees du plateau pour le moment (gardees de cote, invisibles et sans collision).
' v1.18 : sans elles, la cible GLITCH des modes RETRO GLITCH et OVERRIDE est le VIRUS mobile (il sort pendant ces modes).
Const MANETTES_ACTIVES = False
Dim GlitchBut : GlitchBut = 3
Const DOF_BilleLanceur = 170                ' allume tant qu'une bille attend dans le couloir du lanceur
Const DOF_StartPossible = 171               ' allume quand on peut lancer une partie (bouton Start)
Const DOF_VagueAttente = 172                ' allume pendant la vague d'attente (table sans credit)
Const DOF_PorteJouet = 173                  ' ouverture de la porte de la borne ou de la trappe du smartphone (vibreur)
Const DOF_BarrageMoteur = 174               ' le barrage se leve ou se baisse (vibreur)
' v0.98 : rubans LED pendant NEON RUN : 175 a 181 = secteur 1 a 7 (allume pendant le secteur, couleur de sa
' grille, bandes qui defilent), 182 / 183 = changement de voie gauche / droite, 184 = obstacle esquive
Const DOF_MJSecteur = 175, DOF_MJVoieG = 182, DOF_MJVoieD = 183, DOF_MJEsquive = 184
Const DOF_Boucle = 185                     ' v1.11 : allume tant que la bille parcourt la boucle RGB (LOOP vert sur le fond)

Dim Controller, B2SOn
B2SOn = False
Dim DOFCom, DOFDirectOn                     ' v0.97 : DOF direct (voir OptDOFDirect)
DOFDirectOn = False
' v0.98 : une impulsion DOF reste allumee 80 ms (au lieu de 1 puis 0 aussitot, que les rubans LED ne voyaient pas)
Const DOF_IMPULSION_MS = 80
Dim DOFImpN(127), DOFImpFin(127), DOFImpNb
DOFImpNb = 0

' v1.26 : reglage du joueur "desactiver B2S" (ForceDisableB2S), lu comme le fait controller.vbs :
' VPX 10.7.4 et plus = VPinballX.ini [Controller] (fonction Setting de VPX), avant = registre.
' controller.vbs n'est pas charge tel quel : il redeclare Controller, B2SOn, DOF... deja dans ce script.
Function B2SInterditParJoueur()
    Dim v
    v = 0
    On Error Resume Next
    If VPBuildVersion >= 10704 Then
        v = CInt(Setting("Controller", "ForceDisableB2S"))
    Else
        v = CInt(CreateObject("WScript.Shell").RegRead("HKEY_CURRENT_USER\SOFTWARE\Visual Pinball\Controller\ForceDisableB2S"))
    End If
    If Err.Number <> 0 Then v = 0
    Err.Clear
    On Error Goto 0
    B2SInterditParJoueur = (v = 1)
End Function

Sub InitB2S()
    ' v1.23 : backglass B2S (DOF par son plugin) ; si B2S n'est pas installe, DOF direct comme avant
    ' v1.26 : B2S desactive par le joueur (ForceDisableB2S = 1) : pas de backglass, DOF direct
    If OptUseB2S = 1 And Not B2SInterditParJoueur() Then
        On Error Resume Next
        Set Controller = CreateObject("B2S.Server")
        If Err.Number = 0 Then
            Controller.B2SName = cGameName
            Controller.Run
            If Err.Number = 0 Then B2SOn = True
        End If
        Err.Clear
        On Error Goto 0
        If B2SOn Then
            tmrB2S.Enabled = True
            Exit Sub
        End If
    End If
    InitDOFDirect
End Sub

' v1.23 : un evenement DOF vers DirectOutput (direct) ou vers le plugin DOF de B2S
Sub DOFEnvoyer(numero, v)
    If Not DOFPermis(numero, v) Then Exit Sub     ' v1.28 : jouets / rubans desactives dans les reglages
    On Error Resume Next
    If DOFDirectOn Then
        DOFCom.UpdateTableElement "E", numero, v
    ElseIf B2SOn Then
        Controller.B2SSetData numero, v
    End If
    Err.Clear
End Sub

' v1.23 (Daniel) : LAMPES DU BACKGLASS B2S (RGB_Override.directb2s, generateurs/backglass.py --b2s).
' Numeros B2SID = backglass.B2S_IDS (1 a 33 ; les evenements DOF commencent a 101). tmrB2S (100 ms)
' calcule l'etat voulu de chaque lampe et n'envoie que les changements.
'   Partie : R G B du titre et voyants de PIX = canaux allumes ; OVERRIDE allume ; NX clignote pendant
'   un mode ou le multiball, allume si le CPU est ouvert ; VIRUS clignote pendant le boss ; anneau RGB
'   qui tourne pendant un multiplicateur de score (clignote en multiball) ; SHOOT AGAIN (ball save,
'   extra ball), TILT, joueur en cours, bille en cours.
'   Attente : titre en chenillard R, G, B, OVERRIDE, tout ; anneau qui tourne ; GAME OVER ;
'   HIGH SCORE pendant les pages des records et la saisie des initiales.
' v1.24 (Daniel) : borne d'arcade 18 et smartphone 19 (clignotent a chaque bille dans le jouet), voyants de
' serie 45-47 / 48-50 (1 par bille d'affilee, tout clignote a 3), multiplicateurs X2-X5 41-44 (clignote pendant
' le flash du DMD, allume pendant les 30 s, clignote les 5 dernieres), vie du virus 51-53 (un voyant perdu par
' coup, qui clignote ; VIRUS ELIMINE = virus, anneau et NX en flash).
Dim B2SEtat(60), B2SPas : B2SPas = 0
Dim B2SRampeFin(2), B2SSerieFin, B2SSerieJouet, B2SCoupFin, B2SElimFin
B2SRampeFin(1) = 0 : B2SRampeFin(2) = 0 : B2SSerieFin = 0 : B2SSerieJouet = 0 : B2SCoupFin = 0 : B2SElimFin = 0
' v1.25 (Daniel) : enseigne ArcadePassion 20 (allumee, clignote avec la borne) ; barrettes RAM H A C K 54-57
' (allumees quand la cible est tombee, flash quand on la touche) ; FLASH de tout le backglass 2 s quand la
' bille descend un couloir du kickback ou quand une bille est perdue (B2SFlash).
Dim B2SRamFin(4), B2SFlashFin : B2SFlashFin = 0
B2SRamFin(1) = 0 : B2SRamFin(2) = 0 : B2SRamFin(3) = 0 : B2SRamFin(4) = 0
Sub B2SFlash(ms)
    If GameTime + ms > B2SFlashFin Then B2SFlashFin = GameTime + ms
End Sub
Sub B2SRaz()
    Dim i
    For i = 0 To 60 : B2SEtat(i) = -1 : Next
End Sub
B2SRaz
Sub B2SLampe(id, allume)
    Dim v
    If allume Then v = 1 Else v = 0
    If B2SEtat(id) = v Then Exit Sub
    B2SEtat(id) = v
    If Not B2SOn Then Exit Sub
    On Error Resume Next
    Controller.B2SSetData id, v
    Err.Clear
End Sub
Sub tmrB2S_Timer()
    Dim i, k, clign, lent, tour, vite, elim, coup, vies
    B2SPas = B2SPas + 1
    clign = (B2SPas Mod 4) < 2
    lent = (B2SPas Mod 10) < 5
    vite = (B2SPas Mod 2) = 0
    tour = (B2SPas \ 2) Mod 3
    elim = GameTime < B2SElimFin
    coup = GameTime < B2SCoupFin
    If GameTime < B2SFlashFin Then                  ' v1.25 : tout le backglass en flash
        For i = 1 To 57
            If (i < 25 Or i > 30) And (i < 34 Or i > 40) Then B2SLampe i, vite     ' numeros des lampes seulement
        Next
        Exit Sub
    End If
    If GameOn Then
        ' v1.25 : barrettes RAM
        For i = 1 To 4
            If GameTime < B2SRamFin(i) Then B2SLampe 53 + i, vite Else B2SLampe 53 + i, DropBas(i)
        Next
        ' v1.24 : jouets des rampes et voyants de serie
        If Not (GameTime < B2SRampeFin(1) Or (GameTime < B2SSerieFin And B2SSerieJouet = 1)) Then B2SLampe 20, True
        For k = 1 To 2
            If GameTime < B2SSerieFin And B2SSerieJouet = k Then
                B2SLampe 17 + k, vite
                If k = 1 Then B2SLampe 20, vite
                For i = 1 To 3 : B2SLampe 41 + 3 * k + i, vite : Next
            Else
                If GameTime < B2SRampeFin(k) Then
                    B2SLampe 17 + k, clign
                    If k = 1 Then B2SLampe 20, clign        ' v1.25 : l'enseigne clignote avec la borne
                Else
                    B2SLampe 17 + k, (SerieRampe = k And SerieNb > 0)
                End If
                For i = 1 To 3 : B2SLampe 41 + 3 * k + i, (SerieRampe = k And SerieNb >= i) : Next
            End If
        Next
        ' multiplicateurs X2 a X5
        For i = 2 To 5
            If tmrFlashDMD.Enabled And FlashType = 2 Then
                B2SLampe 39 + i, (FlashN = i) And vite
            ElseIf MultJeu = i Then
                If MultReste <= 5 Then B2SLampe 39 + i, clign Else B2SLampe 39 + i, True
            Else
                B2SLampe 39 + i, False
            End If
        Next
        ' vie du virus
        vies = VIRUS_COUPS - VirusCoups
        For i = 1 To 3
            If elim Then
                B2SLampe 50 + i, vite
            ElseIf VirusEtat >= 1 And VirusEtat <= 3 Then
                If coup And i = vies + 1 Then B2SLampe 50 + i, vite Else B2SLampe 50 + i, (i <= vies)
            Else
                B2SLampe 50 + i, False
            End If
        Next
        For i = 1 To 3
            B2SLampe i, Canal(i)
            B2SLampe 7 + i, Canal(i)
        Next
        If ModeActif = 8 Then B2SLampe 4, clign Else B2SLampe 4, True
        If elim Then
            B2SLampe 5, vite
        ElseIf ModeActif > 0 Or MultiballActif Then
            B2SLampe 5, clign
        Else
            B2SLampe 5, CPUOuvert
        End If
        If elim Or coup Then
            B2SLampe 6, vite
        Else
            B2SLampe 6, (VirusEtat > 0) And clign
        End If
        If tmrFlashDMD.Enabled And FlashType = 1 Then B2SLampe 7, clign Else B2SLampe 7, True
        For i = 0 To 2
            If elim Then
                B2SLampe 11 + i, vite
            ElseIf MultJeu > 1 Then
                B2SLampe 11 + i, (tour = i)
            Else
                B2SLampe 11 + i, MultiballActif And clign
            End If
        Next
        B2SLampe 14, BallSaveActif Or ExtraBalls > 0
        B2SLampe 15, False
        B2SLampe 16, Tilted
        B2SLampe 17, False
        For i = 1 To 4 : B2SLampe 20 + i, (i = CurPlayer) : Next
        For i = 1 To 3 : B2SLampe 30 + i, (i = CurBall) : Next
    Else
        k = (B2SPas \ 4) Mod 5
        For i = 1 To 3
            B2SLampe i, (k = i - 1) Or k = 4
            B2SLampe 7 + i, (k = i - 1) Or k = 4
        Next
        B2SLampe 4, k >= 3
        B2SLampe 5, lent
        B2SLampe 6, False
        B2SLampe 7, True
        For i = 0 To 2 : B2SLampe 11 + i, (tour = i) : Next
        B2SLampe 14, False
        B2SLampe 15, Not SaisieHS
        B2SLampe 16, False
        B2SLampe 17, SaisieHS Or AttractPage = 2 Or AttractPage = 3
        For i = 1 To 4 : B2SLampe 20 + i, False : Next
        For i = 1 To 3 : B2SLampe 30 + i, False : Next
        k = (B2SPas \ 10) Mod 2                        ' v1.24 : borne et smartphone en alternance
        B2SLampe 18, k = 0
        B2SLampe 19, k = 1
        For i = 45 To 53 : B2SLampe i, False : Next
        B2SLampe 20, True                                ' v1.25 : enseigne allumee, barrettes en chenillard
        k = (B2SPas \ 3) Mod 6
        For i = 1 To 4 : B2SLampe 53 + i, (k = i - 1) Or k >= 4 : Next
        k = (B2SPas \ 3) Mod 4                         ' multiplicateurs en chenillard
        For i = 0 To 3 : B2SLampe 41 + i, (k = i) : Next
    End If
End Sub

' v0.97 : bouton Start allume (clignotant, voir DOF_RGBOverride.txt) quand une partie peut etre lancee
Sub MajDOFStart()
    If Not GameOn And Credits >= CreditsPartie Then DOF DOF_StartPossible, 1 Else DOF DOF_StartPossible, 0
End Sub

' v0.97 : DOF sans B2S : meme configuration que les tables lancees par B2S (GlobalConfig_B2SServer.xml)
Sub InitDOFDirect()
    If OptDOFDirect = 0 Then Exit Sub
    On Error Resume Next
    Set DOFCom = CreateObject("DirectOutput.ComObject")
    If Err.Number <> 0 Then
        Err.Clear
        Exit Sub
    End If
    DOFCom.Init "B2SServer", Table1.Filename & ".vpx", cGameName
    If Err.Number = 0 Then DOFDirectOn = True
    Err.Clear
End Sub

' v0.98 : impulsion tenue DOF_IMPULSION_MS puis eteinte par tmrDOFImp (deja en cours : prolongee)
Sub DOFImpulsion(numero)
    DOFImpulsionMs numero, DOF_IMPULSION_MS
End Sub

Sub DOFImpulsionMs(numero, ms)
    Dim i
    If Not DOFDirectOn And Not B2SOn Then Exit Sub
    If Not DOFPermis(numero, 1) Then Exit Sub
    For i = 0 To DOFImpNb - 1
        If DOFImpN(i) = numero Then
            If DOFImpFin(i) < GameTime + ms Then DOFImpFin(i) = GameTime + ms
            Exit Sub
        End If
    Next
    DOFEnvoyer numero, 1
    If DOFImpNb > 127 Then                   ' liste pleine (n'arrive pas) : impulsion breve
        DOFEnvoyer numero, 0
        Exit Sub
    End If
    DOFImpN(DOFImpNb) = numero : DOFImpFin(DOFImpNb) = GameTime + ms
    DOFImpNb = DOFImpNb + 1
    tmrDOFImp.Enabled = True
End Sub

Sub tmrDOFImp_Timer()
    Dim i, j
    On Error Resume Next
    i = 0
    Do While i < DOFImpNb
        If GameTime >= DOFImpFin(i) Then
            DOFEnvoyer DOFImpN(i), 0
            For j = i To DOFImpNb - 2 : DOFImpN(j) = DOFImpN(j + 1) : DOFImpFin(j) = DOFImpFin(j + 1) : Next
            DOFImpNb = DOFImpNb - 1
        Else
            i = i + 1
        End If
    Loop
    If DOFImpNb = 0 Then tmrDOFImp.Enabled = False
    Err.Clear
End Sub

'==============================================================================
' v0.99 : RUBANS LED ANIMES PAR LA TABLE (demande de Daniel). Chaque evenement allume un petit morceau
' d'un ruban (lignes dans generateurs/dof_config.py) ; le script choisit lesquels et quand :
'   - bille au lanceur : les 12 LED de l'avant des cotes se remplissent puis se vident en violet, en boucle ;
'   - la bille est suivie sur le cote ou elle passe (couloir du lanceur, orbites et tunnels USB / BRUTE FORCE)
'     et sur la rangee du bas du fond (BackBoard) quand elle passe tout en haut du plateau ;
'   - kickback : 3 LED rouges filent de l'avant a l'arriere des deux cotes ;
'   - couloirs R G B du haut : les anneaux des haut-parleurs tournent a la couleur du couloir ;
'     bille dans la borne ou le smartphone : ils tournent en bleu.
'==============================================================================
Const LED_SUIVI_G = 301, LED_SUIVI_D = 331  ' 28 morceaux de 3 LED par cote (0 = avant de la caisse)
Const LED_KICK = 361                        ' 28 morceaux, rouge, les deux cotes
Const LED_FOND = 391                        ' 16 morceaux de la rangee du bas du fond (0 = gauche)
Const LED_VIOLET = 411                      ' 12 LED de l'avant des cotes (0 = la plus en avant)
Const LED_HP = 431                          ' anneaux des haut-parleurs : 21 positions, +30 par couleur (R, V, B)
Const LED_RAM = 521                         ' 521 a 524 : barrette H rouge, A verte, C bleue, K blanche
Const LED_SLING_G = 531, LED_SLING_D = 561 ' v0.99 : couloirs derriere les slingshots : 6 LED rouges, 28 morceaux par cote
Const LED_TUNNEL = 590                     ' v0.99 : 591 / 592 = bille dans le tunnel gauche / droit : le reste du ruban de ce cote s'eteint
Const LED_NB_COTE = 28, LED_NB_FOND = 16, LED_NB_HP = 21
Const LED_TOUR_MS = 1600                    ' duree de la rotation des haut-parleurs
Dim LedKickPos, LedHPCoul, LedHPPos, LedHPFin, LedViolet, LedVioletPas, LedVioletTop
LedKickPos = -1 : LedHPCoul = -1 : LedViolet = False : LedVioletPas = 0 : LedVioletTop = 0
Dim LedSlingPos(2) : LedSlingPos(1) = -1 : LedSlingPos(2) = -1
Dim LedTunnelFin(2), LedTunnelOn(2) : LedTunnelFin(1) = 0 : LedTunnelFin(2) = 0 : LedTunnelOn(1) = False : LedTunnelOn(2) = False

Function LedSegment(y)
    Dim s
    s = Int((1 - y / 2162) * LED_NB_COTE)
    If s < 0 Then s = 0
    If s > LED_NB_COTE - 1 Then s = LED_NB_COTE - 1
    LedSegment = s
End Function

' la bille allume le morceau de ruban qui correspond a sa position (s'eteint en fondu derriere elle)
Sub LedSuivreBille(b)
    Dim s
    ' v0.99 (Daniel) : dans les orbites, seules les LED en face des tunnels s'allument (memes zones que les
    ' arceaux : tmrArceaux), au moment ou la bille passe dessous
    If b.X > 895 And b.VelY < -1 And b.Y > 160 Then
        DOFImpulsionMs LED_SUIVI_D + LedSegment(b.Y), 60      ' bille tiree : couloir du lanceur
    ElseIf b.Y > 610 And b.Y < 1100 And Abs(b.X - 860.5) < 40 Then
        DOFImpulsionMs LED_SUIVI_D + LedSegment(b.Y), 60      ' tunnel BRUTE FORCE (droite)
        LedTunnelFin(2) = GameTime + 250
    ElseIf b.Y > 610 And b.Y < 1100 And Abs(b.X - 35) < 40 Then
        DOFImpulsionMs LED_SUIVI_G + LedSegment(b.Y), 60      ' tunnel USB (gauche)
        LedTunnelFin(1) = GameTime + 250
    ElseIf b.Y < 175 Then
        s = Int(b.X / 952 * LED_NB_FOND)                       ' tout en haut : rangee du bas du fond
        If s < 0 Then s = 0
        If s > LED_NB_FOND - 1 Then s = LED_NB_FOND - 1
        DOFImpulsionMs LED_FOND + s, 60
    End If
End Sub

Sub LedKickback()
    LedKickPos = 0
End Sub

' v0.99 : bille dans un couloir derriere un slingshot (1 gauche, 2 droite) : 6 LED rouges descendent du milieu
' du ruban de ce cote jusqu'en bas (avant de la caisse)
Sub LedSling(cote)
    If ActiveBall.VelY > 0 Then LedSlingPos(cote) = LED_NB_COTE / 2
End Sub

' c : 0 rouge, 1 vert, 2 bleu
Sub LedHP(c)
    LedHPCoul = c : LedHPPos = 0 : LedHPFin = GameTime + LED_TOUR_MS
End Sub

Sub LedLanceur(actif)
    Dim i
    If actif = LedViolet Then Exit Sub
    LedViolet = actif : LedVioletPas = 0 : LedVioletTop = 0
    If Not actif Then
        For i = 0 To 11 : DOF LED_VIOLET + i, 0 : Next
    End If
End Sub

Sub tmrLed_Timer()
    Dim b
    ' v1.00 : la coque rouge lumineuse de l'embout suit la tirette (Position 0..25 sur la course de 130)
    PlungerLueur.TransY = 5.2 * Plunger.Position : PlungerHalo.TransY = PlungerLueur.TransY
    If Not DOFDirectOn And Not B2SOn Then Exit Sub     ' v1.27 : aussi quand DOF passe par B2S (oubli de la v1.23)
    If GameOn And Not Tilted And MJEtat = 0 Then
        For Each b In GetBalls : LedSuivreBille b : Next
    End If
    If LedKickPos >= 0 Then                 ' kickback : 3 LED rouges, toute la longueur en 0,5 s
        DOFImpulsionMs LED_KICK + Int(LedKickPos), 40
        LedKickPos = LedKickPos + 1.2
        If LedKickPos >= LED_NB_COTE Then LedKickPos = -1
    End If
    Dim c, base
    For c = 1 To 2                          ' bille dans un tunnel : seul son trait reste visible de ce cote
        If (GameTime < LedTunnelFin(c)) <> LedTunnelOn(c) Then
            LedTunnelOn(c) = Not LedTunnelOn(c)
            If LedTunnelOn(c) Then DOF LED_TUNNEL + c, 1 Else DOF LED_TUNNEL + c, 0
        End If
    Next
    For c = 1 To 2
        If LedSlingPos(c) >= 0 Then         ' 2 morceaux de 3 LED, du milieu vers le bas en 0,4 s
            If c = 1 Then base = LED_SLING_G Else base = LED_SLING_D
            DOFImpulsionMs base + Int(LedSlingPos(c)), 40
            If Int(LedSlingPos(c)) + 1 < LED_NB_COTE Then DOFImpulsionMs base + Int(LedSlingPos(c)) + 1, 40
            LedSlingPos(c) = LedSlingPos(c) - 0.7
            If LedSlingPos(c) < 0 Then LedSlingPos(c) = -1
        End If
    Next
    If LedHPCoul >= 0 Then                  ' haut-parleurs : un trait de lumiere fait le tour
        DOFImpulsionMs LED_HP + 30 * LedHPCoul + (Int(LedHPPos) Mod LED_NB_HP), 40
        LedHPPos = LedHPPos + 0.6
        If GameTime > LedHPFin Then LedHPCoul = -1
    End If
    If LedViolet Then                       ' bille au lanceur : remplissage puis vidage, toutes les 80 ms
        LedVioletTop = LedVioletTop + 1
        If LedVioletTop >= 4 Then
            LedVioletTop = 0
            If LedVioletPas < 12 Then
                DOF LED_VIOLET + LedVioletPas, 1
            ElseIf LedVioletPas >= 15 And LedVioletPas < 27 Then
                DOF LED_VIOLET + 26 - LedVioletPas, 0
            End If
            LedVioletPas = (LedVioletPas + 1) Mod 30
        End If
    End If
End Sub

' etat : 0 = eteint, 1 = allume, 2 = impulsion
Sub DOF(numero, etat)
    If Not DOFPermis(numero, etat) Then Exit Sub
    If DOFDirectOn Then
        On Error Resume Next
        If etat = 2 Then
            DOFImpulsion numero
        Else
            DOFCom.UpdateTableElement "E", numero, etat
        End If
        Err.Clear
        Exit Sub
    End If
    If Not B2SOn Then Exit Sub
    On Error Resume Next
    If etat = 2 Then
        DOFImpulsion numero                 ' v1.23 : tenue 80 ms, comme en DOF direct (rubans LED)
    Else
        Controller.B2SSetData numero, etat
    End If
    Err.Clear
End Sub

'==============================================================================
' 3. AFFICHAGE : FlexDMD (128 x 75 couleur) avec repli sur des textes de la table
' v1.04 (Daniel) : DMD plein ecran. L'ecran DMD du pincab fait 1024 x 600 : la table dessine 128 x 75 points
' (memes proportions) et la section [dan_rgboverride] de VPinMAME\DmdDevice.ini ouvre le DMD virtuel sur
' tout l'ecran (4480, 0, 1024 x 600). Les autres tables gardent leur bande 128 x 32.
'==============================================================================
Const DMD_H = 75
Dim FlexDMD, UseFlex, FntGros, FntMoyen, FntPetit, FntMini
Dim FntScore, FntG24, FntGrosM, FntJaune, FntCyan                 ' v1.04
Dim FntFlashR, FntFlashJ                                          ' v1.21 : BILLE PERDUE en flash
Dim FntFlashC, FntFlashV                                          ' v1.22 : annonces des combos (cyan / violet)
Dim MultImgs(5, 1), MultPret : MultPret = False                   ' v1.22 : X2..X5 geants, bleu (0) / violet (1)
Dim LblHaut, LblScore, LblBas, LblMsg1, LblMsg2
Dim LblL1, LblL2, LblL3, LblHS(4)                                 ' v1.04 : lignes d'infos, tableau des records
Dim MsgActif, TextesSecours
UseFlex = False
TextesSecours = False
MsgActif = False

Sub InitDMD()
    On Error Resume Next
    Set FlexDMD = CreateObject("FlexDMD.FlexDMD")
    If Err.Number <> 0 Then
        Err.Clear
        UseFlex = False
        Exit Sub
    End If
    FlexDMD.GameName = cGameName
    FlexDMD.RenderMode = 2            ' DMD couleur (RGB)
    FlexDMD.Width = 128
    FlexDMD.Height = DMD_H
    FlexDMD.Clear = True
    FlexDMD.Run = True
    Set FntGros  = FlexDMD.NewFont("FlexDMD.Resources.udmd-f7by13.fnt", RGB(0, 240, 255), RGB(0, 0, 0), 0)
    Set FntMoyen = FlexDMD.NewFont("FlexDMD.Resources.udmd-f6by12.fnt", RGB(255, 60, 240), RGB(0, 0, 0), 0)
    Set FntPetit = FlexDMD.NewFont("FlexDMD.Resources.udmd-f5by7.fnt", RGB(255, 255, 255), RGB(0, 0, 0), 0)
    Set FntMini  = FlexDMD.NewFont("FlexDMD.Resources.udmd-f4by5.fnt", RGB(255, 255, 255), RGB(0, 0, 0), 0)    ' v0.97 : textes longs
    Set FntScore = FlexDMD.NewFont("FlexDMD.Resources.udmd-f14by26.fnt", RGB(0, 240, 255), RGB(0, 0, 0), 0)    ' v1.04
    Set FntG24   = FlexDMD.NewFont("FlexDMD.Resources.udmd-f12by24.fnt", RGB(0, 240, 255), RGB(0, 0, 0), 0)
    Set FntGrosM = FlexDMD.NewFont("FlexDMD.Resources.udmd-f7by13.fnt", RGB(255, 60, 240), RGB(0, 0, 0), 0)
    Set FntJaune = FlexDMD.NewFont("FlexDMD.Resources.udmd-f5by7.fnt", RGB(255, 210, 40), RGB(0, 0, 0), 0)
    Set FntCyan  = FlexDMD.NewFont("FlexDMD.Resources.udmd-f5by7.fnt", RGB(0, 220, 255), RGB(0, 0, 0), 0)
    Set FntFlashR = FlexDMD.NewFont("FlexDMD.Resources.udmd-f12by24.fnt", RGB(255, 40, 60), RGB(0, 0, 0), 0)    ' v1.21
    Set FntFlashJ = FlexDMD.NewFont("FlexDMD.Resources.udmd-f12by24.fnt", RGB(255, 220, 40), RGB(0, 0, 0), 0)
    Set FntFlashC = FlexDMD.NewFont("FlexDMD.Resources.udmd-f12by24.fnt", RGB(40, 200, 255), RGB(0, 0, 0), 0)     ' v1.22
    Set FntFlashV = FlexDMD.NewFont("FlexDMD.Resources.udmd-f12by24.fnt", RGB(200, 60, 255), RGB(0, 0, 0), 0)
    Set LblHaut  = FlexDMD.NewLabel("Haut", FntPetit, " ")
    Set LblScore = FlexDMD.NewLabel("Score", FntGros, "0")
    Set LblBas   = FlexDMD.NewLabel("Bas", FntPetit, " ")
    Set LblMsg1  = FlexDMD.NewLabel("Msg1", FntGros, " ")
    Set LblMsg2  = FlexDMD.NewLabel("Msg2", FntMoyen, " ")
    Set LblL1    = FlexDMD.NewLabel("L1", FntPetit, " ")
    Set LblL2    = FlexDMD.NewLabel("L2", FntPetit, " ")
    Set LblL3    = FlexDMD.NewLabel("L3", FntCyan, " ")
    Dim iHS
    For iHS = 0 To 4 : Set LblHS(iHS) = FlexDMD.NewLabel("HS" & iHS, FntJaune, " ") : Next
    FlexDMD.TableFile = Table1.Filename & ".vpx"       ' v1.03 : images du fond lues dans la table
    InitFonds                           ' v1.03 : fond anime, ajoute AVANT les textes (dessine dessous)
    ' Le rendu tourne sur un autre thread : verrouiller la scene pendant l'ajout des acteurs.
    FlexDMD.LockRenderThread
    FlexDMD.Stage.AddActor LblHaut
    FlexDMD.Stage.AddActor LblScore
    FlexDMD.Stage.AddActor LblBas
    FlexDMD.Stage.AddActor LblMsg1
    FlexDMD.Stage.AddActor LblMsg2
    FlexDMD.Stage.AddActor LblL1
    FlexDMD.Stage.AddActor LblL2
    FlexDMD.Stage.AddActor LblL3
    For iHS = 0 To 4 : FlexDMD.Stage.AddActor LblHS(iHS) : LblHS(iHS).Visible = False : Next
    LblL1.Visible = False : LblL2.Visible = False : LblL3.Visible = False
    FlexDMD.UnlockRenderThread
    If Err.Number <> 0 Then
        Err.Clear
        FlexDMD.Run = False
        UseFlex = False
        Exit Sub
    End If
    UseFlex = True
    InitMiniJeu                         ' v0.97 : acteurs du mini-jeu NEON RUN
    InitAnims                           ' v1.01 : animations couleur (apres le mini-jeu : TableFile)
    InitMultImgs                        ' v1.22 : multiplicateur plein ecran (par-dessus tout)
    InitVoile                           ' v1.28 : voile de luminosite, au-dessus de tout
End Sub

' v1.22 : images dmd_mult_<n>_<b|v> (generateurs/dmd_mult.py), plein ecran, ajoutees en dernier (au-dessus)
Sub InitMultImgs()
    Dim n, c
    On Error Resume Next
    FlexDMD.LockRenderThread
    For n = 2 To 5
        For c = 0 To 1
            Set MultImgs(n, c) = FlexDMD.NewImage("Mult" & n & c, "VPX.dmd_mult_" & n & "_" & Mid("bv", c + 1, 1))
            MultImgs(n, c).SetBounds 0, 0, 128, DMD_H
            MultImgs(n, c).Visible = False
            FlexDMD.Stage.AddActor MultImgs(n, c)
        Next
    Next
    FlexDMD.UnlockRenderThread
    MultPret = (Err.Number = 0)
    Err.Clear
End Sub
Sub MultCacher()
    Dim n
    If Not MultPret Then Exit Sub
    For n = 2 To 5 : MultImgs(n, 0).Visible = False : MultImgs(n, 1).Visible = False : Next
End Sub

Sub StopDMD()
    If Not UseFlex Then Exit Sub
    On Error Resume Next
    FlexDMD.Run = False
    Err.Clear
End Sub

' v0.97 : le texte doit tenir en entier dans les 128 pixels du DMD (meme rendu sur ecran virtuel, PinDMD,
' Pin2DMD... : tous en 128 x 32). Les polices FlexDMD sont a chasse fixe : on prend la plus grande dont
' l'avance (pixels par caractere) x longueur tient dans 128 ; en dernier recours le texte est coupe.
Sub TexteAjuste(lbl, ByVal txt, polices, avances)
    Dim i, n
    txt = Tr(txt)                           ' v1.28 : langue choisie dans les reglages
    n = UBound(polices)
    For i = 0 To n
        If LargTexte(txt, avances(i)) <= 128 Or i = n Then Exit For
    Next
    lbl.Font = polices(i)                   ' FlexDMD : Font s'affecte sans Set (Set -> erreur 424, masquee avant la v0.97)
    If LargTexte(txt, avances(i)) > 128 Then txt = Left(txt, 128 \ avances(i))
    lbl.Text = txt
End Sub

' v1.04 : largeur en points d'un texte (polices FlexDMD a chasse fixe, sauf virgule et point plus etroits)
Function LargTexte(txt, adv)
    Dim i, nv, c
    nv = 0
    For i = 1 To Len(txt)
        c = Mid(txt, i, 1)
        If c = "," Or c = "." Then nv = nv + 1
    Next
    Select Case adv
        Case 15, 13 : c = 7
        Case 8, 7 : c = 4
        Case 6 : c = 3
        Case 5 : c = 2
        Case Else : c = adv
    End Select
    LargTexte = (Len(txt) - nv) * adv + nv * c
End Function

' v1.04 : cache tous les textes de l'ecran (chaque ecran affiche ensuite les siens)
Sub CacherTextes()
    Dim i
    LblHaut.Visible = False : LblScore.Visible = False : LblBas.Visible = False
    LblMsg1.Visible = False : LblMsg2.Visible = False
    LblL1.Visible = False : LblL2.Visible = False : LblL3.Visible = False
    For i = 0 To 4 : LblHS(i).Visible = False : Next
End Sub

' Ecran a deux lignes (texte libre) ; v1.04 : plein ecran (128 x 75), grandes polices
Sub DMDEcran(ligne1, ligne2)
    If FacActif Then Exit Sub               ' v1.28 : le menu des reglages occupe l'ecran
    AnimCouper                              ' v1.01 : un ecran texte direct coupe l'animation
    If UseFlex Then
        On Error Resume Next
        FlexDMD.LockRenderThread
        CacherTextes
        LblMsg1.Visible = True : LblMsg2.Visible = True
        ' police adaptee a la longueur du texte (128 pixels de large)
        TexteAjuste LblMsg1, ligne1, Array(FntG24, FntGros, FntMoyen, FntPetit, FntMini), Array(13, 8, 7, 6, 5)
        TexteAjuste LblMsg2, ligne2, Array(FntGrosM, FntMoyen, FntPetit, FntMini), Array(8, 7, 6, 5)
        If Not GameOn Then                  ' v1.14 : hors partie, le petit jeu de PIX occupe les lignes 48 a 74
            If ligne2 = "" Then LblMsg1.SetAlignedPosition 64, 23, 4 Else LblMsg1.SetAlignedPosition 64, 15, 4
            LblMsg2.SetAlignedPosition 64, 39, 4
        ElseIf ligne2 = "" Then
            LblMsg1.SetAlignedPosition 64, 37, 4
        Else
            LblMsg1.SetAlignedPosition 64, 24, 4
        End If
        If GameOn Then LblMsg2.SetAlignedPosition 64, 57, 4
        FlexDMD.UnlockRenderThread
        Err.Clear
    End If
    If TextesSecours Then
        DMDLigne1.Text = Tr(ligne1)
        DMDLigne2.Text = Tr(ligne2)
    End If
End Sub

' Ecran de jeu : joueur / balle en haut, score au centre, info en bas
Sub DMDScore()
    If MsgActif Or FacActif Then Exit Sub
    Dim haut, bas
    haut = "JOUEUR " & CurPlayer & "    BALLE " & CurBall
    bas = InfoCanaux()
    If UseFlex Then
        On Error Resume Next
        FlexDMD.LockRenderThread
        ' v1.21 (Daniel) : pendant la partie, seulement le score du joueur, en grand au centre (plus de
        ' joueur / balle, record, infos RGB, HACK / credits)
        CacherTextes
        LblScore.Visible = True
        TexteAjuste LblScore, FormatScore(Score(CurPlayer)), Array(FntScore, FntG24, FntGros, FntMoyen), Array(15, 13, 8, 7)
        LblScore.SetAlignedPosition 64, 37, 4
        FlexDMD.UnlockRenderThread
        Err.Clear
    End If
    If TextesSecours Then
        DMDLigne1.Text = FormatScore(Score(CurPlayer))
        DMDLigne2.Text = ""
    End If
End Sub

' v1.04 : lignes sous le score : scores des autres joueurs (2 par ligne) ; seul : le record a battre
Function LigneJoueurs(n)
    Dim i, t, nb, s
    s = ""
    If NbJoueurs <= 1 Then
        If n = 0 Then s = "RECORD  " & HSNom(1) & "  " & FormatScore(HSScore(1))
        If n = 1 And ExtraBalls > 0 Then s = "EXTRA BALL x" & ExtraBalls
        LigneJoueurs = s
        Exit Function
    End If
    nb = 0
    For i = 1 To NbJoueurs
        If i <> CurPlayer Then
            If nb \ 2 = n Then
                t = "J" & i & " " & FormatScore(Score(i))
                If s = "" Then
                    s = t
                ElseIf LargTexte(s & "   " & t, 5) <= 128 Then
                    s = s & "   " & t
                Else
                    s = s & " " & t                 ' v1.14 : gros scores : la ligne n'est plus coupee
                End If
            End If
            nb = nb + 1
        End If
    Next
    LigneJoueurs = s
End Function

' Message temporaire (duree en ms), puis retour a l'ecran de jeu
Sub DMDMessage(ligne1, ligne2, duree)
    If tmrFlashDMD.Enabled Then Exit Sub    ' v1.21 : rien ne coupe le flash BILLE PERDUE
    MsgL1 = ligne1 : MsgL2 = ligne2 : MsgDuree = duree
    If AnimEnCours >= 0 Then AnimMsgAttente = True : Exit Sub     ' v1.01 : affiche apres l'animation en cours
    MsgActif = True
    DMDEcran ligne1, ligne2
    tmrMessage.Enabled = False
    tmrMessage.Interval = duree
    tmrMessage.Enabled = True
End Sub

' v1.21 (Daniel) : bille perdue : "BILLE PERDUE ! ESSAIE ENCORE !" en tres gros, en flash rapide
' (allume / eteint toutes les 100 ms), deux ecrans en alternance (BILLE PERDUE ! / ESSAIE ENCORE !), 3,2 s.
Const FLASH_PAS = 32
' v1.22 (Daniel) : multiplicateur de score : annonce du combo en flash (cyan / violet, 1,6 s ; 3 BILLES !...),
' puis X2..X5 geant sur tout l'ecran, qui flashe bleu / noir / violet / noir toutes les 100 ms (2,4 s) ;
' les lumieres du plateau clignotent avec. Puis "SCORE Xn / 30 SECONDES".
Const FLASH_ANNONCE = 16, FLASH_MULT = 24
Dim FlashPas, FlashType, FlashFin, FlashA, FlashN, FlashT1, FlashT2
FlashPas = 0 : FlashType = 1 : FlashFin = FLASH_PAS : FlashA = 0 : FlashN = 0
Sub DMDFlashPerdue()
    FlashType = 1 : FlashFin = FLASH_PAS : FlashA = 0
    DMDFlashLancer
End Sub
Sub DMDFlashMult(n, t1, t2)
    FlashType = 2 : FlashN = n : FlashT1 = t1 : FlashT2 = t2
    If t1 = "" Then FlashA = 0 Else FlashA = FLASH_ANNONCE
    FlashFin = FlashA + FLASH_MULT
    DMDFlashLancer
End Sub
Sub DMDFlashLancer()
    AnimCouper
    tmrMessage.Enabled = False : tmrSequence.Enabled = False
    MsgActif = True : FlashPas = 0
    DMDFlashMontrer
    tmrFlashDMD.Enabled = False
    tmrFlashDMD.Enabled = True
End Sub
Sub DMDFlashMontrer()
    Dim l1, l2, k, c
    If FlashType = 1 Then
        If (FlashPas \ 8) Mod 2 = 0 Then l1 = "BILLE" : l2 = "PERDUE !" Else l1 = "ESSAIE" : l2 = "ENCORE !"
    Else
        l1 = FlashT1 : l2 = FlashT2
        FlashLumieres
    End If
    If UseFlex Then
        On Error Resume Next
        FlexDMD.LockRenderThread
        CacherTextes
        MultCacher
        If FlashType = 1 Then
            If FlashPas Mod 2 = 0 Then
                LblMsg1.Font = FntFlashR : LblMsg2.Font = FntFlashJ
                LblMsg1.Text = Tr(l1) : LblMsg2.Text = Tr(l2)
                LblMsg1.SetAlignedPosition 64, 21, 4
                LblMsg2.SetAlignedPosition 64, 52, 4
                LblMsg1.Visible = True : LblMsg2.Visible = True
            End If
        ElseIf FlashPas < FlashA Then           ' annonce : couleurs croisees qui s'inversent a chaque flash
            If FlashPas Mod 2 = 0 Then
                If (FlashPas \ 2) Mod 2 = 0 Then
                    TexteAjuste LblMsg1, l1, Array(FntFlashC, FntGros, FntPetit), Array(13, 8, 6)
                    TexteAjuste LblMsg2, l2, Array(FntFlashV, FntGrosM, FntPetit), Array(13, 8, 6)
                Else
                    TexteAjuste LblMsg1, l1, Array(FntFlashV, FntGrosM, FntPetit), Array(13, 8, 6)
                    TexteAjuste LblMsg2, l2, Array(FntFlashC, FntGros, FntPetit), Array(13, 8, 6)
                End If
                LblMsg1.SetAlignedPosition 64, 21, 4
                LblMsg2.SetAlignedPosition 64, 52, 4
                LblMsg1.Visible = True : LblMsg2.Visible = True
            End If
        Else                                    ' X2..X5 geant : bleu, noir, violet, noir
            k = (FlashPas - FlashA) Mod 4
            If MultPret And (k = 0 Or k = 2) Then
                If k = 0 Then c = 0 Else c = 1
                MultImgs(FlashN, c).Visible = True
            End If
        End If
        FlexDMD.UnlockRenderThread
        Err.Clear
    End If
    If TextesSecours Then
        If FlashPas Mod 2 = 1 Then
            DMDLigne1.Text = "" : DMDLigne2.Text = ""
        ElseIf FlashType = 1 Then
            DMDLigne1.Text = "BILLE PERDUE !" : DMDLigne2.Text = "ESSAIE ENCORE !"
        ElseIf FlashPas < FlashA Then
            DMDLigne1.Text = l1 : DMDLigne2.Text = l2
        Else
            DMDLigne1.Text = "SCORE X" & FlashN : DMDLigne2.Text = ""
        End If
    End If
End Sub
' v1.22 : toutes les lumieres du plateau clignotent avec le flash du multiplicateur
Sub FlashLumieres()
    Dim i
    On Error Resume Next
    For i = 0 To UBound(LumieresJeu)
        LumieresJeu(i).State = (FlashPas + 1) Mod 2
    Next
    Err.Clear
End Sub
Sub tmrFlashDMD_Timer()
    FlashPas = FlashPas + 1
    If FlashPas < FlashFin Then
        DMDFlashMontrer
        Exit Sub
    End If
    tmrFlashDMD.Enabled = False
    MsgActif = False
    If UseFlex Then
        On Error Resume Next
        FlexDMD.LockRenderThread
        MultCacher
        FlexDMD.UnlockRenderThread
        Err.Clear
    End If
    If FlashType = 2 Then
        MajLumieres
        If GameOn Then DMDMessage "SCORE X" & FlashN, MULT_DUREE & " SECONDES", 1500
    ElseIf GameOn Then
        DMDScore
    End If
End Sub

' v0.92 : suite de messages (explication d'une mission) : un ecran toutes les `ms` millisecondes
Dim SeqL1, SeqL2, SeqPas
Sub DMDSequence(l1, l2, ms)
    SeqL1 = l1 : SeqL2 = l2 : SeqPas = 0
    tmrSequence.Enabled = False
    tmrSequence.Interval = ms
    SequenceSuivante
    tmrSequence.Enabled = True
End Sub
Sub SequenceSuivante()
    If SeqPas > UBound(SeqL1) Then tmrSequence.Enabled = False : Exit Sub
    DMDMessage SeqL1(SeqPas), SeqL2(SeqPas), tmrSequence.Interval + 150
    SeqPas = SeqPas + 1
End Sub
Sub tmrSequence_Timer() : SequenceSuivante : End Sub

'==============================================================================
' v1.01 (Daniel) : ANIMATIONS COULEUR DU DMD, comme sur les vrais flippers. Chaque element touche (bumpers,
' couloirs, barrettes RAM, CPU, cartouche, manettes, tunnels, boucle, borne, smartphone, kickback...) joue une
' courte animation en pixel art multicolore (images dmd_a_<nom>_<k> : generateurs/dmd_anims.py), puis le
' message texte habituel s'affiche (mis en attente pendant l'animation).
' Priorite : 1 = petits effets (bumpers, tunnels : ne coupent rien, pas de redemarrage en rafale),
' 2 = couloirs et cibles, 3 = trous et rampes, 4 = multiball / jackpot / extra ball.
'==============================================================================
Dim AnimNoms : AnimNoms = Array("bump_r", "bump_g", "bump_b", "canal_r", "canal_g", "canal_b", "ram_h", "ram_a", "ram_c", "ram_k", "hack", "cpu", "cartouche", "manette", "usb", "brute", "boucle", "upload", "phone", "kickback", "console", "combo", "multiball", "jackpot", "extraball", "ordi", "punch", "sms", "appel", "perdue", "piece")
Dim AnimNb : AnimNb = Array(10, 10, 10, 12, 12, 12, 12, 12, 12, 12, 16, 14, 14, 12, 10, 12, 12, 14, 14, 10, 12, 10, 16, 16, 14, 14, 16, 14, 16, 16, 50)
Const ANIM_TENUE = 4                    ' la derniere image reste 4 x 60 ms
Dim AnimImgs(), AnimDebut(), AnimGroupe, AnimPret, AnimEnCours, AnimPas, AnimPrio, AnimVue
Dim AnimMsgAttente, MsgL1, MsgL2, MsgDuree, AnimSuite, AnimSuitePrio
Dim LblAHaut, LblAInfo, LblAScore                                 ' v1.04
AnimPret = False : AnimEnCours = -1 : AnimVue = -1 : AnimMsgAttente = False : AnimSuite = ""

' v1.02 : animation jouee juste apres celle en cours (rampe puis entree dans la borne / le smartphone)
Sub DMDAnimSuite(nom, prio)
    If AnimEnCours >= 0 Then
        AnimSuite = nom : AnimSuitePrio = prio
    Else
        DMDAnim nom, prio
    End If
End Sub

Sub InitAnims()
    Dim a, k, n
    On Error Resume Next
    n = 0
    For a = 0 To UBound(AnimNb) : n = n + AnimNb(a) : Next
    ReDim AnimImgs(n - 1) : ReDim AnimDebut(UBound(AnimNb))
    Set AnimGroupe = FlexDMD.NewGroup("Anims")
    AnimGroupe.SetBounds 0, 0, 128, DMD_H
    n = 0
    For a = 0 To UBound(AnimNoms)
        AnimDebut(a) = n
        For k = 0 To AnimNb(a) - 1
            Set AnimImgs(n) = FlexDMD.NewImage("Anim" & n, AnimFichier(a, k))     ' v1.28 : langue
            AnimImgs(n).SetBounds 0, 0, 128, DMD_H   ' FlexDMD : sans taille, l'image ne s'affiche pas
            AnimImgs(n).Visible = False
            AnimGroupe.AddActor AnimImgs(n)
            n = n + 1
        Next
    Next
    AnimGroupe.Visible = False
    AnimLangue = Langue
    ' v1.04 : pendant une animation (lignes 19 a 50), joueur / balle et infos en haut, score en bas
    Set LblAHaut = FlexDMD.NewLabel("AHaut", FntPetit, " ")
    Set LblAInfo = FlexDMD.NewLabel("AInfo", FntCyan, " ")
    Set LblAScore = FlexDMD.NewLabel("AScore", FntG24, " ")
    FlexDMD.LockRenderThread
    FlexDMD.Stage.AddActor AnimGroupe
    FlexDMD.Stage.AddActor LblAHaut
    FlexDMD.Stage.AddActor LblAInfo
    FlexDMD.Stage.AddActor LblAScore
    LblAHaut.Visible = False : LblAInfo.Visible = False : LblAScore.Visible = False
    FlexDMD.UnlockRenderThread
    If Err.Number <> 0 Then
        Err.Clear
        AnimPret = False
        Exit Sub
    End If
    AnimPret = True
End Sub

' v1.28 : animations avec des mots (generateurs/dmd_anims.py, TRADUITES) : images de la langue choisie
Const ANIM_TRADUITES = "|bump_r|bump_g|bump_b|canal_r|canal_g|canal_b|usb|boucle|piece|"
Dim AnimLangue : AnimLangue = 0
Function AnimFichier(a, k)
    If Langue > 0 And InStr(ANIM_TRADUITES, "|" & AnimNoms(a) & "|") > 0 Then
        AnimFichier = "VPX.dmd_a_" & AnimNoms(a) & "_l" & Langue & "_" & k
    Else
        AnimFichier = "VPX.dmd_a_" & AnimNoms(a) & "_" & k
    End If
End Function

' nouvelle langue enregistree : les images des animations avec des mots sont remplacees
Sub AnimsLangue()
    Dim a, k, n, img
    If Not UseFlex Or Not AnimPret Or AnimLangue = Langue Then Exit Sub
    AnimCouper
    On Error Resume Next
    FlexDMD.LockRenderThread
    For a = 0 To UBound(AnimNoms)
        If InStr(ANIM_TRADUITES, "|" & AnimNoms(a) & "|") > 0 Then
            For k = 0 To AnimNb(a) - 1
                n = AnimDebut(a) + k
                Set img = FlexDMD.NewImage("Anim" & n & "L" & Langue, AnimFichier(a, k))
                img.SetBounds 0, 0, 128, DMD_H
                img.Visible = False
                AnimGroupe.RemoveActor AnimImgs(n)
                AnimGroupe.AddActor img
                Set AnimImgs(n) = img
            Next
        End If
    Next
    FlexDMD.UnlockRenderThread
    Err.Clear
    AnimLangue = Langue
End Sub

Function AnimIndex(nom)
    Dim a
    AnimIndex = -1
    For a = 0 To UBound(AnimNoms)
        If AnimNoms(a) = nom Then AnimIndex = a : Exit Function
    Next
End Function

Sub DMDAnim(nom, prio)
    Dim a
    If Not UseFlex Or Not AnimPret Or FacActif Then Exit Sub
    If tmrFlashDMD.Enabled Then Exit Sub    ' v1.22 : rien ne coupe un flash (bille perdue, multiplicateur)
    If (Not GameOn And Not AnimHorsPartie) Or Tilted Or MJEtat <> 0 Then Exit Sub
    If AnimEnCours >= 0 Then
        If prio < AnimPrio Then Exit Sub
        If prio = AnimPrio And prio <= 1 Then Exit Sub
    End If
    a = AnimIndex(nom)
    If a < 0 Then Exit Sub
    If AnimEnCours < 0 And MsgActif Then    ' un message est affiche : il reviendra apres l'animation
        If prio <= 1 Then Exit Sub
        tmrMessage.Enabled = False
        AnimMsgAttente = True
    End If
    AnimEnCours = a : AnimPas = 0 : AnimPrio = prio
    MsgActif = True                          ' l'ecran de score attend la fin de l'animation
    AnimAfficher AnimDebut(a)
    tmrAnimDMD.Enabled = False
    tmrAnimDMD.Enabled = True
End Sub

Sub AnimAfficher(i)
    On Error Resume Next
    FlexDMD.LockRenderThread
    If AnimVue >= 0 Then AnimImgs(AnimVue).Visible = False
    AnimImgs(i).Visible = True
    AnimGroupe.Visible = True
    AnimTextes GameOn And Not AnimHorsPartieEnCours
    FlexDMD.UnlockRenderThread
    AnimVue = i
    Err.Clear
End Sub

Sub tmrAnimDMD_Timer()
    If AnimEnCours < 0 Then tmrAnimDMD.Enabled = False : Exit Sub
    AnimPas = AnimPas + 1
    If AnimPas >= AnimNb(AnimEnCours) + ANIM_TENUE Then
        AnimFin
    ElseIf AnimPas < AnimNb(AnimEnCours) Then
        AnimAfficher AnimDebut(AnimEnCours) + AnimPas
    End If
End Sub

' fin normale : message en attente (le dernier recu) ou retour a l'ecran de score
Sub AnimFin()
    Dim suite
    AnimCacher
    MsgActif = False
    If AnimSuite <> "" Then                 ' v1.02 : animation enchainee (le message attend toujours)
        suite = AnimSuite : AnimSuite = ""
        DMDAnim suite, AnimSuitePrio
        If AnimEnCours >= 0 Then Exit Sub
    End If
    If AnimMsgAttente Then
        AnimMsgAttente = False
        DMDMessage MsgL1, MsgL2, MsgDuree
    ElseIf GameOn Then
        DMDScore
    ElseIf tmrAttract.Enabled Then           ' v1.03 : ecran d'attente : la page reprend
        PageAttract
    End If
End Sub

' coupure (ecran texte direct, mini-jeu...) : rien n'est reaffiche
Sub AnimCouper()
    If AnimEnCours < 0 Then Exit Sub
    AnimCacher
    AnimMsgAttente = False
    AnimSuite = ""
    MsgActif = False
End Sub

'==============================================================================
' v1.03 (Daniel) : le DMD est toujours en mouvement. Fond anime permanent dessine sous les textes :
' 0 = petit jeu de plateforme original (PIX saute par-dessus les drones NEXACORE) derriere les scores de
' l'ecran d'attente, 1 = pistes de circuit discretes pendant la partie. Images dmd_f_* (dmd_anims.py).
'==============================================================================
Dim FondNoms : FondNoms = Array("jeu", "partie")
Dim FondNb : FondNb = Array(32, 16)
Dim FondImgs(), FondDebut(1), FondGroupe, FondPret, FondActif, FondPas, FondVue
Dim AnimHorsPartie : AnimHorsPartie = False
Dim AnimHorsPartieEnCours : AnimHorsPartieEnCours = False        ' v1.04 : pas de score sur la piece
FondPret = False : FondActif = -1 : FondVue = -1

Sub InitFonds()
    Dim a, k, n
    On Error Resume Next
    ReDim FondImgs(FondNb(0) + FondNb(1) - 1)
    Set FondGroupe = FlexDMD.NewGroup("Fonds")
    FondGroupe.SetBounds 0, 0, 128, DMD_H
    n = 0
    For a = 0 To UBound(FondNoms)
        FondDebut(a) = n
        For k = 0 To FondNb(a) - 1
            Set FondImgs(n) = FlexDMD.NewImage("Fond" & n, "VPX.dmd_f_" & FondNoms(a) & "_" & k)
            FondImgs(n).SetBounds 0, 0, 128, DMD_H
            FondImgs(n).Visible = False
            FondGroupe.AddActor FondImgs(n)
            n = n + 1
        Next
    Next
    FondGroupe.Visible = False
    FlexDMD.LockRenderThread
    FlexDMD.Stage.AddActor FondGroupe
    FlexDMD.UnlockRenderThread
    If Err.Number <> 0 Then Err.Clear : Exit Sub
    FondPret = True
End Sub

' n = -1 : aucun fond, 0 : jeu de plateforme (attente), 1 : circuit (partie)
Sub FondDMD(n)
    If n = FondActif Then Exit Sub
    FondActif = n : FondPas = 0
    tmrFondDMD.Enabled = False
    If Not UseFlex Or Not FondPret Then Exit Sub
    On Error Resume Next
    FlexDMD.LockRenderThread
    If FondVue >= 0 Then FondImgs(FondVue).Visible = False
    FondVue = -1
    If n >= 0 Then
        FondVue = FondDebut(n)
        FondImgs(FondVue).Visible = True
    End If
    FondGroupe.Visible = (n >= 0)
    FlexDMD.UnlockRenderThread
    Err.Clear
    If n >= 0 Then tmrFondDMD.Enabled = True
End Sub

Sub tmrFondDMD_Timer()
    Dim i
    If FondActif < 0 Or Not FondPret Then tmrFondDMD.Enabled = False : Exit Sub
    FondPas = (FondPas + 1) Mod FondNb(FondActif)
    i = FondDebut(FondActif) + FondPas
    On Error Resume Next
    FlexDMD.LockRenderThread
    If FondVue >= 0 Then FondImgs(FondVue).Visible = False
    FondImgs(i).Visible = True
    FlexDMD.UnlockRenderThread
    FondVue = i
    Err.Clear
End Sub

' v1.03 : animation de l'ecran d'attente (hors partie)
Sub DMDAnimAttract(nom)
    If GameOn Or SaisieHS Then Exit Sub
    AnimHorsPartie = True : AnimHorsPartieEnCours = True
    DMDAnim nom, 4
    AnimHorsPartie = False
End Sub

' v1.04 : textes affiches par-dessus l'animation (haut et bas assombris des images)
Sub AnimTextes(montrer)
    LblAHaut.Visible = False : LblAInfo.Visible = False : LblAScore.Visible = montrer    ' v1.21 : score seul
    If Not montrer Then Exit Sub
    TexteAjuste LblAHaut, "JOUEUR " & CurPlayer & "    BALLE " & CurBall, Array(FntPetit, FntMini), Array(6, 5)
    TexteAjuste LblAInfo, InfoCanaux(), Array(FntCyan, FntMini), Array(6, 5)
    TexteAjuste LblAScore, FormatScore(Score(CurPlayer)), Array(FntG24, FntGros), Array(13, 8)
    LblAHaut.SetAlignedPosition 64, 1, 1
    LblAInfo.SetAlignedPosition 64, 10, 1
    LblAScore.SetAlignedPosition 64, 63, 4
End Sub

Sub AnimCacher()
    tmrAnimDMD.Enabled = False
    AnimEnCours = -1
    AnimHorsPartieEnCours = False
    If Not AnimPret Then Exit Sub
    On Error Resume Next
    FlexDMD.LockRenderThread
    If AnimVue >= 0 Then AnimImgs(AnimVue).Visible = False
    AnimGroupe.Visible = False
    AnimTextes False
    FlexDMD.UnlockRenderThread
    AnimVue = -1
    Err.Clear
End Sub

Sub tmrMessage_Timer()
    tmrMessage.Enabled = False
    MsgActif = False
    If GameOn Then DMDScore
End Sub

' Score avec separateur de milliers (virgule, lisible avec toutes les polices du DMD)
Function FormatScore(n)
    Dim s, r
    s = CStr(Fix(n))
    r = ""
    Do While Len(s) > 3
        r = "," & Right(s, 3) & r
        s = Left(s, Len(s) - 3)
    Loop
    FormatScore = s & r
End Function

Function InfoCanaux()
    Dim s
    s = ""
    If Canal(1) Then s = s & "R " Else s = s & "- "
    If Canal(2) Then s = s & "G " Else s = s & "- "
    If Canal(3) Then s = s & "B" Else s = s & "-"
    If ModeActif > 0 Then
        InfoCanaux = NomsModes(ModeActif) & "  " & ModeTemps & " S"
    ElseIf MultiballActif Then
        InfoCanaux = "ROOT ACCESS  X" & BonusMult
    Else
        InfoCanaux = "RGB[" & s & "] X" & BonusMult & " LOCK " & Verrous(CurPlayer)
    End If
End Function

'==============================================================================
' 4. SONS (position stereo selon l'emplacement sur la table)
'==============================================================================
Function PanXY(x)
    Dim v : v = x * 2 / Table1.Width - 1
    If v > 0 Then PanXY = CSng(v ^ 10) Else PanXY = CSng(-((-v) ^ 10))
End Function

Function FadeXY(y)
    Dim v : v = y * 2 / Table1.Height - 1
    If v > 0 Then FadeXY = CSng(v ^ 10) Else FadeXY = CSng(-((-v) ^ 10))
End Function

Sub SonXY(nom, x, y)
    PlaySound nom, 0, VolMax1(OptVolume), PanXY(x), 0, 0, 0, 1, FadeXY(y)
End Sub

Sub SonObjet(nom, obj)
    SonXY nom, obj.X, obj.Y
End Sub

Sub SonBille(nom)
    SonXY nom, ActiveBall.X, ActiveBall.Y
End Sub

Sub SonInterface(nom)
    PlaySound nom, 0, VolMax1(OptVolume * 0.8)
End Sub

' ---------------------------------------------------------------------------------------------------------
' v1.19 (Daniel) : musiques (medias/*.m4a converties en sons/mus_*.mp3 par generateurs/musiques.py)
'  - attente (table chargee, aucune partie) : mus_attente en boucle, aussi pendant la mise des credits (v1.19b) ;
'  - partie (apres Start et le jingle) : mus_partie1 -> mus_partie2 -> mus_partie3 -> mus_partie1... ;
'    coupee (volume 0, le morceau continue) quand la bille est perdue jusqu'a la bille suivante au plunger,
'    pendant le video mode et pendant le boss VIRUS ;
'  - boss VIRUS (de l'ouverture de la trappe a sa fermeture) : mus_boss en boucle.
' VPX ne sait pas mettre un son en pause : la musique de partie continue sans le son, elle revient la ou elle en est.
Const MUS_VOL = 0.7                         ' volume des musiques (les effets sont a 0,8) ; v1.19b : 0,55 -> 0,7
Const MUS_DELAI_START = 1300                ' ms : la musique de partie demarre apres le jingle de Start
Const MUS_D1 = 171909, MUS_D2 = 175616, MUS_D3 = 175054     ' durees (ms) des 3 morceaux de partie
Dim MusPiste, MusPos, MusVolAct, MusAttract, MusBoss, MusBalleMorte, MusDelai
MusPiste = 0 : MusPos = 0 : MusVolAct = -1 : MusAttract = False : MusBoss = False : MusBalleMorte = False : MusDelai = 0

Function MusNom(k)
    MusNom = "mus_partie" & k
End Function

Function MusDuree(k)
    Select Case k
        Case 1 : MusDuree = MUS_D1
        Case 2 : MusDuree = MUS_D2
        Case Else : MusDuree = MUS_D3
    End Select
End Function

Sub tmrMusique_Timer()
    MusiqueMaj 100
End Sub

Sub MusiqueMaj(dt)
    Dim etat, v
    etat = (Not GameOn) And (Not AttenteFinPartie) And (Not SaisieHS)
    If etat <> MusAttract Then
        MusAttract = etat
        If etat Then
            PlaySound "mus_attente", -1, VolMusique, 0, 0, 0, 1, 1, 0
        Else
            StopSound "mus_attente"
        End If
    End If
    etat = GameOn And VirusEtat > 0
    If etat <> MusBoss Then
        MusBoss = etat
        If etat Then
            PlaySound "mus_boss", -1, VolMusique, 0, 0, 0, 1, 1, 0
        Else
            StopSound "mus_boss"
        End If
    End If
    If Not GameOn Then
        If MusPiste > 0 Then StopSound MusNom(MusPiste)
        MusPiste = 0 : MusDelai = 0 : MusBalleMorte = False
        Exit Sub
    End If
    If MusBoss Or MusBalleMorte Or CourseActive Then v = 0 Else v = 1
    If MusPiste = 0 Then
        MusDelai = MusDelai + dt
        If MusDelai < MUS_DELAI_START Then Exit Sub
        MusLancer 1, v
        Exit Sub
    End If
    MusPos = MusPos + dt
    If MusPos >= MusDuree(MusPiste) Then
        MusLancer MusPiste Mod 3 + 1, v           ' morceau suivant (apres le 3e : le 1er)
    ElseIf v <> MusVolAct Then
        MusVolAct = v                               ' meme morceau, nouveau volume (il continue de jouer)
        PlaySound MusNom(MusPiste), 0, v * VolMusique, 0, 0, 0, 1, 0, 0
    End If
End Sub

Sub MusLancer(k, v)
    If MusPiste > 0 Then StopSound MusNom(MusPiste)
    MusPiste = k : MusPos = 0 : MusVolAct = v
    PlaySound MusNom(k), 0, v * VolMusique, 0, 0, 0, 1, 1, 0
End Sub

' v1.05 (Daniel) : ses sons MP3 (medias/, convertis en sons/snd_d_*.wav par generateurs/sons_daniel.py).
' Un son deja lance n'est pas relance avant `ms` millisecondes (chocs en rafale, spinner qui tourne).
Dim SonDFin : Set SonDFin = CreateObject("Scripting.Dictionary")
Sub SonDaniel(nom, ms)
    If SonDFin.Exists(nom) Then
        If GameTime < SonDFin(nom) Then Exit Sub
    End If
    SonDFin(nom) = GameTime + ms
    SonInterface nom
End Sub

'==============================================================================
' 5. INITIALISATION
'==============================================================================
Const MaxJoueurs = 4
Dim GameOn, Tilted, NbJoueurs, CurPlayer, CurBall, BallsOnPF
Dim Score(4), HackNiveau(4), ExtraBalls, Verrous(4)
Dim MultiballActif, JackpotsRampes, JackpotValeur, SuperJackpotAllume, AutoLancesEnAttente, MultiballTotal
MultiballActif = False : AutoLancesEnAttente = 0
Dim Canal(3), Touch(3), DropBas(4), CPUOuvert, ExtraBallAllumee, SuperMystere
Dim BonusMult, BonusPoints, GlitchCoups, ComboCote
Dim BallSaveActif, BallSaveReste, BilleLancee, SkillActif, SkillLane
Dim TiltNiveau, TiltAvert, DernierScore(4), AttenteFinPartie
AttenteFinPartie = False

Sub Table1_Init()
    FacCharger                              ' v1.28 : reglages enregistres (menu des reglages)
    FacAppliquer
    VirusInit                               ' v1.18
    tmrMusique.Enabled = True               ' v1.19 : musiques
    GameOn = False
    Tilted = False
    BallsOnPF = 0
    NbJoueurs = 0
    CurPlayer = 1
    CurBall = 1
    BonusMult = 1
    ResetCanaux
    ChargerHighScores
    ChargerCredits                  ' v0.93
    InitB2S
    InitDMD
    LumDMDAppliquer                         ' v1.28 : luminosite du DMD
    ' Textes de secours : seulement en mode bureau et sans FlexDMD
    ' (en mode cabinet, VPX les dessinerait sur le plateau sans les tourner)
    TextesSecours = Table1.ShowDT And Not UseFlex
    If Not TextesSecours Then
        DMDLigne1.Text = ""
        DMDLigne2.Text = ""
    End If
    RemonterDrops False
    DebutAttract
    AutoTestInit
    tmrVentilo.Enabled = True
    Barrage.IsDropped = True : BarrageVisuel.TransZ = -60      ' v0.83 : barrage rentre au depart
    tmrSecoursRam.Enabled = True
    NeonContour = Array()          ' v0.49 : lumieres du bord inferieur retirees
    NeonPhase = 0
    NeonImpact = 0
    tmrNeonContour.Enabled = False
    FlechesRampesPhase = False
    tmrFlechesRampes.Enabled = True
    InitCarte                      ' v0.76 : ambiance de la carte mere
    tmrArceaux.Enabled = True      ' v0.77 : arceaux des tunnels qui suivent la bille
    tmrSelCouloir.Enabled = True   ' v0.82 : halo du couloir choisi pour le tir d'adresse
    InitCentre                     ' v0.97 : fleches animees, GAME OVER et ecrans des ordinateurs du centre
    If Not GameOn And Credits = 0 And CreditsPartie > 0 Then DebutVagueAttente        ' v0.97 : table allumee sans credit
End Sub

'--- v0.97 : scene centrale du plateau (generateurs/centre_arcade.py) ---
' Fleches vers UPLOAD, LOOP RGB et DOWNLOAD : un overlay additif par fleche dont l'image change a chaque pas
' (chevron allume qui monte du bas jusqu'a la pointe, avec une trainee, puis une courte pause), comme les
' fleches des rampes. GAME OVER clignote 3 s quand la bille part dans un couloir de bille perdue sans kickback ;
' l'ecran de l'ordinateur clignote du cote de la manette touchee.
Dim FlechesCentre, FCNb, FCPas(2), GOPas, PCPas(2), HaloCartActif, HaloPas
Const GO_REPOS = 50                     ' GAME OVER au repos : overlay a mi-intensite (le dessin du plateau est eteint)
HaloCartActif = False : HaloPas = 0
FCNb = Array(23, 20, 23)                ' nombre d'images par fleche (verifie a la construction)
Sub InitCentre()
    Dim i
    FlechesCentre = Array(FlecheCentre0, FlecheCentre1, FlecheCentre2)
    For i = 0 To 2
        FCPas(i) = 0
        FlechesCentre(i).Opacity = 100
    Next
    GOPas = 0 : PCPas(1) = 0 : PCPas(2) = 0
    GameOverLum.Opacity = GO_REPOS : EcranPCG.Opacity = 0 : EcranPCD.Opacity = 0 : HaloCart.Opacity = 0
    tmrFlechesCentre.Enabled = True
End Sub

Sub tmrFlechesCentre_Timer()
    If VagueAttente Then Exit Sub        ' v0.97 : vague d'attente en cours (sans credit)
    Dim i
    For i = 0 To 2
        FCPas(i) = (FCPas(i) + 1) Mod FCNb(i)
        FlechesCentre(i).Image = "fc_" & i & "_" & FCPas(i)
    Next
End Sub

' v1.00 (Daniel) : l'alien entre les slingshots bat comme un coeur pendant toute la partie : double
' battement (boum-boum) puis repos, 21 x 40 ms = 0,84 s (environ 71 battements par minute)
Dim AlienPas : AlienPas = 0
Dim AlienForce : AlienForce = Array(100, 85, 55, 28, 10, 0, 80, 62, 36, 15, 4, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)
Sub tmrAlienCoeur_Timer()
    If Not GameOn Then
        If AlienLum.Opacity <> 0 Then AlienLum.Opacity = 0
        AlienPas = 0
        Exit Sub
    End If
    AlienLum.Opacity = AlienForce(AlienPas)
    If AlienPas = 0 Or AlienPas = 1 Or AlienPas = 6 Then AlienLum.Image = "alien_lum_1" Else AlienLum.Image = "alien_lum_0"
    AlienPas = (AlienPas + 1) Mod 21
End Sub

Sub ClignoteGameOver()
    GOPas = 26                              ' 26 x 120 ms : environ 3 s
    DOF DOF_GameOver, 2
    tmrClignoCentre.Enabled = True
End Sub

Sub ClignoteEcranPC(i)                      ' 1 : ordinateur gauche, 2 : droit
    PCPas(i) = 14
    tmrClignoCentre.Enabled = True
End Sub

Sub tmrClignoCentre_Timer()
    If VagueAttente Then Exit Sub        ' v0.97 : vague d'attente en cours (sans credit)
    If GOPas > 0 Then GOPas = GOPas - 1
    If GOPas = 0 Then                       ' clignotement franc : eteint / plein eclat, puis retour au repos
        GameOverLum.Opacity = GO_REPOS
    ElseIf GOPas Mod 2 = 1 Then
        GameOverLum.Opacity = 100
    Else
        GameOverLum.Opacity = 0
    End If
    If PCPas(1) > 0 Then PCPas(1) = PCPas(1) - 1
    If PCPas(2) > 0 Then PCPas(2) = PCPas(2) - 1
    If PCPas(1) Mod 2 = 1 Then EcranPCG.Opacity = 100 Else EcranPCG.Opacity = 0
    If PCPas(2) Mod 2 = 1 Then EcranPCD.Opacity = 100 Else EcranPCD.Opacity = 0
    If HaloCartActif Then
        HaloPas = HaloPas + 1
        If HaloPas Mod 2 = 1 Then HaloCart.Opacity = 100 Else HaloCart.Opacity = 0
    Else
        HaloCart.Opacity = 0
    End If
    If GOPas = 0 And PCPas(1) = 0 And PCPas(2) = 0 And Not HaloCartActif Then tmrClignoCentre.Enabled = False
End Sub

'--- Contour RGB : défilement spectral lent, avec pulsation renforcée à la perte d'une bille ---
Dim NeonContour, NeonPhase, NeonImpact
Function NeonRGB(t)
    Dim secteur, f, r, g, b
    t = t - Int(t)
    secteur = Int(t * 6)
    f = t * 6 - secteur
    Select Case secteur
        Case 0: r=255 : g=Int(255*f) : b=0
        Case 1: r=Int(255*(1-f)) : g=255 : b=0
        Case 2: r=0 : g=255 : b=Int(255*f)
        Case 3: r=0 : g=Int(255*(1-f)) : b=255
        Case 4: r=Int(255*f) : g=0 : b=255
        Case Else: r=255 : g=0 : b=Int(255*(1-f))
    End Select
    NeonRGB = RGB(r,g,b)
End Function

Dim FlechesRampesPhase, FlecheU, FlecheD, FlecheB
FlecheU = 0 : FlecheD = 0 : FlecheB = 0

' v0.49 : les fleches des trois rampes s'allument une par une, en boucle ; quand le jeu demande la rampe
' (lumiere de consigne qui clignote), elles defilent deux fois plus vite.
Sub tmrFlechesRampes_Timer()
    FlechesRampesPhase = Not FlechesRampesPhase
    If FlechesRampesPhase Or lUpload.State = 2 Then FlecheU = (FlecheU + 1) Mod 4
    If FlechesRampesPhase Or lDownload.State = 2 Then FlecheD = (FlecheD + 1) Mod 3
    If FlechesRampesPhase Then FlecheB = (FlecheB + 1) Mod 12      ' v0.94 : chevrons de LOOP RGB en rouge, vert, bleu
    RampeUpload.Image = "rampe_upload_" & FlecheU
    RampeDownload.Image = "rampe_download_" & FlecheD
    RampeBoucle.Image = "rampe_boucle_" & FlecheB
    SolRampeUpload.Image = "sol_" & RampeUpload.Image : SolRampeDownload.Image = "sol_" & RampeDownload.Image   ' v0.91 : fonds 3D
    SolRampeBoucle.Image = RampeBoucle.Image
End Sub

Sub tmrNeonContour_Timer()
    Dim i, pulsation, intensite
    NeonPhase = (NeonPhase + 0.006) Mod 1
    If NeonImpact > 0 Then
        intensite = 1.15 + 0.65 * (NeonImpact Mod 5) / 5
        NeonImpact = NeonImpact - 1
    Else
        pulsation = (Sin(Timer * 2.4) + 1) / 2
        intensite = 0.34 + 0.22 * pulsation
    End If
    For i = 0 To UBound(NeonContour)
        NeonContour(i).Color = NeonRGB(NeonPhase + i / (UBound(NeonContour) + 1))
        NeonContour(i).ColorFull = NeonContour(i).Color
        NeonContour(i).IntensityScale = intensite
        NeonContour(i).State = 1
    Next
End Sub

'--- Ventilateur RGB du processeur : tourne en permanence (plus vite pendant les moments forts) ---
Dim VitesseVentilo
VitesseVentilo = 6
' v0.44 : le ventilateur du CPU est remplace par l'ecran CRT (VitesseVentilo garde pour les modes)
' v0.56 : le ventilateur du ventirad tourne en permanence (plus vite pendant les moments forts)
Dim AngleVentilo
Sub tmrVentilo_Timer()
    AngleVentilo = (AngleVentilo + VitesseVentilo * 2) Mod 360
    If BlocEtat <> 0 Then VentiradPales.ObjRotY = 0 : Exit Sub     ' v0.80 : fige pendant NEON RUN
    VentiradPales.ObjRotY = AngleVentilo

End Sub

' v0.56 : barrettes de RAM : descendent sous le plateau quand leur cible tombe, remontent avec elle
Dim RamZ(4)
Sub tmrRam_Timer()
    Dim i, cible, cibles
    cibles = Array(Nothing, DropH, DropA, DropC, DropK)
    For i = 1 To 4
        If cibles(i).IsDropped Then cible = -56 Else cible = 0
        RamZ(i) = RamZ(i) + (cible - RamZ(i)) * 0.35
        If Abs(cible - RamZ(i)) < 0.3 Then RamZ(i) = cible
    Next
    RamH.TransZ = RamZ(1) : RamHLum.TransZ = RamZ(1)
    RamA.TransZ = RamZ(2) : RamALum.TransZ = RamZ(2)
    RamC.TransZ = RamZ(3) : RamCLum.TransZ = RamZ(3)
    RamK.TransZ = RamZ(4) : RamKLum.TransZ = RamZ(4)
End Sub

Sub Table1_Exit()
    SauverHighScores
    StopDMD
    If DOFDirectOn Then                     ' v0.97 : DOF eteint proprement tous les jouets
        On Error Resume Next
        DOFCom.Finish
        Err.Clear
        DOFDirectOn = False
    End If
    If B2SOn Then
        On Error Resume Next
        Controller.Stop
        Err.Clear
    End If
End Sub

'==============================================================================
' 6. CLAVIER, FLIPPERS, TILT
'==============================================================================
Sub Table1_KeyDown(ByVal keycode)
    If SaisieHS Then
        ToucheHS keycode
        Exit Sub
    End If
    If FacActif Then FacTouche keycode : Exit Sub     ' v1.28 : menu des reglages
    ' v1.22 (Daniel) : hors partie, les flippers ouvrent le menu des missions sur le DMD et le font defiler
    If Not GameOn And Not AttenteFinPartie And MJEtat = 0 Then
        If keycode = LeftFlipperKey Then MenuMissions -1
        If keycode = RightFlipperKey Then MenuMissions 1
        If MenuActif And (keycode = StartGameKey Or keycode = AddCreditKey Or keycode = AddCreditKey2) Then FermerMenu
    End If
    If MJEtat > 0 Then                      ' v0.97 : mini-jeu NEON RUN : les flips pilotent la moto
        If keycode = LeftFlipperKey Then MiniJeuTouche -1
        If keycode = RightFlipperKey Then MiniJeuTouche 1
        If keycode = AddCreditKey Or keycode = AddCreditKey2 Then AjoutCredit
        Exit Sub
    End If
    If keycode = PlungerKey Then
        Plunger.PullBack
        SoundPlungerPull
    End If
    If keycode = LeftFlipperKey Then FlipperGauche True
    If keycode = RightFlipperKey Then FlipperDroit True
    If keycode = StartGameKey Then
        If AttenteLibre() Then              ' v1.28 : hors partie, la partie part au relachement ; tenu 3 s = reglages
            If Not StartTenu Then
                SoundStartButton
                StartTenu = True : StartConsomme = False : StartAppui = GameTime
                tmrStartTenu.Enabled = False : tmrStartTenu.Enabled = True
            End If
        Else
            SoundStartButton : ToucheStart
        End If
    End If
    If keycode = AddCreditKey Or keycode = AddCreditKey2 Then AjoutCredit      ' v0.93 : monnayeur
    If keycode = LeftTiltKey Then Nudge 90, 2 : SoundNudgeLeft : AjoutTilt 1
    If keycode = RightTiltKey Then Nudge 270, 2 : SoundNudgeRight : AjoutTilt 1
    If keycode = CenterTiltKey Then Nudge 0, 2 : SoundNudgeCenter : AjoutTilt 1
    If keycode = MechanicalTilt Then AjoutTilt 2
End Sub

Sub Table1_KeyUp(ByVal keycode)
    If SaisieHS Then Exit Sub
    If keycode = StartGameKey And StartTenu Then          ' v1.28 : appui court sur START
        StartTenu = False : tmrStartTenu.Enabled = False
        If Not StartConsomme And Not FacActif And AttenteLibre() Then ToucheStart
    End If
    If FacActif Then Exit Sub
    If keycode = PlungerKey Then
        Plunger.Fire
        SoundPlungerReleaseBall
        DOF DOF_Lanceur, 2
    End If
    If keycode = LeftFlipperKey Then FlipperGauche False
    If keycode = RightFlipperKey Then FlipperDroit False
End Sub

' Flippers : corrections de physique nFozzy/Roth (module vpw_physique.vbs) et sons Fleep
Const ReflipAngle = 20

Sub FlipperGauche(haut)
    If haut Then
        If Tilted Then Exit Sub
        FlipperActivate LeftFlipper, LFPress
        LF.Fire
        If LeftFlipper.CurrentAngle < LeftFlipper.EndAngle + ReflipAngle Then
            RandomSoundReflipUpLeft LeftFlipper
        Else
            SoundFlipperUpAttackLeft LeftFlipper
            RandomSoundFlipperUpLeft LeftFlipper
        End If
        DOF DOF_FlipperG, 1
        FlashFlipper 1, True                ' v0.92 : le flipper s'allume a chaque appui
        If GameOn Then TournerLanes -1
    Else
        FlipperDeActivate LeftFlipper, LFPress
        LeftFlipper.RotateToStart
        If LeftFlipper.CurrentAngle < LeftFlipper.StartAngle - 5 Then RandomSoundFlipperDownLeft LeftFlipper
        FlipperLeftHitParm = FlipperUpSoundLevel
        DOF DOF_FlipperG, 0
        FlashFlipper 1, False
    End If
End Sub

Sub FlipperDroit(haut)
    If haut Then
        If Tilted Then Exit Sub
        FlipperActivate RightFlipper, RFPress
        RF.Fire
        If RightFlipper.CurrentAngle > RightFlipper.EndAngle - ReflipAngle Then
            RandomSoundReflipUpRight RightFlipper
        Else
            SoundFlipperUpAttackRight RightFlipper
            RandomSoundFlipperUpRight RightFlipper
        End If
        DOF DOF_FlipperD, 1
        FlashFlipper 2, True                ' v0.92 : le flipper s'allume a chaque appui
        If GameOn Then TournerLanes 1
    Else
        FlipperDeActivate RightFlipper, RFPress
        RightFlipper.RotateToStart
        If RightFlipper.CurrentAngle > RightFlipper.StartAngle + 5 Then RandomSoundFlipperDownRight RightFlipper
        FlipperRightHitParm = FlipperUpSoundLevel
        DOF DOF_FlipperD, 0
        FlashFlipper 2, False
    End If
End Sub

' v0.92 : FLASH DES FLIPPERS. A chaque appui, une copie additive de la coque (FlipperFlashG/D) s'allume a
' fond tant que le bouton est tenu, puis s'eteint en 0,2 s au relachement (meme principe que FlashSling).
Dim FlashFlipV(2), FlashFlipTenu(2)
Sub FlashFlipper(n, tenu)
    FlashFlipTenu(n) = tenu
    If tenu Then FlashFlipV(n) = 100
    FlipperFlashG.Opacity = FlashFlipV(1) : FlipperFlashD.Opacity = FlashFlipV(2)   ' allume tout de suite
    tmrFlashFlip.Enabled = True
End Sub
Sub tmrFlashFlip_Timer()
    Dim i
    For i = 1 To 2
        If Not FlashFlipTenu(i) Then FlashFlipV(i) = FlashFlipV(i) - 10
        If FlashFlipV(i) < 0 Then FlashFlipV(i) = 0
    Next
    FlipperFlashG.Opacity = FlashFlipV(1) : FlipperFlashD.Opacity = FlashFlipV(2)
    If FlashFlipV(1) = 0 And FlashFlipV(2) = 0 Then tmrFlashFlip.Enabled = False
End Sub

' Contact bille/flipper : rattrapage (live catch), correction de polarite, son
Sub LeftFlipper_Collide(parm)
    CheckLiveCatch ActiveBall, LeftFlipper, LFCount, parm
    LF.ReProcessBalls ActiveBall
    LeftFlipperCollide parm
End Sub

Sub RightFlipper_Collide(parm)
    CheckLiveCatch ActiveBall, RightFlipper, RFCount, parm
    RF.ReProcessBalls ActiveBall
    RightFlipperCollide parm
End Sub

' Minuteurs de la physique et des sons (objets crees par construire_table.py)
Sub CorTimer_Timer() : Cor.Update : End Sub
Sub FrameTimer_Timer()
    RollingUpdate
    ' flippers visibles (repris du dessin) : suivent l'angle des vrais flippers nFozzy, invisibles
    FlipperPrimG.RotZ = LeftFlipper.CurrentAngle
    FlipperPrimD.RotZ = RightFlipper.CurrentAngle
    FlipperCoeurG.RotZ = LeftFlipper.CurrentAngle       ' v0.87 : noyau lumineux et texte en relief
    FlipperCoeurD.RotZ = RightFlipper.CurrentAngle
    FlipperTexteG.RotZ = LeftFlipper.CurrentAngle
    FlipperTexteD.RotZ = RightFlipper.CurrentAngle
    FlipperRefletG.RotZ = LeftFlipper.CurrentAngle      ' faux reflet sur le plateau (v0.54)
    Dim aAnneau                                          ' v0.58 : anneau RGB du ventilateur, rotation fluide
    aAnneau = GameTime * 0.09
    If BlocEtat = 0 Then VentiradAnneau.ObjRotY = -(aAnneau - Int(aAnneau / 360) * 360) Else VentiradAnneau.ObjRotY = 0
    FlipperRefletD.RotZ = RightFlipper.CurrentAngle
    FlipperFlashG.RotZ = LeftFlipper.CurrentAngle : FlipperFlashD.RotZ = RightFlipper.CurrentAngle   ' v0.92
    Dim aConsole                                         ' v0.87 : consoles retro, un tour en 15 s
    aConsole = GameTime * 0.024
    aConsole = aConsole - Int(aConsole / 360) * 360
    aConsole = aConsole + TourConsolesAngle()             ' v0.88 : tour complet a chaque bille dans un outlane
    ConsoleG.RotZ = 30 + aConsole
    ConsoleD.RotZ = -30 - aConsole
    PoteauNeonG.RotZ = ConsoleG.RotZ : PoteauNeonD.RotZ = ConsoleD.RotZ   ' v0.89 : spirales neon
    OmbreConsoleG.RotZ = ConsoleG.RotZ : OmbreConsoleD.RotZ = ConsoleD.RotZ   ' v0.92 : ombres qui tournent avec
    Dim aLogo                                            ' v0.92 : logo ArcadePassion 3D, un tour en 6 s
    aLogo = GameTime * 0.06
    aLogo = aLogo - Int(aLogo / 360) * 360
    LogoArcade.RotZ = aLogo : OmbreLogo.RotZ = aLogo : LogoHalo.RotZ = aLogo     ' v1.00 : lueur du neon
End Sub

' v1.28 : les volumes des sons mecaniques et du roulement se reglent dans le menu des reglages du DMD
' (plus dans le menu F12 de VPX : un seul endroit pour tous les reglages)

Sub AjoutTilt(n)
    If Not GameOn Or Tilted Then Exit Sub
    TiltNiveau = TiltNiveau + n
    tmrTilt.Enabled = True
    If TiltNiveau >= 3 Then
        TiltNiveau = 0
        TiltAvert = TiltAvert + 1
        If TiltAvert > OptTiltWarnings Then
            Tilter
        Else
            SonInterface "snd_bip"
            DMDMessage "ATTENTION", "AVERTISSEMENT " & TiltAvert, 1500
            DOF DOF_Shaker, 2
        End If
    End If
End Sub

' le niveau de secousse redescend avec le temps
Sub tmrTilt_Timer()
    If TiltNiveau > 0 Then TiltNiveau = TiltNiveau - 1
    If TiltNiveau = 0 Then tmrTilt.Enabled = False
End Sub

Sub Tilter()
    Tilted = True
    ArreterMode
    FinMult                                 ' v1.22
    FlipperDeActivate LeftFlipper, LFPress
    FlipperDeActivate RightFlipper, RFPress
    LeftFlipper.RotateToStart
    RightFlipper.RotateToStart
    BallSaveActif = False
    tmrBallSave.Enabled = False
    ToutesLumieres 0
    SonInterface "snd_tilt"
    DMDMessage "TILT", "SYSTEME BLOQUE", 4000
    DOF DOF_Tilt, 2
End Sub

'==============================================================================
' 7. DEROULEMENT DE PARTIE
'==============================================================================
' v0.93 : partie payante. Chaque appui sur le bouton de credit (touche 5 / AddCreditKey) = 1 credit ;
' une partie (3 billes) coute CreditsPartie credits, un joueur ajoute aussi. 0 credit a chaque lancement.
Dim CreditsPartie : CreditsPartie = 3          ' v1.28 : reglable (0 = free play)
Const CREDITS_MAX = 99
Dim Credits : Credits = 0
' v0.94 : la table demarre toujours a 0 credit (rien n'est garde entre les sessions)
Sub ChargerCredits()
    Credits = 0
    SaveValue cGameName, "Credits", ""          ' efface l'ancienne sauvegarde de la v0.93
End Sub
Sub SauverCredits() : End Sub
Function TexteCredits()
    TexteCredits = "CREDITS " & Credits
End Function
Sub AjoutCredit()
    If Credits >= CREDITS_MAX Then Exit Sub
    Credits = Credits + 1
    SauverCredits
    DOF DOF_Credit, 2
    MajDOFStart
    FinVagueAttente                         ' v0.97 : un credit : les lumieres reprennent leur animation normale
    CoinFini = True                         ' v1.03 : l'animation INSERER UNE PIECE ne revient plus
    If AnimEnCours >= 0 And Not GameOn Then AnimCouper
    SonInterface "snd_d_insert_coin"        ' v1.05 (Daniel) : insert coin arcade
    ' v1.07 (Daniel) : les 3 credits d'une partie sont mis (3, 6, 9...) : "confirm coin", 0,5 s apres la piece
    If CreditsPartie > 0 Then
        If Credits Mod CreditsPartie = 0 Then
            tmrConfirmCoin.Enabled = False
            tmrConfirmCoin.Enabled = True
        End If
    End If
    If Not GameOn Then
        If CreditsPartie = 0 Then
            DMDMessage "FREE PLAY", "APPUYEZ SUR START", 2000
        ElseIf Credits >= CreditsPartie Then
            DMDMessage "CREDITS " & Credits, "APPUYEZ SUR START", 2000
        Else
            DMDMessage "CREDITS " & Credits, "ENCORE " & (CreditsPartie - Credits) & " POUR JOUER", 2000
        End If
    Else
        DMDMessage "CREDITS " & Credits, "", 1200
    End If
End Sub
Sub tmrConfirmCoin_Timer()
    tmrConfirmCoin.Enabled = False
    SonInterface "snd_d_confirm_coin"
End Sub
Function PayerPartie()
    PayerPartie = False
    If CreditsPartie = 0 Then PayerPartie = True : Exit Function      ' v1.28 : free play
    If Credits < CreditsPartie Then
        SonInterface "snd_d_error"           ' v1.15 : Start sans credit suffisant
        DMDMessage "CREDITS " & Credits & " / " & CreditsPartie, "INSEREZ DES CREDITS", 2000
        Exit Function
    End If
    Credits = Credits - CreditsPartie
    SauverCredits
    PayerPartie = True
End Function

Sub ToucheStart()
    If SaisieHS Then Exit Sub
    If Not GameOn Then
        If PayerPartie() Then DebutPartie
    ElseIf CurBall = 1 And NbJoueurs < MaxJoueurs And Not Tilted Then
        If Not PayerPartie() Then Exit Sub
        NbJoueurs = NbJoueurs + 1
        Score(NbJoueurs) = 0
        HackNiveau(NbJoueurs) = 0
        SonInterface "snd_bip"
        DMDMessage "JOUEUR " & NbJoueurs, "AJOUTE", 1200
    End If
End Sub

Sub DebutPartie()
    PhoneEntrees = 0                        ' v1.00 : appel du smartphone au 3e passage de la partie
    Dim i
    FinAttract
    CoinFini = True                         ' v1.03
    FondDMD 1                               ' v1.03 : fond anime discret pendant la partie
    GameOn = True
    NbJoueurs = 1
    CurPlayer = 1
    CurBall = 1
    For i = 1 To MaxJoueurs
        Score(i) = 0
        HackNiveau(i) = 0
        Verrous(i) = 0
        InitModesJoueur i
        CourseNb(i) = 0
    Next
    ExtraBalls = 0
    ExtraBallAllumee = False
    SonInterface "snd_d_game_start"         ' v1.05 (Daniel) : game start
    DOF DOF_DebutPartie, 2
    DMDMessage "RGB OVERRIDE", "CONNEXION...", 1800
    tmrNouvelleBalle.Enabled = True
End Sub

Sub tmrNouvelleBalle_Timer()
    tmrNouvelleBalle.Enabled = False
    NouvelleBalle
End Sub

' prepare une balle pour le joueur courant
Sub NouvelleBalle()
    ArreterMode
    MusBalleMorte = False                   ' v1.19 : la bille revient au plunger, la musique aussi
    MultiballActif = False
    SuperJackpotAllume = False
    AutoLancesEnAttente = 0
    tmrAutoLance.Enabled = False
    VitesseVentilo = 6
    Tilted = False
    TiltNiveau = 0
    TiltAvert = 0
    BonusMult = 1
    BonusPoints = 0
    GlitchCoups = 0
    VirusCombos = 0                         ' v1.18
    FinMult : RazTirs                       ' v1.22
    SuperMystere = False
    ResetCanaux
    RemonterDrops False
    ToutesLumieres 0
    MajLumieres
    ' skill shot : un couloir du haut clignote
    ActiverSkill
    ' v1.21 (Daniel) : plus de texte "COULOIR ..." sur le DMD (le couloir clignote sur la table)
    ' ball save
    BallSaveActif = (OptBallSaveTime > 0)  ' v1.28 : 0 = pas de ball save
    BallSaveReste = OptBallSaveTime
    BilleLancee = False
    KickbackArme = True             ' v0.70 : kickback allume au debut de chaque bille
    KickbackArmeD = True            ' v0.92 : kickback droit aussi
    SerieNb = 0 : SerieRampe = 0    ' v0.92 : serie de rampes remise a zero a chaque bille
    If BallSaveActif Then lShootAgain.State = 2 Else lShootAgain.State = 0
    LancerBille
    DMDScore
End Sub

Sub LancerBille()
    BallRelease.CreateSizedBall 25
    BallRelease.Kick 180, 1
    BallsOnPF = BallsOnPF + 1
    RandomSoundBallRelease BallRelease
    DOF DOF_BallRelease, 2
    DOF DOF_BilleLanceur, 1
    LedLanceur True                         ' v0.99 : 12 LED violettes a l'avant des cotes
End Sub

' la bille quitte le couloir du lanceur : le compte a rebours du ball save demarre
Sub TrigLanceur_Hit()
    If ActiveBall.VelY < 0 Then DOF DOF_BilleLanceur, 0 : LedLanceur False    ' v0.97 : la bille quitte le couloir du lanceur
    If GameOn And ActiveBall.VelY < 0 Then MonterBarrage       ' v0.83 : la bille est tiree
    If BilleLancee Or Not GameOn Then Exit Sub
    BilleLancee = True
    If BallSaveActif Then tmrBallSave.Enabled = True
End Sub

Sub tmrBallSave_Timer()
    If MJEtat > 0 Then Exit Sub             ' v0.97 : le temps du ball save s'arrete pendant le mini-jeu
    BallSaveReste = BallSaveReste - 1
    If BallSaveReste = 3 Then lShootAgain.BlinkInterval = 60
    If BallSaveReste <= 0 Then
        tmrBallSave.Enabled = False
        BallSaveActif = False
        lShootAgain.BlinkInterval = 125
        If ExtraBalls > 0 Then lShootAgain.State = 1 Else lShootAgain.State = 0
    End If
End Sub

Sub Drain_Hit() : TraiterDrain Drain : End Sub
' v0.45 : les billes des outlanes passent sous le tablier 3D jusqu'au drain central

Sub TraiterDrain(k)
    If AutoTest Then
        AutoTestDrain k
        Exit Sub
    End If
    k.DestroyBall
    BallsOnPF = BallsOnPF - 1
    RandomSoundDrain k
    If Not GameOn Then Exit Sub
    If Not Tilted Then B2SFlash 2000                ' v1.25 (Daniel) : bille perdue = backglass en flash 2 s
    ' multiball : bille sauvee pendant le ball save, sinon fin du multiball a la derniere bille
    If MultiballActif And BallSaveActif And Not Tilted Then
        AutoLancesEnAttente = AutoLancesEnAttente + 1
        tmrAutoLance.Enabled = True
        SonDaniel "snd_d_save_ball", 500    ' v1.06 (Daniel) : balle sauvee (multiball)
        DMDMessage "BALLE SAUVEE", "ROOT ACCESS", 1000
        Exit Sub
    End If
    If BallsOnPF + AutoLancesEnAttente > 0 Then
        If MultiballActif And BallsOnPF + AutoLancesEnAttente = 1 Then FinMultiball
        Exit Sub
    End If
    ' ball save
    If BallSaveActif And Not Tilted Then
        SonDaniel "snd_d_save_ball", 500    ' v1.06 (Daniel) : balle sauvee (remplace snd_ballsave)
        DOF DOF_BallSave, 2
        DMDMessage "BALLE SAUVEE", "NE BOUGEZ PAS", 1500
        ActiverSkill                ' v0.86 : nouveau tir d'adresse pour la bille relancee
        tmrBallSaveRetour.Enabled = True
        Exit Sub
    End If
    If Not Tilted And GOPas = 0 Then ClignoteGameOver     ' v0.97 : bille perdue entre les flippers (deja en cours si outlane)
    If Not Tilted Then DMDFlashPerdue       ' v1.21 (Daniel) : seulement BILLE PERDUE ! ESSAIE ENCORE ! en flash
    PlaySound "snd_d_game_over", 0, VolMax1(VolPerdue)     ' v1.05 (Daniel) : bille vraiment perdue ; v1.28 : volume reglable (0,6 au lieu de 0,8)
    FinDeBalle
End Sub

Sub tmrBallSaveRetour_Timer()
    ' v0.66 : la bille sauvee est relancee automatiquement (comme en multiball), sans tirer le lanceur
    tmrBallSaveRetour.Enabled = False
    If Not GameOn Then Exit Sub
    BallRelease.CreateSizedBall 25
    BallRelease.Kick 0, 40
    BallsOnPF = BallsOnPF + 1
    SoundPlungerReleaseBall
End Sub

Sub FinDeBalle()
    Dim total
    MusBalleMorte = True                    ' v1.19 : musique coupee jusqu'a la bille suivante au plunger
    FinMult                                 ' v1.22 : le multiplicateur s'arrete a la bille perdue
    NeonImpact = 28
    ArreterMode
    SkillActif = False
    MajSelection
    tmrBallSave.Enabled = False
    BallSaveActif = False
    LeftFlipper.RotateToStart
    RightFlipper.RotateToStart
    If Tilted Then
        tmrFinBalle.Interval = 1500
    Else
        total = BonusPoints * BonusMult
        AjoutScoreBrut total
        ' v1.21 (Daniel) : bonus ajoute au score sans message (trop d'informations a la bille perdue)
        tmrFinBalle.Interval = 3500         ' v1.02 : + 1 s pour l'animation BILLE PERDUE (2500 avant)
    End If
    tmrFinBalle.Enabled = True
End Sub

Sub tmrFinBalle_Timer()
    tmrFinBalle.Enabled = False
    If AttenteFinPartie Then
        AttenteFinPartie = False
        JoueurHS = 0
        HSSuivant
        Exit Sub
    End If
    Tilted = False
    If ExtraBalls > 0 Then
        ExtraBalls = ExtraBalls - 1
        SonInterface "snd_extraball"
        DMDMessage "REJOUEZ", "MEME JOUEUR", 1500
        tmrNouvelleBalle.Enabled = True
        Exit Sub
    End If
    ' joueur suivant
    If CurPlayer < NbJoueurs Then
        CurPlayer = CurPlayer + 1
    Else
        CurPlayer = 1
        CurBall = CurBall + 1
    End If
    If CurBall > OptBallsPerGame Then
        FinPartie
    Else
        tmrNouvelleBalle.Enabled = True     ' v1.21 : plus de message JOUEUR / BALLE
    End If
End Sub

Sub FinPartie()
    Dim i
    GameOn = False
    For i = 1 To MaxJoueurs
        If i <= NbJoueurs Then DernierScore(i) = Score(i) Else DernierScore(i) = -1
    Next
    ToutesLumieres 0
    SonInterface "snd_gameover"
    DOF DOF_FinPartie, 2
    DMDMessage "FIN DE PARTIE", "DECONNEXION", 2500
    ' apres le message : saisie des meilleurs scores, puis mode attract
    AttenteFinPartie = True
    tmrFinBalle.Interval = 2600
    tmrFinBalle.Enabled = True
End Sub

'==============================================================================
' 8. REGLES
'==============================================================================
' Ajoute des points (sauf en tilt) ; "bonus" s'ajoute au bonus de fin de balle
Sub AjoutScore(points, bonus)
    If Not GameOn Or Tilted Then Exit Sub
    Score(CurPlayer) = Score(CurPlayer) + points * FacteurScore * MultJeu      ' v1.22 : SCORE X2..X5
    BonusPoints = BonusPoints + bonus
    DMDScore
End Sub

' v1.22 (Daniel) : MULTIPLICATEUR DE SCORE x2 a x5 pendant 30 s, donne par les combos :
'   x2 COMBO ORBITES (l'autre orbite en 3 s), x3 SERIE (3 billes d'affilee dans la borne ou le smartphone),
'   x4 TRIPLE COMBO (UPLOAD + LOOP RGB + DOWNLOAD en 10 s), x5 SUPER COMBO (2 orbites + 2 rampes + LOOP en 20 s).
' Le plus fort est garde (un plus faible ne le remplace pas, le meme le relance pour 30 s) ; fin a la bille perdue.
Const MULT_DUREE = 30, TRIPLE_MS = 10000, SUPER_MS = 20000
Dim MultJeu, MultReste : MultJeu = 1 : MultReste = 0
Dim TirT(4)                                 ' dernier passage : 0 orbite G, 1 orbite D, 2 UPLOAD, 3 DOWNLOAD, 4 LOOP
Sub DonnerMult(n, t1, t2)
    If Not GameOn Or Tilted Then Exit Sub
    If n < MultJeu Then Exit Sub
    MultJeu = n : MultReste = MULT_DUREE
    tmrMultJeu.Enabled = False
    tmrMultJeu.Enabled = True
    SonInterface "snd_jackpot"
    DMDFlashMult n, t1, t2
End Sub
Sub tmrMultJeu_Timer()
    MultReste = MultReste - 1
    If MultReste <= 0 Then FinMult
End Sub
Sub FinMult()
    tmrMultJeu.Enabled = False
    MultJeu = 1 : MultReste = 0
End Sub
Sub RazTirs()
    Dim i
    For i = 0 To 4 : TirT(i) = -1E9 : Next
End Sub
RazTirs
Sub TirCombo(k)
    Dim i, mn, mx
    If Not GameOn Or Tilted Then Exit Sub
    TirT(k) = GameTime
    mn = TirT(0) : mx = TirT(0)
    For i = 1 To 4
        If TirT(i) < mn Then mn = TirT(i)
        If TirT(i) > mx Then mx = TirT(i)
    Next
    If mn > -1E8 And mx - mn <= SUPER_MS Then         ' les 5 tirs faits (-1E9 = pas encore)
        RazTirs
        DonnerMult 5, "SUPER", "COMBO !"
        Exit Sub
    End If
    mn = TirT(2) : mx = TirT(2)
    For i = 3 To 4
        If TirT(i) < mn Then mn = TirT(i)
        If TirT(i) > mx Then mx = TirT(i)
    Next
    If mn > -1E8 And mx - mn <= TRIPLE_MS Then
        TirT(2) = -1E9 : TirT(3) = -1E9 : TirT(4) = -1E9
        DonnerMult 4, "TRIPLE", "COMBO !"
    End If
End Sub

Sub AjoutScoreBrut(points)
    If Not GameOn Then Exit Sub
    Score(CurPlayer) = Score(CurPlayer) + points
End Sub

' v0.86 : tir d'adresse a chaque lancement (nouvelle bille ou bille sauvee) :
' un couloir du haut au hasard, les flippers le deplacent jusqu'au premier contact
Sub ActiverSkill()
    If Tilted Then Exit Sub
    SkillLane = Int(Rnd * 3) + 1
    SkillActif = True
    MajLumieres
End Sub

' Tout contact autre qu'un couloir du haut termine le skill shot
Sub FinSkill()
    If Not SkillActif Then Exit Sub
    SkillActif = False
    MajLumieres
End Sub

'--- Couloirs du haut R G B : allument les canaux (les flippers les font tourner) ---
Sub TrigLaneR_Hit() : Lane 1 : LedHP 0 : End Sub        ' v0.99 : haut-parleurs a la couleur du couloir
Sub TrigLaneG_Hit() : Lane 2 : LedHP 1 : End Sub
Sub TrigLaneB_Hit() : Lane 3 : LedHP 2 : End Sub

Sub Lane(n)
    RandomSoundRollover
    DOF DOF_Rollover, 2
    If Not GameOn Or Tilted Then Exit Sub
    If SkillActif Then
        SkillActif = False
        If n = SkillLane Then
            AjoutScore 50000, 1000
            SonInterface "snd_skill"
            DOF DOF_SkillShot, 2
            DMDMessage "SKILL SHOT", "50 000", 1800
        End If
    End If
    If Canal(n) Then
        AjoutScore 2000, 100
    Else
        Canal(n) = True
        AjoutScore 5000, 500
        SonInterface "snd_lane"
        DOF DOF_CanalR + n - 1, 2
        DMDAnim Array("canal_r", "canal_g", "canal_b")(n - 1), 2
        DMDMessage "CANAL " & NomCanal(n), "PIRATE", 1200
    End If
    VerifierRGB
    MajLumieres
End Sub

Function NomCanal(n)
    Select Case n
        Case 1 : NomCanal = "ROUGE"
        Case 2 : NomCanal = "VERT"
        Case 3 : NomCanal = "BLEU"
    End Select
End Function

Sub TournerLanes(sens)
    Dim t
    If Not GameOn Or Tilted Then Exit Sub
    ' v0.56 : pendant le lancement (tir d'adresse), les flippers choisissent le couloir allume
    If SkillActif Then
        SkillLane = ((SkillLane - 1 + sens + 3) Mod 3) + 1
        MajLumieres
        Exit Sub
    End If
    If sens > 0 Then
        t = Canal(3) : Canal(3) = Canal(2) : Canal(2) = Canal(1) : Canal(1) = t
    Else
        t = Canal(1) : Canal(1) = Canal(2) : Canal(2) = Canal(3) : Canal(3) = t
    End If
    MajLumieres
End Sub

Sub ResetCanaux()
    Canal(1) = False : Canal(2) = False : Canal(3) = False
    Touch(1) = False : Touch(2) = False : Touch(3) = False : EcranTexte = "ECRAN - - -"
End Sub

' Les trois canaux = BLANC : multiplicateur de bonus +1
Sub VerifierRGB()
    If Canal(1) And Canal(2) And Canal(3) Then
        Canal(1) = False : Canal(2) = False : Canal(3) = False
        If BonusMult < 5 Then BonusMult = BonusMult + 1
        AjoutScore 25000, 2500
        SonInterface "snd_rgb"
        DOF DOF_RGBComplet, 2
        If KickbackArme And KickbackArmeD Then
            DMDMessage "RGB = BLANC", "BONUS X" & BonusMult, 2000
        Else
            KickbackArme = True         ' v0.70 : les trois canaux rallument le kickback
            KickbackArmeD = True        ' v0.92 : ... les deux kickbacks
            DMDMessage "RGB = BLANC", "X" & BonusMult & " + KICKBACK", 2000
        End If
    End If
End Sub

'--- Bumpers "pare-feu" : 1 000 points, 3 000 si leur canal est allume ---
Sub BumperR_Hit() : Bumper 1, BumperR, lBumpR, DOF_BumperR : End Sub
Sub BumperG_Hit() : Bumper 2, BumperG, lBumpG, DOF_BumperG : End Sub
Sub BumperB_Hit() : Bumper 3, BumperB, lBumpB, DOF_BumperB : End Sub

Dim BumperCoups(3), BumperDebut(3)

Sub Bumper(n, obj, lum, numDOF)
    Select Case n
        Case 1 : RandomSoundBumperTop obj
        Case 2 : RandomSoundBumperBottom obj
        Case 3 : RandomSoundBumperMiddle obj
    End Select
    DOF numDOF, 2
    DMDAnim Array("bump_r", "bump_g", "bump_b")(n - 1), 1       ' v1.01
    AmbianceCarte n                         ' v0.76 : carte mere
    FinSkill
    If Canal(n) Then AjoutScore 3000, 50 Else AjoutScore 1000, 50
    ' flash de la lumiere du bumper a chaque contact (anneau et dome allumes, couleur de l'anneau)
    Select Case n
        Case 1 : CapFlashR.Visible = True
        Case 2 : CapFlashG.Visible = True
        Case 3 : CapFlashB.Visible = True
    End Select
    lum.State = 1
    lum.TimerEnabled = False
    lum.TimerInterval = 150
    lum.TimerEnabled = True
    AntiBoucleBumper n
End Sub

' Anti-boucle : 6 contacts du meme bumper en moins de 1,5 s = la bille rebondit sans fin
' (contre un mur ou un autre bumper). Petite poussee aleatoire vers le bas pour la liberer.
Sub AntiBoucleBumper(n)
    If GameTime - BumperDebut(n) > 1500 Then
        BumperDebut(n) = GameTime
        BumperCoups(n) = 0
    End If
    BumperCoups(n) = BumperCoups(n) + 1
    If BumperCoups(n) >= 6 Then
        BumperCoups(n) = 0
        BumperDebut(n) = GameTime
        ActiveBall.VelX = ActiveBall.VelX + (Rnd - 0.5) * 12
        ActiveBall.VelY = ActiveBall.VelY + 4
    End If
End Sub

' fin du flash : la lumiere du bumper s'eteint
Sub lBumpR_Timer() : lBumpR.TimerEnabled = False : lBumpR.State = 0 : CapFlashR.Visible = False : End Sub
Sub lBumpG_Timer() : lBumpG.TimerEnabled = False : lBumpG.State = 0 : CapFlashG.Visible = False : End Sub
Sub lBumpB_Timer() : lBumpB.TimerEnabled = False : lBumpB.State = 0 : CapFlashB.Visible = False : End Sub

'--- Slingshots (manettes) ---
Sub LeftSlingshot_Slingshot()
    SlingPasG = 0 : AnimSling 1, 0 : tmrSlingG.Enabled = True      ' effet ressort de l'elastique
    FlashSling 1                                                    ' v0.84 : flash lumineux du sling
    RandomSoundSlingshotLeft lInG
    DOF DOF_SlingG, 2
    FinSkill
    AjoutScore 110, 10
End Sub

' v0.84 : flash des slingshots, seulement quand le sling frappe vraiment (evenement _Slingshot) :
' plein feu tout de suite, puis s'eteint en 0,3 s
Dim FlashSlingV(2)
FlashSlingV(1) = 0 : FlashSlingV(2) = 0
Sub FlashSling(cote)
    FlashSlingV(cote) = 100
    tmrFlashSling_Timer
    tmrFlashSling.Enabled = True
End Sub
Sub tmrFlashSling_Timer()
    If VagueAttente Then Exit Sub        ' v0.97 : vague d'attente en cours (sans credit)
    FlashSlingG.Opacity = FlashSlingV(1) : FlashSlingD.Opacity = FlashSlingV(2)
    FlashSlingV(1) = FlashSlingV(1) - 8 : If FlashSlingV(1) < 0 Then FlashSlingV(1) = 0
    FlashSlingV(2) = FlashSlingV(2) - 8 : If FlashSlingV(2) < 0 Then FlashSlingV(2) = 0
    If FlashSlingG.Opacity = 0 And FlashSlingD.Opacity = 0 Then tmrFlashSling.Enabled = False
End Sub

' Elastique des slingshots : tendu a fond, puis a mi-course, puis au repos (3 x 30 ms)
Dim SlingPasG, SlingPasD
Sub tmrSlingG_Timer() : SlingPasG = SlingPasG + 1 : AnimSling 1, SlingPasG : End Sub
Sub tmrSlingD_Timer() : SlingPasD = SlingPasD + 1 : AnimSling 2, SlingPasD : End Sub
Sub AnimSling(cote, pas)
    Dim r0, r1, r2
    If cote = 1 Then
        Set r0 = ElastiqueSlingG : Set r1 = ElastiqueSlingG1 : Set r2 = ElastiqueSlingG2
    Else
        Set r0 = ElastiqueSlingD : Set r1 = ElastiqueSlingD1 : Set r2 = ElastiqueSlingD2
    End If
    r0.Visible = (pas >= 2) : r1.Visible = (pas = 1) : r2.Visible = (pas = 0)
    If pas >= 2 Then
        If cote = 1 Then tmrSlingG.Enabled = False Else tmrSlingD.Enabled = False
    End If
End Sub

Sub RightSlingshot_Slingshot()
    SlingPasD = 0 : AnimSling 2, 0 : tmrSlingD.Enabled = True
    FlashSling 2
    RandomSoundSlingshotRight lInD
    DOF DOF_SlingD, 2
    FinSkill
    AjoutScore 110, 10
End Sub

'--- Cibles tombantes RAM : H-A-C-K -> ouvre le CPU ---
Sub DropH_Hit() : DropTouche 1, DropH : End Sub
Sub DropA_Hit() : DropTouche 2, DropA : End Sub
Sub DropC_Hit() : DropTouche 3, DropC : End Sub
Sub DropK_Hit() : DropTouche 4, DropK : End Sub

Sub DropTouche(n, obj)
    SoundDropTargetDrop obj
    DOF DOF_Drop, 2
    B2SRamFin(n) = GameTime + 800                   ' v1.25 : la barrette flashe au backglass
    DOF LED_RAM + n - 1, 2                  ' v0.99 : tous les rubans a la couleur de la barrette
    DMDAnim Array("ram_h", "ram_a", "ram_c", "ram_k")(n - 1), 2  ' v1.01
    FinSkill
    obj.IsDropped = True
    If DropBas(n) Then Exit Sub
    DropBas(n) = True
    AjoutScore 5000, 250
    If DropBas(1) And DropBas(2) And DropBas(3) And DropBas(4) And Not CPUOuvert Then
        CPUOuvert = True
        DOF DOF_Hack, 2
        If GameOn And Not Tilted And Not MultiballActif And ModeActif = 0 And Not CourseActive And MJPret Then
            LancerCourse                    ' v0.97 : bille bloquee, NEXACORE retourne, mini-jeu NEON RUN
            ' v1.08b (Daniel) : ici seul le son activ-video-mode (snd_hack le couvrait)
        Else
            SonInterface "snd_hack"
            DMDAnim "hack", 3
            DMDMessage "H-A-C-K", "ACCES CPU OUVERT", 2000
        End If
    End If
    MajLumieres
End Sub

' v0.83 : filet de securite. Une bille arretee derriere les barrettes levees (barrage baisse, bille
' retombee des bumpers) pousse la barrette la plus proche au bout de 1,5 s : elle tombe et compte.
Dim SecoursCompte : SecoursCompte = 0
Sub tmrSecoursRam_Timer()
    Dim b, coince, bx
    SecoursBoucle                           ' v1.20c
    coince = False
    For Each b In GetBalls
        If b.X > 355 And b.X < 590 And b.Y > 830 And b.Y < 900 And Abs(b.VelX) < 1 And Abs(b.VelY) < 1 Then
            If (b.X - KickerCPU.X) ^ 2 + (b.Y - KickerCPU.Y) ^ 2 > 35 ^ 2 Then coince = True : bx = b.X
        End If
    Next
    If coince Then SecoursCompte = SecoursCompte + 1 Else SecoursCompte = 0
    If SecoursCompte < 6 Then Exit Sub
    SecoursCompte = 0
    Dim i, d, dmin, n, cibles
    cibles = Array(Nothing, DropH, DropA, DropC, DropK)
    n = 0 : dmin = 1000
    For i = 1 To 4
        If Not cibles(i).IsDropped Then
            d = Abs(cibles(i).X - bx)
            If d < dmin Then dmin = d : n = i
        End If
    Next
    If n > 0 Then DropTouche n, cibles(n)
End Sub

' v1.20c (Daniel : bille arretee en haut du fil de la boucle RGB, au-dessus des couloirs G / B). Le fil y est
' presque a plat une fois la pente de la table comptee (0,4 degre) : une bille trop lente s'y arrete et reste.
' VPX ne permet pas de varier la pente d'une rampe point par point : filet de securite. Une bille arretee
' sur le fil (moins de 6 du trace, au-dessus de z 60) depuis 1 s est poussee doucement en arriere, elle
' redescend la boucle comme une bille qui n'a pas eu assez d'elan.
Dim BoucleX, BoucleY
BoucleX = Array(296, 285, 272, 300, 370, 448, 535, 615, 705, 760) : BoucleY = Array(640, 480, 380, 288, 228, 212, 180, 98, 48, 40)
Dim SecoursFil : SecoursFil = 0
Function SurFilBoucle(b, ByRef tx, ByRef ty)
    Dim k, ax, ay, dx, dy, l2, t, px, py, d, dmin
    SurFilBoucle = False : dmin = 1E9
    If b.Z < 60 Then Exit Function
    For k = 0 To UBound(BoucleX) - 1
        ax = BoucleX(k) : ay = BoucleY(k) : dx = BoucleX(k + 1) - ax : dy = BoucleY(k + 1) - ay
        l2 = dx * dx + dy * dy
        t = ((b.X - ax) * dx + (b.Y - ay) * dy) / l2
        If t < 0 Then t = 0
        If t > 1 Then t = 1
        px = ax + t * dx : py = ay + t * dy
        d = (b.X - px) ^ 2 + (b.Y - py) ^ 2
        If d < dmin Then dmin = d : tx = -dx / Sqr(l2) : ty = -dy / Sqr(l2)      ' vers le debut de la boucle
    Next
    SurFilBoucle = (dmin < 26 ^ 2)
End Function
Sub SecoursBoucle()
    Dim b, coince, tx, ty
    coince = False
    For Each b In GetBalls
        If SurFilBoucle(b, tx, ty) And Abs(b.VelX) + Abs(b.VelY) < 1.5 Then coince = True
    Next
    If coince Then SecoursFil = SecoursFil + 1 Else SecoursFil = 0
    If SecoursFil < 4 Then Exit Sub
    SecoursFil = 0
    For Each b In GetBalls
        If SurFilBoucle(b, tx, ty) And Abs(b.VelX) + Abs(b.VelY) < 1.5 Then b.VelX = 4 * tx : b.VelY = 4 * ty
    Next
End Sub

Sub RemonterDrops(avecSon)
    DropH.IsDropped = False : DropA.IsDropped = False
    DropC.IsDropped = False : DropK.IsDropped = False
    DropBas(1) = False : DropBas(2) = False : DropBas(3) = False : DropBas(4) = False
    CPUOuvert = False
    If avecSon Then
        RandomSoundDropTargetReset DropC
        DOF DOF_DropReset, 2
    End If
End Sub

'--- Trou du CPU : piratage (valeur qui augmente a chaque fois) ---
Sub KickerCPU_Hit()
    SoundSaucerLock
    DMDAnim "cpu", 3                        ' v1.01
    If MJAimant > 0 Then                    ' v0.97 : bille aimantee pendant NEON RUN : le trou la garde, sans verrou
        MJAimant = 0 : CPUTientMJ = True : Set BilleGelee = Nothing : tmrBilleGelee.Enabled = False
        Exit Sub
    End If
    FinSkill
    If GameOn And Not Tilted Then
        EvenementMode "CPU"
        If MultiballActif Then
            If SuperJackpotAllume Then SuperJackpot
        ElseIf CPUOuvert Then
            Dim valeur
            HackNiveau(CurPlayer) = HackNiveau(CurPlayer) + 1
            Verrous(CurPlayer) = Verrous(CurPlayer) + 1
            valeur = 50000 + 25000 * (HackNiveau(CurPlayer) - 1)
            AjoutScore valeur, 5000
            DOF DOF_Beacon, 2
            If Verrous(CurPlayer) >= 3 Then
                Verrous(CurPlayer) = 0
                DebutMultiball
            Else
                SonInterface "snd_hack"
                DMDMessage "BILLE VERROUILLEE " & Verrous(CurPlayer) & "/3", "+" & FormatScore(valeur), 2000
            End If
            ' 2e piratage : extra ball allumee a la cartouche
            If HackNiveau(CurPlayer) = 2 Then
                ExtraBallAllumee = True
                If Not MultiballActif Then
                    tmrMessage.Enabled = False
                    DMDMessage "VERROU " & Verrous(CurPlayer) & "/3", "EXTRA BALL ALLUMEE", 2200
                End If
            End If
        End If
    End If
    tmrCPU.Enabled = True
End Sub

' La bille ressort vers le bas : les cibles sont baissees le temps de la sortie
' TUNNEL « PRESS START » : la bille passe sous le plateau et ressort par le couloir du lanceur
' (lancement automatique, comme au multiball). Banc d'essai : la bille ressort simplement vers le bas.
Sub tmrCPU_Timer()
    tmrCPU.Enabled = False
    SoundSaucerKick 1, KickerCPU
    DOF DOF_KickerCPU, 2
    ' v0.59 : la coupelle du CPU rejette la bille vers les flippers (on la voit ressortir), barrettes baissees
    DropH.IsDropped = True : DropA.IsDropped = True
    DropC.IsDropped = True : DropK.IsDropped = True
    KickerCPU.Kick 180 + (Rnd - 0.5) * 16, 12
    tmrRaiseHack.Enabled = True
End Sub

' Les cibles ne remontent que si aucune bille n'est dans la poche du CPU
' (sinon elle y resterait enfermee) ; sinon on reessaie au prochain tick.
Sub tmrRaiseHack_Timer()
    If BalleDansPoche() Then Exit Sub
    tmrRaiseHack.Enabled = False
    RemonterDrops True
    MajLumieres
End Sub

Function BalleDansPoche()
    Dim b
    BalleDansPoche = False
    For Each b In GetBalls
        If b.X > 335 And b.X < 561 And b.Y > 955 And b.Y < 1110 Then BalleDansPoche = True
    Next
End Function

'--- Saucer CARTOUCHE : extra ball si allumee, sinon recompense mystere ---
Sub KickerCart_Hit()
    DMDAnim "cartouche", 3                  ' v1.01
    HaloCartActif = True : tmrClignoCentre.Enabled = True      ' v0.97 : le halo clignote tant que la bille est retenue
    SoundSaucerLock
    FinSkill
    If GameOn And Not Tilted Then
        If ExtraBallAllumee Then
            ExtraBallAllumee = False
            ExtraBalls = ExtraBalls + 1
            KnockerSolenoid
            SonInterface "snd_extraball"
            DOF DOF_Knocker, 2
            DOF DOF_ExtraBall, 2
            DMDAnim "extraball", 4
            DMDMessage "EXTRA BALL", "CONTINUE ?", 2200
            lShootAgain.State = 1
        ElseIf ModeActif = 0 And Not CourseActive Then
            DemarrerMode
        Else
            Mystere
        End If
        MajLumieres
    End If
    tmrCartouche.Enabled = True
End Sub

Sub Mystere()
    Dim n, f
    If SuperMystere Then f = 2 Else f = 1
    SuperMystere = False
    SonInterface "snd_mystere"
    n = Int(Rnd * 5)
    Select Case n
        Case 0
            AjoutScore 15000 * f, 1000
            DMDMessage "CARTOUCHE", "+" & FormatScore(15000 * f), 1800
        Case 1
            If BonusMult < 5 Then BonusMult = BonusMult + 1
            AjoutScore 5000 * f, 500
            DMDMessage "CARTOUCHE", "BONUS X" & BonusMult, 1800
        Case 2
            BallSaveActif = True
            BallSaveReste = 15
            BilleLancee = True
            tmrBallSave.Enabled = True
            lShootAgain.State = 2
            DMDMessage "CARTOUCHE", "BALL SAVE 15 S", 1800
        Case 3
            ' allume un canal manquant
            Dim i
            For i = 1 To 3
                If Not Canal(i) Then
                    Canal(i) = True
                    DMDMessage "CARTOUCHE", "CANAL " & NomCanal(i), 1800
                    VerifierRGB
                    Exit For
                End If
                If i = 3 Then
                    AjoutScore 20000 * f, 1000
                    DMDMessage "CARTOUCHE", "+" & FormatScore(20000 * f), 1800
                End If
            Next
        Case 4
            AjoutScore 30000 * f, 2000
            DMDMessage "CARTOUCHE", "+" & FormatScore(30000 * f), 1800
    End Select
End Sub

Const KICK_CART_FORCE = 13
Sub tmrCartouche_Timer()
    tmrCartouche.Enabled = False
    KickerCart.Kick 150, KICK_CART_FORCE      ' v0.93 : plus puissant (etait 6)
    HaloCartActif = False : HaloCart.Opacity = 0                ' v0.97 : bille liberee, halo normal
    SoundSaucerKick 1, KickerCart
    DOF DOF_KickerCart, 2
End Sub

'--- v0.66 : ecran tactile du smartphone. Les cibles R G B (enfermees sous la rampe DOWNLOAD) sont
' supprimees : chaque bille qui entre dans le smartphone allume la couleur suivante (R, puis G, puis B) ;
' les trois -> 20 000 et mystere double ---
Dim EcranTexte : EcranTexte = "ECRAN - - -"
Sub EcranTactile()
    Dim n, i
    n = 0
    For i = 3 To 1 Step -1
        If Not Touch(i) Then n = i
    Next
    If n > 0 Then
        Touch(n) = True
        AjoutScore 3000, 300
    End If
    EvenementMode "PHONE"
    EcranTexte = "ECRAN"
    If Touch(1) Then EcranTexte = EcranTexte & " R" Else EcranTexte = EcranTexte & " -"
    If Touch(2) Then EcranTexte = EcranTexte & " G" Else EcranTexte = EcranTexte & " -"
    If Touch(3) Then EcranTexte = EcranTexte & " B" Else EcranTexte = EcranTexte & " -"
    If Touch(1) And Touch(2) And Touch(3) Then
        EcranTexte = "ECRAN DEVERROUILLE"
        Touch(1) = False : Touch(2) = False : Touch(3) = False
        SuperMystere = True
        AjoutScore 20000, 2000
        SonInterface "snd_combo"
        DMDMessage "ECRAN DEVERROUILLE", "CARTOUCHE X2", 2000
    End If
    MajLumieres
End Sub

'--- Cible GLITCH : 5 coups -> glitch ---
Sub Glitch_Hit() : SonDaniel "snd_d_manette", 300 : LancerManette 1 : EffetGlitch : ClignoteEcranPC 2 : DOF DOF_ManetteD, 2 : End Sub      ' manette 8 bits (droite)
Sub GlitchG_Hit() : SonDaniel "snd_d_manette", 300 : LancerManette 2 : EffetGlitch : ClignoteEcranPC 1 : DOF DOF_ManetteG, 2 : End Sub     ' v0.82 : manette 16 bits (gauche), meme effet
' v0.97 : deflecteurs invisibles au dos des manettes (anti-blocage) : un choc dessus = un coup sur la manette
Sub DosManette_Hit() : RandomSoundTargetHitWeak : Glitch_Hit : End Sub
Sub DosManetteG_Hit() : RandomSoundTargetHitWeak : GlitchG_Hit : End Sub

' v0.82 : la manette touchee tourne sur elle-meme (sens donne par la bille), ralentit, puis revient
' en douceur exactement a sa place (RotZ de repos : 35 a droite, -35 a gauche)
Dim ManAngle(2), ManVit(2), ManRetour(2), ManRepos
ManRepos = Array(0, 35, -35)
ManAngle(1) = 0 : ManAngle(2) = 0 : ManVit(1) = 0 : ManVit(2) = 0 : ManRetour(1) = False : ManRetour(2) = False
Function SensManette(i, bx, by)
    ' v0.97 : sens donne par le couple de la poussee (et non plus par la vitesse, deja inversee par le rebond
    ' au moment du Hit) : a = position de la bille le long de la manette, s = devant (+1) ou derriere (-1).
    ' La bille pousse la manette vers l'arriere de son cote : couple = -a * s (RotZ positif : x vers y).
    Dim cx, cy, r, ux, uy, a, s
    If i = 1 Then cx = Manette.X : cy = Manette.Y Else cx = ManetteG.X : cy = ManetteG.Y
    r = ManRepos(i) * 3.14159265 / 180
    ux = Cos(r) : uy = Sin(r)
    a = (bx - cx) * ux + (by - cy) * uy
    s = (bx - cx) * (-uy) + (by - cy) * ux
    If -a * s >= 0 Then SensManette = 1 Else SensManette = -1
End Function
Sub LancerManette(i)
    Dim sens
    sens = SensManette(i, ActiveBall.X, ActiveBall.Y)
    ManVit(i) = sens * (14 + Abs(ActiveBall.VelX) + Abs(ActiveBall.VelY))
    If Abs(ManVit(i)) > 40 Then ManVit(i) = 40 * Sgn(ManVit(i))
    ManRetour(i) = False
    tmrManettes.Enabled = True
End Sub

Sub tmrManettes_Timer()
    Dim i, actif, cible
    actif = False
    For i = 1 To 2
        If ManRetour(i) Then
            cible = Round(ManAngle(i) / 360) * 360
            ManAngle(i) = ManAngle(i) + (cible - ManAngle(i)) * 0.15
            If Abs(cible - ManAngle(i)) < 0.5 Then ManAngle(i) = 0 : ManRetour(i) = False
            actif = True
        ElseIf ManVit(i) <> 0 Then
            ManAngle(i) = ManAngle(i) + ManVit(i)
            ManVit(i) = ManVit(i) * 0.965
            If Abs(ManVit(i)) < 2.5 Then ManVit(i) = 0 : ManRetour(i) = True
            actif = True
        End If
    Next
    Manette.RotZ = ManRepos(1) + ManAngle(1)
    ManetteG.RotZ = ManRepos(2) + ManAngle(2)
    OmbreManette.RotZ = Manette.RotZ : OmbreManetteG.RotZ = ManetteG.RotZ      ' v0.93 : ombres qui tournent avec
    If Not actif Then tmrManettes.Enabled = False
End Sub

'==============================================================================
' v1.18 (Daniel) : VIRUS MOBILE - un petit robot-bug sort du plateau au centre bas, glisse de gauche a droite,
' puis redescend. v1.18b : une trappe s'ouvre dans le plateau, il sort sur une tige chromee, la trappe se
' referme apres lui. 3 coups avant qu'il rentre = VIRUS ELIMINE (jackpot). Il sort :
'   - tous les 3 combos (orbites ou rampes) pendant 15 s ;
'   - pendant les modes RETRO GLITCH et OVERRIDE (c'est la cible GLITCH depuis que les manettes sont retirees).
' Un mur VPX ne peut pas bouger : 17 octogones invisibles (collection VirusMurs), seul celui sous le virus est actif.
'==============================================================================
' v1.18c : rainure en arc de cercle (centre, rayon, demi-angle en degres) ; la trappe est au sommet (angle 0)
Const VIRUS_NB = 25, VIRUS_ARC_CX = 448, VIRUS_ARC_CY = 1604, VIRUS_ARC_R = 458, VIRUS_ARC_A = 24
' v1.18f : vitesses donnees en unites (independantes du rayon), converties en degres d'arc
Dim VirusUPD, VIRUS_Y, VIRUS_VITESSE, VIRUS_ACCEL, TRAPPE_LIBRE
VirusUPD = VIRUS_ARC_R * 3.14159265 / 180            ' unites par degre
VIRUS_Y = VIRUS_ARC_CY - VIRUS_ARC_R
VIRUS_VITESSE = 3.2 / VirusUPD                       ' retour vers la trappe : 160 unites / s
VIRUS_ACCEL = 0.3 / VirusUPD                         ' acceleration / freinage par pas de 20 ms
TRAPPE_LIBRE = 34 / VirusUPD + 1                     ' au-dela, la tige est sortie de la trappe (demi-largeur 34 u)
Const VIRUS_COMBO_DUREE = 15000, VIRUS_COUPS = 3, VIRUS_POINTS = 50000, VIRUS_JACKPOT = 500000
Dim VirusEtat, VirusX, VirusZ, VirusSens, VirusTemps, VirusCoups, VirusRaison, VirusMurActif, VirusPhase
Dim VirusSaut, VirusOmbreDX, VirusOmbreDY, VirusCombos, VirusDernierCoup, VirusA, VirusY, VirusRetour
Dim VirusCible, VirusVmax, VirusV, VirusPause                ' v1.18e : deplacements au hasard
VirusEtat = 0 : VirusX = 448 : VirusZ = -60 : VirusSens = 1 : VirusTemps = 0 : VirusCoups = 0 : VirusRaison = 0
VirusMurActif = -1 : VirusPhase = 0 : VirusSaut = 0 : VirusCombos = 0 : VirusDernierCoup = 0
VirusA = 0 : VirusY = VIRUS_Y : VirusRetour = False : VirusCible = 0 : VirusVmax = 0.8 : VirusV = 0 : VirusPause = 0
' VirusEtat : 0 cache, 1 la trappe s'ouvre, 2 le virus monte sur sa tige, 3 il se promene, 4 il redescend,
' 5 la trappe se referme (v1.18b)
Const VIRUS_Z_CACHE = -70, VIRUS_Z_SORTI = 10, TRAPPE_OUVERTE = 92
Dim TrappeAngle : TrappeAngle = 0

Sub VirusInit()
    VirusOmbreDX = OmbreVirus.X - Virus.X : VirusOmbreDY = OmbreVirus.Y - Virus.Y
End Sub

Sub VirusCombo()
    VirusCombos = VirusCombos + 1
    If VirusCombos Mod 3 = 0 Then VirusSortir VIRUS_COMBO_DUREE, 1
End Sub

' duree en ms ; raison 1 = combos, 2 = mode
Sub VirusSortir(duree, raison)
    If Not GameOn Or Tilted Then Exit Sub
    If raison = 2 Then VirusRaison = 2
    If VirusEtat >= 1 And VirusEtat <= 3 Then            ' deja en route : il reste plus longtemps
        If duree > VirusTemps Then VirusTemps = duree
        Exit Sub
    End If
    VirusRaison = raison : VirusTemps = duree : VirusCoups = 0 : VirusSaut = 0 : VirusRetour = False
    VirusCible = VirusA : VirusV = 0 : VirusPause = 10
    Select Case VirusEtat
        Case 0                                           ' trappe fermee : elle s'ouvre
            VirusZ = VIRUS_Z_CACHE : TrappeAngle = 0 : VirusEtat = 1 : VirusA = 0
            If Rnd < 0.5 Then VirusSens = 1 Else VirusSens = -1
            Virus.Visible = True : VirusLum.Visible = True : VirusTige.Visible = True
            PlaySoundAtLevelStatic "snd_rotation_bloc", 0.7, Virus
        Case 4 : VirusEtat = 2                           ' il redescendait : il remonte
        Case 5 : VirusEtat = 1                           ' la trappe se refermait : elle se rouvre
    End Select
    SonInterface "snd_glitch"
    DOF DOF_Cible, 2
    tmrMessage.Enabled = False
    DMDMessage "ALERTE VIRUS", "TOUCHEZ-LE " & VIRUS_COUPS & " FOIS", 1800
    VirusAfficher
    tmrVirus.Enabled = True
End Sub

Sub VirusRentrer()
    Select Case VirusEtat
        Case 1 : VirusEtat = 5                           ' pas encore sorti : la trappe se referme
        Case 2
            VirusEtat = 4
            PlaySoundAtLevelStatic "snd_rotation_bloc", 0.5, Virus
        Case 3 : VirusRetour = True                      ' v1.18c : il revient d'abord au-dessus de la trappe
    End Select
    VirusRaison = 0
End Sub

Sub tmrVirus_Timer()
    Select Case VirusEtat
        Case 0
            tmrVirus.Enabled = False : Exit Sub
        Case 1                                           ' ouverture de la trappe : 0,4 s
            TrappeAngle = TrappeAngle + 4.6
            If TrappeAngle >= TRAPPE_OUVERTE Then TrappeAngle = TRAPPE_OUVERTE : VirusEtat = 2
        Case 2                                           ' montee sur la tige : 0,6 s
            VirusZ = VirusZ + 2.7
            If VirusZ >= VIRUS_Z_SORTI Then VirusZ = VIRUS_Z_SORTI : VirusEtat = 3
        Case 3                                           ' va-et-vient dans la fente
            If VirusRetour Then                          ' retour au sommet de l'arc, puis descente
                If Abs(VirusA) < TRAPPE_LIBRE + 8 And TrappeAngle < TRAPPE_OUVERTE Then     ' le clapet se rouvre avant qu'il arrive
                    If TrappeAngle = 0 Then PlaySoundAtLevelStatic "snd_rotation_bloc", 0.35, Virus
                    TrappeAngle = TrappeAngle + 6
                    If TrappeAngle > TRAPPE_OUVERTE Then TrappeAngle = TRAPPE_OUVERTE
                End If
                If Abs(VirusA) <= TRAPPE_LIBRE And TrappeAngle < TRAPPE_OUVERTE Then
                    ' il attend au bord de la trappe qu'elle soit grande ouverte
                ElseIf Abs(VirusA) <= VIRUS_VITESSE Then
                    VirusA = 0 : VirusRetour = False : VirusEtat = 4
                    PlaySoundAtLevelStatic "snd_rotation_bloc", 0.5, Virus
                ElseIf VirusA > 0 Then
                    VirusA = VirusA - VIRUS_VITESSE
                Else
                    VirusA = VirusA + VIRUS_VITESSE
                End If
            Else
                VirusBouger
                If Abs(VirusA) > TRAPPE_LIBRE And TrappeAngle > 0 Then          ' v1.18d : le clapet se referme derriere lui
                    If TrappeAngle = TRAPPE_OUVERTE Then PlaySoundAtLevelStatic "snd_rotation_bloc", 0.35, Virus
                    TrappeAngle = TrappeAngle - 6
                    If TrappeAngle < 0 Then TrappeAngle = 0
                End If
                VirusTemps = VirusTemps - 20
                If VirusTemps <= 0 Then VirusRentrer
            End If
        Case 4                                           ' descente : 0,6 s
            VirusZ = VirusZ - 2.7
            If VirusZ <= VIRUS_Z_CACHE Then
                VirusZ = VIRUS_Z_CACHE : VirusEtat = 5
                PlaySoundAtLevelStatic "snd_rotation_bloc", 0.4, Virus
            End If
        Case 5                                           ' fermeture de la trappe : 0,4 s
            TrappeAngle = TrappeAngle - 4.6
            If TrappeAngle <= 0 Then
                TrappeAngle = 0 : VirusEtat = 0
                Virus.Visible = False : VirusLum.Visible = False : VirusTige.Visible = False : OmbreVirus.Visible = False
                VirusMurMaj
                tmrVirus.Enabled = False
                Exit Sub
            End If
    End Select
    VirusPhase = VirusPhase + 1
    If VirusSaut > 0 Then VirusSaut = VirusSaut - 0.6
    VirusAfficher
    VirusMurMaj
End Sub

' v1.18e (Daniel) : plus d'allers-retours betes. Le virus vise un point au hasard de la rainure (petits pas,
' grands deplacements ou toute la course), souvent dans l'autre sens, a une vitesse au hasard ; il accelere,
' freine en arrivant, et s'arrete parfois un moment avant de repartir.
Sub VirusBouger()
    Dim d, vlim
    If VirusPause > 0 Then VirusPause = VirusPause - 1 : VirusV = 0 : Exit Sub
    d = VirusCible - VirusA
    vlim = Sqr(2 * VIRUS_ACCEL * Abs(d))
    VirusV = VirusV + VIRUS_ACCEL
    If VirusV > VirusVmax Then VirusV = VirusVmax
    If VirusV > vlim Then VirusV = vlim
    If VirusV < 0.05 Then VirusV = 0.05
    If Abs(d) <= VirusV Then
        VirusA = VirusCible : VirusV = 0
        If Rnd < 0.5 Then VirusPause = 5 + Int(Rnd * 45)          ' arret de 0,1 a 1 s
        VirusNouvelleCible
    ElseIf d > 0 Then
        VirusA = VirusA + VirusV
    Else
        VirusA = VirusA - VirusV
    End If
End Sub

Sub VirusNouvelleCible()
    Dim r, amp, c
    r = Rnd
    If r < 0.35 Then
        amp = (0.06 + Rnd * 0.14) * 2 * VIRUS_ARC_A      ' petit pas
    ElseIf r < 0.75 Then
        amp = (0.2 + Rnd * 0.35) * 2 * VIRUS_ARC_A       ' deplacement moyen
    Else
        amp = (0.55 + Rnd * 0.45) * 2 * VIRUS_ARC_A      ' grande traversee
    End If
    If Rnd < 0.65 Then VirusSens = -VirusSens
    c = VirusA + VirusSens * amp
    If c > VIRUS_ARC_A Or c < -VIRUS_ARC_A Then VirusSens = -VirusSens : c = VirusA + VirusSens * amp
    If c > VIRUS_ARC_A Then c = VIRUS_ARC_A
    If c < -VIRUS_ARC_A Then c = -VIRUS_ARC_A
    VirusCible = c
    VirusVmax = (2.2 + Rnd * 4.4) / VirusUPD    ' v1.18f : de 110 a 330 unites / s (avant : 70 a 230)
End Sub

Sub VirusFuir()                                 ' touche : il file vite dans l'autre sens
    Dim c
    VirusPause = 0 : VirusSens = -VirusSens
    c = VirusA + VirusSens * (0.25 + Rnd * 0.35) * 2 * VIRUS_ARC_A
    If c > VIRUS_ARC_A Or c < -VIRUS_ARC_A Then VirusSens = -VirusSens : c = VirusA + VirusSens * (0.25 + Rnd * 0.35) * 2 * VIRUS_ARC_A
    If c > VIRUS_ARC_A Then c = VIRUS_ARC_A
    If c < -VIRUS_ARC_A Then c = -VIRUS_ARC_A
    VirusCible = c : VirusVmax = 7 / VirusUPD
End Sub

Sub VirusAfficher()
    Dim z, a : z = VirusZ + VirusSaut
    a = VirusA * 3.14159265 / 180                ' v1.18c : position sur l'arc, corps tourne dans le sens de la rainure
    VirusX = VIRUS_ARC_CX + VIRUS_ARC_R * Sin(a) : VirusY = VIRUS_ARC_CY - VIRUS_ARC_R * Cos(a)
    Virus.X = VirusX : Virus.Y = VirusY : Virus.Z = z : VirusLum.X = VirusX : VirusLum.Y = VirusY : VirusLum.Z = z
    VirusTige.X = VirusX : VirusTige.Y = VirusY : VirusTige.Z = z
    If VirusEtat = 3 Then Virus.RotZ = VirusA + 7 * Sin(VirusPhase * 0.45) Else Virus.RotZ = VirusA     ' il se dandine
    VirusLum.RotZ = Virus.RotZ : OmbreVirus.RotZ = Virus.RotZ
    TrappePorteH.RotX = -TrappeAngle : TrappePorteB.RotX = TrappeAngle          ' les portes basculent vers le bas
    OmbreVirus.X = VirusX + VirusOmbreDX : OmbreVirus.Y = VirusY + VirusOmbreDY
    OmbreVirus.Visible = (VirusZ > -12)
End Sub

' active le mur de choc sous le virus (jamais sur une bille, elle resterait coincee dedans)
Sub VirusMurMaj()
    Dim k, b, cx, cy, a
    k = -1
    If VirusEtat > 0 And VirusZ > -25 Then k = Round((VirusA + VIRUS_ARC_A) * (VIRUS_NB - 1) / (2 * VIRUS_ARC_A))
    If k = VirusMurActif Then Exit Sub
    If VirusMurActif >= 0 Then VirusMurs(VirusMurActif).Collidable = False
    VirusMurActif = -1
    If k < 0 Then Exit Sub
    a = (-VIRUS_ARC_A + 2 * VIRUS_ARC_A * k / (VIRUS_NB - 1)) * 3.14159265 / 180
    cx = VIRUS_ARC_CX + VIRUS_ARC_R * Sin(a) : cy = VIRUS_ARC_CY - VIRUS_ARC_R * Cos(a)
    For Each b In GetBalls
        If Abs(b.X - cx) < 55 And Abs(b.Y - cy) < 50 And b.Z < 70 Then Exit Sub
    Next
    VirusMurs(k).Collidable = True
    VirusMurActif = k
End Sub

Sub VirusMurs_Hit(idx)
    VirusTouche
End Sub

Sub VirusTouche()
    If VirusEtat < 2 Or VirusEtat > 3 Then Exit Sub
    If GameTime - VirusDernierCoup < 250 Then Exit Sub        ' un seul coup par choc
    VirusDernierCoup = GameTime
    RandomSoundTargetHitWeak
    VirusCoups = VirusCoups + 1
    VirusSaut = 6 : If Not VirusRetour Then VirusFuir                  ' il sursaute et file dans l'autre sens
    B2SCoupFin = GameTime + 1000                                       ' v1.24 : flash du virus au backglass
    DOF DOF_Cible, 2
    FinSkill
    EvenementMode "GLITCH"
    If VirusCoups >= VIRUS_COUPS Then
        AjoutScore VIRUS_JACKPOT, VIRUS_JACKPOT \ 10
        SonInterface "snd_jackpot"
        DOF DOF_Jackpot, 2
        DMDAnim "jackpot", 3
        DMDMessage "VIRUS ELIMINE", FormatScore(VIRUS_JACKPOT), 2200
        B2SElimFin = GameTime + 2500
        VirusRentrer
    Else
        AjoutScore VIRUS_POINTS, VIRUS_POINTS \ 10
        SonInterface "snd_glitch"
        DMDMessage "VIRUS TOUCHE " & VirusCoups & "/" & VIRUS_COUPS, "+" & FormatScore(VIRUS_POINTS), 1200
    End If
    MajLumieres
End Sub

Sub EffetGlitch()
    DMDAnim "manette", 2                    ' v1.01
    EvenementMode "GLITCH"
    DOF DOF_Cible, 2
    FinSkill
    GlitchCoups = GlitchCoups + 1
    AjoutScore 2500, 250
    If GlitchCoups Mod 5 = 0 Then
        AjoutScore 15000, 1500
        SonInterface "snd_glitch"
        DOF DOF_Glitch, 2
        DMDMessage "G#L!T@C%H", "+15 000", 1500
    End If
    MajLumieres
End Sub

'--- Spinner du tunnel USB (v0.76) : points et son, pas de mode associe ---
Sub Spinner2_Spin()
    SoundSpinner Spinner2
    DOF DOF_SpinnerUSB, 2
    DMDAnim "usb", 1                        ' v1.01 : tunnel USB
    AjoutScore 100, 5
End Sub

'--- v0.76 : ambiance lumineuse de la carte mere (2 x 5 condensateurs de chaque cote du ventirad) ---
' Chaque contact de bumper ou passage de rampe lance un effet tire au hasard, dans une couleur liee a la
' source (bumper R, G ou B, rampe UPLOAD cyan, DOWNLOAD magenta, boucle RGB arc-en-ciel) ou au hasard.
' Au repos, quelques condensateurs scintillent doucement.
Dim CarteL, CarteEffet, CartePas, CarteCouleur, CarteArcEnCiel
CarteEffet = -1 : CartePas = 0 : CarteArcEnCiel = False
Sub InitCarte()
    CarteL = Array(lCarteG1, lCarteG2, lCarteG3, lCarteG4, lCarteG5, lCarteD1, lCarteD2, lCarteD3, lCarteD4, lCarteD5)
    tmrCarte.Enabled = True
End Sub
Sub AmbianceCarte(source)
    If Not IsArray(CarteL) Then InitCarte
    Select Case source
        Case 1 : CarteCouleur = RGB(255, 30, 50)
        Case 2 : CarteCouleur = RGB(40, 255, 90)
        Case 3 : CarteCouleur = RGB(40, 110, 255)
        Case 4 : CarteCouleur = RGB(0, 220, 255)
        Case 5 : CarteCouleur = RGB(255, 50, 220)
        Case Else : CarteCouleur = NeonRGB(Rnd)
    End Select
    If Rnd < 0.25 Then CarteCouleur = NeonRGB(Rnd)
    CarteArcEnCiel = (source = 6) Or (Rnd < 0.15)
    CarteEffet = Int(Rnd * 6)
    CartePas = 0
End Sub
Sub CarteAllume(i, etat, force)
    Dim l : Set l = CarteL(i)
    If etat Then
        If CarteArcEnCiel Then l.Color = NeonRGB(i / 10 + CartePas / 20) Else l.Color = CarteCouleur
        l.ColorFull = l.Color
        l.IntensityScale = force
        l.State = 1
    Else
        l.State = 0
    End If
End Sub
Sub tmrCarte_Timer()
    If VagueAttente Then Exit Sub        ' v0.97 : vague d'attente en cours (sans credit)
    Dim i, k, fin
    If MJEtat > 0 Then Exit Sub             ' v0.97 : carte mere eteinte pendant le mini-jeu
    If Not IsArray(CarteL) Then InitCarte
    If CarteEffet < 0 Then
        ' repos : un condensateur scintille de temps en temps, couleurs lentes
        For i = 0 To 9
            If CarteL(i).State = 1 And Rnd < 0.25 Then CarteL(i).State = 0
        Next
        If Rnd < 0.12 Then
            k = Int(Rnd * 10)
            CarteL(k).Color = NeonRGB(Timer / 20 + k / 10) : CarteL(k).ColorFull = CarteL(k).Color
            CarteL(k).IntensityScale = 0.35 : CarteL(k).State = 1
        End If
        Exit Sub
    End If
    fin = 14
    Select Case CarteEffet
        Case 0      ' montee : du bas vers le haut, des deux cotes
            k = 4 - (CartePas \ 2)
            For i = 0 To 4
                CarteAllume i, (i = k), 1.2 : CarteAllume i + 5, (i = k), 1.2
            Next
            fin = 10
        Case 1      ' descente
            k = CartePas \ 2
            For i = 0 To 4
                CarteAllume i, (i = k), 1.2 : CarteAllume i + 5, (i = k), 1.2
            Next
            fin = 10
        Case 2      ' etincelles : 3 condensateurs au hasard a chaque pas
            For i = 0 To 9 : CarteAllume i, (Rnd < 0.3), 0.7 + Rnd * 0.8 : Next
            fin = 12
        Case 3      ' gauche / droite en alternance
            For i = 0 To 4
                CarteAllume i, ((CartePas \ 2) Mod 2 = 0), 1.1 : CarteAllume i + 5, ((CartePas \ 2) Mod 2 = 1), 1.1
            Next
            fin = 12
        Case 4      ' vu-metre : se remplit puis se vide
            k = CartePas \ 2
            If k > 4 Then k = 9 - k
            For i = 0 To 4
                CarteAllume i, (4 - i <= k), 1.0 : CarteAllume i + 5, (4 - i <= k), 1.0
            Next
            fin = 20
        Case Else   ' flash general puis extinction
            For i = 0 To 9 : CarteAllume i, (CartePas Mod 4 < 2), 1.4 : Next
            fin = 12
    End Select
    CartePas = CartePas + 1
    If CartePas >= fin Then
        CarteEffet = -1
        For i = 0 To 9 : CarteL(i).State = 0 : Next
    End If
End Sub

'--- Spinner "Brute force" ---
Sub Spinner1_Spin()
    EvenementMode "SPIN"
    SoundSpinner Spinner1
    DOF DOF_Spinner, 2
    DMDAnim "brute", 1                      ' v1.01 : tunnel BRUTE FORCE
    AjoutScore 100, 5
End Sub

'--- Boucle RGB (v0.46) : rampe visee depuis le flipper droit, fil autour des bumpers ---
' Au sommet du fil, chaque boucle donne 20 000 et allume le canal RGB suivant (les trois = BLANC).
Dim BouclesFaites
BouclesFaites = 0
Sub TrigBoucle_Hit()
    Dim i
    AmbianceCarte 6                         ' v0.76 : carte mere arc-en-ciel
    SonInterface "snd_lane"
    If Not GameOn Or Tilted Then Exit Sub
    FinSkill
    BouclesFaites = BouclesFaites + 1
    AjoutScore 20000, 2000
    For i = 1 To 3
        If Not Canal(i) Then
            Canal(i) = True
            Exit For
        End If
    Next
    DMDAnim "boucle", 2
    DMDMessage "BOUCLE RGB", "CANAL ALLUME", 1500
    TirCombo 4                              ' v1.22 : triple / super combo
    VerifierRGB
    MajLumieres
End Sub

' son de roulement : plastique sur la rampe de la boucle, puis metal sur le fil
Sub TrigRampeBoucle_Hit()
    WireRampOn True
    BoucleLED (ActiveBall.VelY < 0)         ' v1.11 : la bille monte : LOOP allume ; elle redescend : eteint
End Sub
Sub TrigBoucleFil_Hit()
    WireRampOff : WireRampOn False
    ' v1.20 (Daniel) : son "loop" quand la bille a passe la rampe LOOP RGB et s'engage sur le rail (en montant)
    If ActiveBall.VelY < 0 Then SonDaniel "snd_d_loop", 1500
End Sub
Sub TrigBoucleSortie_Hit() : BoucleLED False : End Sub      ' v1.11 : bout du fil, la bille quitte la boucle

' v1.11 (Daniel) : rubans LED du fond (BackBoard) : LOOP vert clignotant rapide pendant toute la traversee
' de la boucle RGB (evenement DOF 185 maintenu). Compte les billes engagees (multiball) ; filet de securite
' tmrBoucleLED (6 s) si une bille quitte la boucle sans passer par un contact.
Dim BoucleBilles : BoucleBilles = 0
Sub BoucleLED(allume)
    If allume Then BoucleBilles = BoucleBilles + 1 Else BoucleBilles = BoucleBilles - 1
    If BoucleBilles < 0 Then BoucleBilles = 0
    If BoucleBilles > 0 Then
        If allume Then DOF DOF_Boucle, 1
        tmrBoucleLED.Enabled = False
        tmrBoucleLED.Enabled = True
    Else
        DOF DOF_Boucle, 0
        tmrBoucleLED.Enabled = False
    End If
End Sub
Sub tmrBoucleLED_Timer()
    tmrBoucleLED.Enabled = False
    BoucleBilles = 0
    DOF DOF_Boucle, 0
End Sub

'--- Ecran de la borne d'arcade : jeu de tir retro en 4 images ---
Dim BorneImage
BorneImage = 0
Sub tmrBorneJeu_Timer()
    BorneImage = (BorneImage + 1) Mod 4
    BorneEcran.Image = "borne_ecran_" & BorneImage
End Sub

'--- Orbites : 2 000, combo si l'autre orbite suit en moins de 3 s ---
Sub TrigOrbiteG_Hit() : Orbite 1 : End Sub
Sub TrigOrbiteD_Hit() : Orbite 2 : End Sub

Sub Orbite(cote)
    If Not GameOn Or Tilted Then Exit Sub
    If ActiveBall.VelY > 0 Then Exit Sub     ' compte seulement la bille qui monte
    FinSkill
    If cote = 1 Then EvenementMode "ORBITE_G" Else EvenementMode "ORBITE_D"
    If ComboCote <> 0 And ComboCote <> cote Then
        AjoutScore 15000, 1000
        SonInterface "snd_combo"
        DMDAnim "combo", 2
        DMDMessage "COMBO", "15 000", 1200
        VirusCombo                          ' v1.18
        ComboCote = 0
        tmrCombo.Enabled = False
        DonnerMult 2, "COMBO", "ORBITES"    ' v1.22
    Else
        AjoutScore 2000, 200
        ComboCote = cote
        tmrCombo.Enabled = False
        tmrCombo.Enabled = True
    End If
    TirCombo cote - 1                       ' v1.22 : triple / super combo
    MajLumieres
End Sub

Sub tmrCombo_Timer()
    tmrCombo.Enabled = False
    ComboCote = 0
    MajLumieres
End Sub

'--- Couloirs du bas ---
' v1.06 (Daniel) : son "slingshot" quand la bille descend le couloir derriere un slingshot vers son flipper (inlane)
Sub SonInlane()
    If GameOn And Not Tilted And ActiveBall.VelY > 0 Then SonDaniel "snd_d_slingshot", 800
End Sub
Sub TrigInG_Hit() : SonInlane : RandomSoundRollover : DOF DOF_Rollover, 2 : FinSkill : AjoutScore 1000, 100 : VagueInlaneBille 1 : ClignoteRond 1 : LedSling 1 : End Sub
Sub TrigInD_Hit() : SonInlane : RandomSoundRollover : DOF DOF_Rollover, 2 : FinSkill : AjoutScore 1000, 100 : VagueInlaneBille 2 : ClignoteRond 3 : LedSling 2 : End Sub
Sub TrigOutG_Hit() : RandomSoundRollover : DOF DOF_Rollover, 2 : FinSkill : AjoutScore 5000, 500 : ClignoteRond 2 : LedSling 1 : If ActiveBall.VelY > 0 Then TourConsoles
    If ActiveBall.VelY > 0 And GameOn Then SonDaniel "snd_d_kickback", 800      ' v1.05 (Daniel) : couloir du kickback
    If ActiveBall.VelY > 0 And GameOn And Not Tilted Then B2SFlash 2000            ' v1.25 (Daniel) : flash du backglass
    If ActiveBall.VelY > 0 And Not KickbackArme And GameOn And Not Tilted Then ClignoteGameOver   ' v0.97 : bille perdue
End Sub
Sub TrigOutD_Hit() : RandomSoundRollover : DOF DOF_Rollover, 2 : FinSkill : AjoutScore 5000, 500 : ClignoteRond 4 : LedSling 2 : If ActiveBall.VelY > 0 Then TourConsoles
    If ActiveBall.VelY > 0 And GameOn Then SonDaniel "snd_d_kickback", 800      ' v1.05 (Daniel) : couloir du kickback
    If ActiveBall.VelY > 0 And GameOn And Not Tilted Then B2SFlash 2000            ' v1.25 (Daniel) : flash du backglass
    If ActiveBall.VelY > 0 And Not KickbackArmeD And GameOn And Not Tilted Then ClignoteGameOver  ' v0.97 : bille perdue
End Sub

' v0.88 : chaque bille qui descend dans un couloir de bille perdue (outlane) fait faire un tour complet
' aux deux consoles retro (1,2 s, depart et arrivee en douceur) ; plusieurs passages s'enchainent.
Const TOUR_CONSOLES_MS = 1200
Dim TourConsolesDebut, TourConsolesEnAttente
TourConsolesDebut = -1
TourConsolesEnAttente = 0
Sub TourConsoles()
    DOF DOF_Consoles, 2
    If TourConsolesDebut < 0 Then
        TourConsolesDebut = GameTime
    Else
        TourConsolesEnAttente = TourConsolesEnAttente + 1
    End If
End Sub
Function TourConsolesAngle()
    Dim f
    TourConsolesAngle = 0
    If TourConsolesDebut < 0 Then Exit Function
    f = (GameTime - TourConsolesDebut) / TOUR_CONSOLES_MS
    If f >= 1 Then
        If TourConsolesEnAttente > 0 Then
            TourConsolesEnAttente = TourConsolesEnAttente - 1
            TourConsolesDebut = GameTime
        Else
            TourConsolesDebut = -1
        End If
        Exit Function
    End If
    If f < 0 Then f = 0
    TourConsolesAngle = 360 * f * f * (3 - 2 * f)
End Function

'--- v0.70 : KICKBACK (relanceur) au bas de l'outlane gauche ---
' Comme sur les vrais flippers : une protection a usage unique. Allume au debut de chaque bille, il renvoie
' la bille vers le haut de l'outlane (elle revient en jeu par le deflecteur) puis s'eteint ; il se rallume
' en completant les trois canaux R G B (couloirs du haut). Chevrons magenta en chenillard quand il est arme.
Dim KickbackForce : KickbackForce = 38 ' v0.90b : 38 (banc : y 895)          ' v0.83 : 34 (au lieu de 26) avec la paroi de l'outlane relevee a 65 deg ; banc : monte jusqu'a y 923, jamais dans l'outlane droite
Dim KickbackArme : KickbackArme = False
Dim KickbackArmeD : KickbackArmeD = False   ' v0.92 : kickback de l'outlane droite (meme principe, miroir)
' course de la tige (TransY, unites VPX) : sortie de 18 dans la meme image que le renvoi (l'embout touche la bille),
' tient, puis redescend en douceur contre le tablier (pas de 15 ms)
Dim PasPiston, CoursePiston : PasPiston = 0
CoursePiston = Array(-18, -18, -18, -17, -15, -13, -11, -8, -6, -4, -2, -1, 0)
Sub tmrKickPiston_Timer()
    If PasPiston > UBound(CoursePiston) Then PasPiston = UBound(CoursePiston)
    KickPiston.TransY = CoursePiston(PasPiston)
    PasPiston = PasPiston + 1
    If PasPiston > UBound(CoursePiston) Then tmrKickPiston.Enabled = False : KickPiston.TransY = 0
End Sub

' v0.92 : piston et renvoi du kickback droit (miroir du gauche)
Dim PasPistonD : PasPistonD = 0
Sub tmrKickPistonD_Timer()
    If PasPistonD > UBound(CoursePiston) Then PasPistonD = UBound(CoursePiston)
    KickPistonD.TransY = CoursePiston(PasPistonD)
    PasPistonD = PasPistonD + 1
    If PasPistonD > UBound(CoursePiston) Then tmrKickPistonD.Enabled = False : KickPistonD.TransY = 0
End Sub

' v0.94 : le kickback claque comme un flipper (memes fichiers de son que les flippers, gauche ou droit).
' Joues directement, sans l'etiquette DOFFlippers : aucun changement cote DOF.
Sub SonKickback(cote, obj)
    If cote = 1 Then
        PlaySoundAtLevelStatic "Flipper_Attack-L01", FlipperUpAttackMaximumSoundLevel, obj
        PlaySoundAtLevelStatic "Flipper_L0" & Int(Rnd * 9) + 1, FlipperUpSoundLevel, obj
    Else
        PlaySoundAtLevelStatic "Flipper_Attack-R01", FlipperUpAttackMaximumSoundLevel, obj
        PlaySoundAtLevelStatic "Flipper_R0" & Int(Rnd * 9) + 1, FlipperUpSoundLevel, obj
    End If
End Sub

Sub TrigKickbackD_Hit()
    If Not KickbackArmeD Or Not GameOn Or Tilted Or AutoTest Then Exit Sub
    If ActiveBall.VelY < 0 Then Exit Sub
    KickbackArmeD = False
    DOF DOF_KickbackD, 2
    LedKickback
    ActiveBall.VelX = 0
    ActiveBall.VelY = -KickbackForce
    SonKickback 2, TrigKickbackD
    PasPistonD = 0 : tmrKickPistonD_Timer : tmrKickPistonD.Enabled = True
    AjoutScore 10000, 1000
    DMDAnim "kickback", 3
    DMDMessage "KICKBACK", "BILLE RENVOYEE", 1500
    MajLumieres
End Sub

Sub TrigKickback_Hit()
    If Not KickbackArme Or Not GameOn Or Tilted Or AutoTest Then Exit Sub
    If ActiveBall.VelY < 0 Then Exit Sub            ' bille qui remonte (deja relancee)
    KickbackArme = False
    DOF DOF_KickbackG, 2
    LedKickback
    ActiveBall.VelX = 0
    ActiveBall.VelY = -KickbackForce
    SonKickback 1, TrigKickback
    PasPiston = 0 : tmrKickPiston_Timer : tmrKickPiston.Enabled = True     ' la tige jaillit tout de suite (mini-plunger)
    AjoutScore 10000, 1000
    DMDAnim "kickback", 3
    DMDMessage "KICKBACK", "BILLE RENVOYEE", 1500
    MajLumieres
End Sub

Sub GateLanceur_Hit() : SoundPlayfieldGate : End Sub

'--- v0.83 : BARRAGE (pare-feu) sous les bumpers ---
' Monte quand la bille est tiree, si les barrettes de RAM ne sont pas toutes abaissees : la bille qui
' redescend des couloirs du haut glisse dessus vers la droite du ventirad, au lieu de rester coincee
' derriere les barrettes levees. Redescend des que toutes les billes en jeu sont arrivees au milieu du
' plateau (y > 1000), ou des que les 4 barrettes sont abaissees (le passage est alors libre).
Dim BarrageVoulu, BarrageZ
BarrageVoulu = False : BarrageZ = -60
Const BARRAGE_X0 = 348, BARRAGE_Y0 = 616, BARRAGE_X1 = 600, BARRAGE_Y1 = 694

Function ToutesRamBas()
    ToutesRamBas = DropH.IsDropped And DropA.IsDropped And DropC.IsDropped And DropK.IsDropped
End Function

Sub MonterBarrage()
    If ToutesRamBas() Then Exit Sub
    If Not BarrageVoulu Then DOF DOF_Barrage, 2
    BarrageVoulu = True
    tmrBarrage.Enabled = True
End Sub

Sub BaisserBarrage()
    If BarrageVoulu And Not Barrage.IsDropped Then DOF DOF_BarrageMoteur, 2    ' vibreur : le barrage redescend
    BarrageVoulu = False
    Barrage.IsDropped = True
    tmrBarrage.Enabled = True
End Sub

' une bille touche-t-elle (ou presque) la ligne du barrage ? (on ne le monte pas sous une bille)
Function BilleSurBarrage()
    Dim b, dx, dy, t, px, py
    BilleSurBarrage = False
    dx = BARRAGE_X1 - BARRAGE_X0 : dy = BARRAGE_Y1 - BARRAGE_Y0
    For Each b In GetBalls
        t = ((b.X - BARRAGE_X0) * dx + (b.Y - BARRAGE_Y0) * dy) / (dx * dx + dy * dy)
        If t < 0 Then t = 0
        If t > 1 Then t = 1
        px = BARRAGE_X0 + t * dx : py = BARRAGE_Y0 + t * dy
        If (b.X - px) ^ 2 + (b.Y - py) ^ 2 < 34 ^ 2 Then BilleSurBarrage = True : Exit Function
    Next
End Function

' toutes les billes en jeu (hors couloir du lanceur) sont-elles au milieu du plateau ?
Function BillesAuMilieu()
    Dim b, n
    BillesAuMilieu = True : n = 0
    For Each b In GetBalls
        If b.X < 895 Then
            n = n + 1
            If b.Y < 1000 Then BillesAuMilieu = False : Exit Function
        End If
    Next
    If n = 0 Then BillesAuMilieu = False
End Function

Sub tmrBarrage_Timer()
    If BarrageVoulu Then
        If ToutesRamBas() Or Not GameOn Or Tilted Then
            BaisserBarrage
        ElseIf BarrageZ >= 0 And BillesAuMilieu() Then
            BaisserBarrage
        End If
    End If
    If BarrageVoulu Then
        If Barrage.IsDropped Then
            If BilleSurBarrage() Then Exit Sub        ' attendre que la place soit libre
            Barrage.IsDropped = False
            DOF DOF_BarrageMoteur, 2                  ' vibreur : le barrage se leve
            PlaySoundAtLevelStatic "Drop_Target_Reset_" & (Int(Rnd * 6) + 1), 1, BarrageVisuel   ' son seul, sans DOF
        End If
        BarrageZ = BarrageZ + 6
        If BarrageZ > 0 Then BarrageZ = 0
    Else
        BarrageZ = BarrageZ - 4
        If BarrageZ <= -60 Then BarrageZ = -60 : tmrBarrage.Enabled = False
    End If
    BarrageVisuel.TransZ = BarrageZ
End Sub

'--- Rampes UPLOAD (gauche) et DOWNLOAD (droite) : 10 000, l'autre rampe dans les 4 s = combo 25 000 ---
Dim RampesFaites, DerniereRampe
RampesFaites = 0
DerniereRampe = 0

' En haut de chaque rampe, un trou capte la bille ; elle est relachee doucement au depart
' du fil de retour (evite que les tirs rapides fassent decoller la bille).
Dim RelaisSlot(3)
Sub KickerTour_Hit() : EntreeRelais 1, KickerTour, tmrSortieTour : PorteApres 1, 650 : DMDAnimSuite "punch", 3 : InsertCoin : LedHP 2 : End Sub
Sub KickerPhone_Hit() : EntreeRelais 2, KickerPhone, tmrSortiePhone : PorteApres 2, 650 : EntreePhone : LedHP 2 : End Sub

' v1.00 (Daniel) : la bille dans le smartphone fait d'abord arriver un SMS (logo en grand) ; l'appel
' telephonique ne vient qu'au 3e passage (compte remis a zero a chaque partie)
Const PHONE_APPEL_TOUS = 3
Dim PhoneEntrees, SmsImage : PhoneEntrees = 0 : SmsImage = -1
Sub EntreePhone()
    PhoneEntrees = PhoneEntrees + 1
    If PhoneEntrees >= PHONE_APPEL_TOUS Then
        PhoneEntrees = 0
        DMDAnimSuite "appel", 3             ' v1.02 : apres l'animation DOWNLOAD de la rampe
        AppelPhone
    Else
        DMDAnimSuite "sms", 3
        SmsPhone
    End If
End Sub

Sub SmsPhone()
    If AutoTest Then Exit Sub
    If AppelImage >= 0 Then Exit Sub        ' un appel sonne deja
    If SmsImage < 0 Then SonInterface "snd_d_message" : DOF DOF_Phone, 2      ' v1.08 (Daniel) : remplace snd_sms
    SmsImage = 0
    PhoneEcran.Image = "phone_sms_0"
    tmrPhoneSms.Enabled = True
End Sub
Sub tmrPhoneSms_Timer()
    If SmsImage < 0 Then tmrPhoneSms.Enabled = False : Exit Sub
    SmsImage = SmsImage + 1
    If SmsImage >= 25 Or AppelImage >= 0 Then           ' 25 x 80 ms : notification affichee 2 s
        tmrPhoneSms.Enabled = False
        SmsImage = -1
        If AppelImage < 0 Then PhoneEcran.Image = "jouet_phone"
        Exit Sub
    End If
    PhoneEcran.Image = "phone_sms_" & (SmsImage Mod 4)
End Sub

' v0.87 : la bille entre dans la borne d'arcade ; v1.05 (Daniel) : son "enter arcade"
Sub InsertCoin()
    If AutoTest Then Exit Sub
    SonInterface "snd_d_enter_arcade"
    DOF DOF_Borne, 2
End Sub

' v0.87 : la bille entre dans le smartphone : appel entrant a l'ecran (combine qui tremble) et sonnerie
Dim AppelImage
AppelImage = -1
Sub AppelPhone()
    If AutoTest Then Exit Sub
    If AppelImage < 0 Then SonInterface "snd_appel" : DOF DOF_Phone, 2     ' pas de double sonnerie si un appel est en cours
    AppelImage = 0
    PhoneEcran.Image = "phone_appel_0"
    tmrPhoneAppel.Enabled = True
End Sub
Sub tmrPhoneAppel_Timer()
    AppelImage = AppelImage + 1
    If AppelImage >= 30 Then                             ' 30 x 80 ms : duree de la sonnerie (2,4 s)
        tmrPhoneAppel.Enabled = False
        AppelImage = -1
        PhoneEcran.Image = "jouet_phone"
        Exit Sub
    End If
    PhoneEcran.Image = "phone_appel_" & (AppelImage Mod 6)
End Sub

'--- v0.53 : portes des jouets. La bille qui commence a monter une rampe ouvre le panneau de la borne
' (UPLOAD) ou la trappe du smartphone (DOWNLOAD) ; si elle redescend, la porte se referme ; si elle entre,
' la porte se referme juste apres. Securite : fermeture au bout de 4 s.
Dim PorteAngle(2), PorteCible(2), PorteFin(2)
Const PORTE_OUVERTE = 72
' v1.20b (Daniel) : son "passage rampe" des que la bille s'engage sur UPLOAD ou DOWNLOAD (en montant)
Sub TrigBoucheUpload_Hit() : If ActiveBall.VelY < 0 Then SonDaniel "snd_d_rampe", 600
End Sub
Sub TrigBoucheDownload_Hit() : If ActiveBall.VelY < 0 Then SonDaniel "snd_d_rampe", 600
End Sub
Sub TrigEntreeUpload_Hit() : If ActiveBall.VelY < 0 Then OuvrirPorte 1
End Sub
Sub TrigEntreeUpload_UnHit() : If ActiveBall.VelY > 0 Then PorteApres 1, 150
End Sub
Sub TrigEntreeDownload_Hit() : If ActiveBall.VelY < 0 Then OuvrirPorte 2
End Sub
Sub TrigEntreeDownload_UnHit() : If ActiveBall.VelY > 0 Then PorteApres 2, 150
End Sub
Sub OuvrirPorte(n)
    If PorteCible(n) <> PORTE_OUVERTE Then DOF DOF_PorteJouet, 2     ' vibreur seulement quand la porte s'ouvre
    PorteCible(n) = PORTE_OUVERTE
    PorteFin(n) = GameTime + 4000
End Sub
Sub PorteApres(n, ms)
    PorteFin(n) = GameTime + ms
End Sub
Sub tmrPortes_Timer()
    Dim n
    For n = 1 To 2
        If PorteFin(n) > 0 And GameTime > PorteFin(n) Then
            PorteCible(n) = 0
            PorteFin(n) = 0
        End If
        If Abs(PorteCible(n) - PorteAngle(n)) > 0.2 Then
            PorteAngle(n) = PorteAngle(n) + (PorteCible(n) - PorteAngle(n)) * 0.28
        Else
            PorteAngle(n) = PorteCible(n)
        End If
    Next
    BornePorte.ObjRotX = PorteAngle(1) : BornePorteLum.ObjRotX = PorteAngle(1)
    PhoneTrappe.ObjRotX = -PorteAngle(2) : PhoneTrappeLum.ObjRotX = -PorteAngle(2)
End Sub

' v0.63 : poches entre tunnels et rampes : la bille est aspiree puis relancee sur le rail le plus proche
Sub PocheG_Hit() : EntreePoche 1, PocheG, tmrSortieTour : End Sub
Sub PocheD_Hit() : EntreePoche 2, PocheD, tmrSortiePhone : End Sub
Sub EntreePoche(n, k, tmr)
    DOF DOF_Trou, 2
    RelaisSlot(n) = 0
    If AutoTest Then RelaisSlot(n) = ATSlotProche(k.X, k.Y)
    SoundSaucerLock
    PlaySoundAtLevelStatic "snd_mecanisme", 0.9, k
    If Not AutoTest Then SonInterface "snd_d_tunnel"      ' v1.09 (Daniel) : son pipe-mario, la bille est aspiree
    ' v0.97 : vrai trou (kicker traversant) : la bille tombe a travers le plateau, puis elle est posee dans la
    ' corbeille cachee sous le tablier, qui la supprime (tmrPocheChute, Corbeille_Hit)
    Set PocheBille(n) = ActiveBall : Set PocheK(n) = k
    PocheT(n) = 0
    tmrPocheChute.Enabled = True
    If RelaisSlot(n) > 0 Then
        Set ATBalle(RelaisSlot(n)) = Nothing
        ATEnTransit = ATEnTransit + 1
    End If
    If GameOn And Not Tilted Then
        FinSkill
        AjoutScore 7500, 750
        DMDAnim "console", 2
        DMDMessage "PORTE DEROBEE", "7 500", 1200
    End If
    tmr.Enabled = True
End Sub

Const CORBEILLE_X = 300, CORBEILLE_Y = 2140     ' kicker cache sous le tablier (construire_table.py)
Dim CorbeilleAttendue : CorbeilleAttendue = 0   ' billes tombees dans un trou, en route vers la corbeille
Sub Corbeille_Hit()
    If CorbeilleAttendue > 0 Then
        CorbeilleAttendue = CorbeilleAttendue - 1
        Corbeille.DestroyBall
    Else
        Corbeille.Kick 90, 3                ' securite : une bille en jeu qui passerait la est renvoyee vers le drain
    End If
End Sub
Dim PocheBille(2), PocheK(2), PocheT(2)
Set PocheK(1) = Nothing : Set PocheK(2) = Nothing
Sub tmrPocheChute_Timer()
    Dim n, encore, z
    encore = False
    For n = 1 To 2
        If Not PocheK(n) Is Nothing Then
            PocheT(n) = PocheT(n) + 1
            z = -99
            On Error Resume Next
            z = PocheBille(n).Z
            On Error GoTo 0
            If z < -40 Or PocheT(n) > 40 Then          ' sous le plateau (ou securite 0,6 s) : vers la corbeille
                On Error Resume Next
                CorbeilleAttendue = CorbeilleAttendue + 1
                PocheBille(n).VelX = 0 : PocheBille(n).VelY = 0 : PocheBille(n).VelZ = 0
                PocheBille(n).X = CORBEILLE_X : PocheBille(n).Y = CORBEILLE_Y : PocheBille(n).Z = 25
                On Error GoTo 0
                Set PocheK(n) = Nothing : Set PocheBille(n) = Nothing
            Else
                encore = True
            End If
        End If
    Next
    If Not encore Then tmrPocheChute.Enabled = False
End Sub

Sub EntreeRelais(n, k, tmr)
    RelaisSlot(n) = 0
    If AutoTest Then RelaisSlot(n) = ATSlotProche(k.X, k.Y)
    SoundSaucerLock                 ' avant DestroyBall : le son se place grace a la bille
    PlaySoundAtLevelStatic "snd_mecanisme", 0.9, k     ' mecanisme qui remonte la bille vers le rail
    k.DestroyBall
    If RelaisSlot(n) > 0 Then
        Set ATBalle(RelaisSlot(n)) = Nothing
        ATEnTransit = ATEnTransit + 1
    End If
    Rampe n
    tmr.Enabled = True
End Sub

Sub tmrSortieTour_Timer() : tmrSortieTour.Enabled = False : SortieRelais 1, KickerSortieTour, 180 : End Sub
Sub tmrSortiePhone_Timer() : tmrSortiePhone.Enabled = False : SortieRelais 2, KickerSortiePhone, 200 : End Sub

Sub SortieRelais(n, k, angle)
    Dim b
    Set b = k.CreateSizedBall(25)
    k.Kick angle, 2
    SoundSaucerKick 1, k
    If Not b Is Nothing Then Waddball b, False   ' son de roulement sur le rail metallique (s'arrete au retour au plateau)
    If RelaisSlot(n) > 0 Then
        Set ATBalle(RelaisSlot(n)) = b
        ATEnTransit = ATEnTransit - 1
        RelaisSlot(n) = 0
    End If
End Sub

Sub Rampe(n)
    AmbianceCarte 3 + n                     ' v0.76 : carte mere (4 UPLOAD, 5 DOWNLOAD)
    If n = 1 Then
        SonInterface "snd_lane"
        DOF DOF_RampeUpload, 2
    Else
        SonInterface "snd_lane"
        DOF DOF_RampeDownload, 2
    End If
    If Not GameOn Or Tilted Then Exit Sub
    FinSkill
    If n = 1 Then DMDAnim "upload", 3 Else DMDAnim "phone", 3     ' v1.02 : rampe UPLOAD / DOWNLOAD
    B2SRampeFin(n) = GameTime + 1600                                ' v1.24 : le jouet clignote au backglass
    RampesFaites = RampesFaites + 1
    SerieAffichee = False
    SerieRampes n                           ' v0.92 : 4 fois la meme rampe d'affilee = bonus
    If n = 2 Then EcranTactile
    If n = 1 Then EvenementMode "UPLOAD" Else EvenementMode "DOWNLOAD"
    TirCombo n + 1                          ' v1.22 : triple / super combo
    If MultiballActif Then
        JackpotRampe n
        MajLumieres
        Exit Sub
    End If
    If DerniereRampe <> 0 And DerniereRampe <> n Then
        AjoutScore 25000, 2500
        SonInterface "snd_combo"
        DMDMessage "COMBO RAMPES", "UPLOAD + DOWNLOAD", 1600
        VirusCombo                          ' v1.18
        DerniereRampe = 0
        tmrComboRampe.Enabled = False
    Else
        AjoutScore 10000, 1000
        If n = 1 Then DMDMessage "UPLOAD", "DONNEES ENVOYEES", 1200 Else DMDMessage "DOWNLOAD", EcranTexte, 1500
        If SerieAffichee And SerieNb >= 2 Then DMDMessage SerieTexte1, SerieTexte2, 1600     ' v0.92 : serie en cours
        DerniereRampe = n
        tmrComboRampe.Enabled = False
        tmrComboRampe.Enabled = True
    End If
    MajLumieres
End Sub

' v0.92 : SERIE DE RAMPES (v1.00 : 3 fois au lieu de 4). La bille entre 3 fois d'affilee dans le jouet de la MEME rampe (borne d'arcade
' pour UPLOAD, smartphone pour DOWNLOAD) : bonus de 250 000 et la serie repart. L'autre rampe (ou une
' nouvelle bille) remet la serie a zero. Au DMD : progression a partir du 2e passage.
Dim SerieRampe, SerieNb : SerieRampe = 0 : SerieNb = 0
Const SERIE_BUT = 3                         ' v1.00 (Daniel) : 4 avant
Sub SerieRampes(n)
    Dim nom
    If n = SerieRampe Then SerieNb = SerieNb + 1 Else SerieRampe = n : SerieNb = 1
    If n = 1 Then nom = "BORNE ARCADE" Else nom = "SMARTPHONE"     ' v1.22 : le jouet de la rampe
    If SerieNb >= SERIE_BUT Then
        SerieNb = 0
        DOF DOF_SerieRampes, 2
        AjoutScore 250000, 25000
        ' v1.22 (Daniel) : la serie est mise en avant : "3 BILLES ! / <jouet>" en flash, puis SCORE X3 geant
        DonnerMult 3, SERIE_BUT & " BILLES", nom
        SerieAffichee = False
        B2SSerieFin = GameTime + 3200 : B2SSerieJouet = n           ' v1.24 : jouet et voyants en flash
        VirusSortir VIRUS_COMBO_DUREE, 1                              ' v1.24 (Daniel) : 3 billes = le boss sort
    ElseIf SerieNb >= 2 Then
        SerieAffichee = True
        SerieTexte1 = nom & " " & SerieNb & "/" & SERIE_BUT
        SerieTexte2 = "ENCORE " & (SERIE_BUT - SerieNb) & " = SCORE X3"
    End If
End Sub
Dim SerieAffichee, SerieTexte1, SerieTexte2 : SerieAffichee = False

Sub tmrComboRampe_Timer()
    tmrComboRampe.Enabled = False
    DerniereRampe = 0
    MajLumieres
End Sub

'==============================================================================
' MULTIBALL ROOT ACCESS
'   3 billes verrouillees au CPU (H-A-C-K puis trou) -> multiball a 3 billes.
'   Chaque rampe = JACKPOT (100 000, +50 000 a chaque jackpot) ; les deux rampes
'   allument le SUPER JACKPOT "BLANC" au CPU (500 000) : les cibles s'abaissent seules.
'==============================================================================
Sub DebutMultiball()
    ArreterCourse                           ' v0.80 : le multiball prend la main sur NEON RUN
    MultiballActif = True
    JackpotsRampes = 0
    JackpotValeur = 100000
    SuperJackpotAllume = False
    MultiballTotal = 0
    SonInterface "snd_extraball"
    DOF DOF_Multiball, 1
    DOF DOF_Shaker, 2
    tmrMessage.Enabled = False
    DMDAnim "multiball", 4
    DMDMessage "ROOT ACCESS", "MULTIBALL !", 2500
    VitesseVentilo = 24
    ' ball save de 15 s
    BallSaveActif = True
    BallSaveReste = 15
    BilleLancee = True
    tmrBallSave.Enabled = True
    lShootAgain.State = 2
    ' deux billes lancees automatiquement depuis le couloir du lanceur
    AutoLancesEnAttente = AutoLancesEnAttente + 2
    tmrAutoLance.Enabled = True
    MajLumieres
End Sub

' Lance une bille du couloir du lanceur, a la vitesse d'un tir a fond (mesuree : 40)
Sub tmrAutoLance_Timer()
    If AutoLancesEnAttente <= 0 Then
        tmrAutoLance.Enabled = False
        Exit Sub
    End If
    AutoLancesEnAttente = AutoLancesEnAttente - 1
    BallRelease.CreateSizedBall 25
    BallRelease.Kick 0, 40
    BallsOnPF = BallsOnPF + 1
    SoundPlungerReleaseBall
    DOF DOF_Lanceur, 2
    If AutoLancesEnAttente <= 0 Then tmrAutoLance.Enabled = False
End Sub

Sub JackpotRampe(n)
    Dim bit
    If n = 1 Then bit = 1 Else bit = 2
    If (JackpotsRampes And bit) = 0 Then
        JackpotsRampes = JackpotsRampes Or bit
        AjoutScore JackpotValeur, 0
        MultiballTotal = MultiballTotal + JackpotValeur
        SonInterface "snd_jackpot"
        DOF DOF_Jackpot, 2
        DMDAnim "jackpot", 4
        DMDMessage "JACKPOT", FormatScore(JackpotValeur), 1600
        JackpotValeur = JackpotValeur + 50000
        If JackpotsRampes = 3 Then
            SuperJackpotAllume = True
            ' ouvre le CPU : les cibles s'abaissent
            DropH.IsDropped = True : DropA.IsDropped = True
            DropC.IsDropped = True : DropK.IsDropped = True
            DropBas(1) = True : DropBas(2) = True : DropBas(3) = True : DropBas(4) = True
            CPUOuvert = True
            tmrMessage.Enabled = False
            DMDMessage "SUPER JACKPOT", "VISEZ LE CPU", 2000
        End If
    Else
        AjoutScore 10000, 1000
    End If
End Sub

Sub SuperJackpot()
    Dim v
    v = 500000
    SuperJackpotAllume = False
    JackpotsRampes = 0
    AjoutScore v, 0
    MultiballTotal = MultiballTotal + v
    KnockerSolenoid
    SonInterface "snd_rgb"
    DOF DOF_Jackpot, 2
    DOF DOF_Knocker, 2
    DOF DOF_Shaker, 2
    DOF DOF_RGBComplet, 2
    tmrMessage.Enabled = False
    DMDAnim "jackpot", 4
    DMDMessage "SUPER JACKPOT BLANC", FormatScore(v), 2500
End Sub

Sub FinMultiball()
    MultiballActif = False
    SuperJackpotAllume = False
    VitesseVentilo = 6
    DOF DOF_Multiball, 0
    tmrMessage.Enabled = False
    DMDMessage "FIN ROOT ACCESS", "TOTAL " & FormatScore(MultiballTotal), 2000
    MajLumieres
End Sub

'==============================================================================
' MODES DE LA CARTOUCHE
'   La cartouche lance le mode suivant (30 s). Les tirs utiles clignotent, le DMD
'   affiche le mode et le temps restant. Quand les 7 modes ont ete joues, la
'   cartouche lance le mode final OVERRIDE (45 s, tous les tirs valent 250 000).
'==============================================================================
Const NbModes = 7
Dim NomsModes
NomsModes = Array("", "BOOT", "PHISHING", "MOT DE PASSE", "BRUTE FORCE", "TELECHARGEMENT", "RETRO GLITCH", "OVERCLOCK", "OVERRIDE")
Dim ModeSuivant(4), ModesJoues(4)
Dim ModeActif, ModeTemps, ModeCompte, ModeTotal, ModeCibles, ModeEtape, FacteurScore
Dim MDPSequence(4), ShotsMDP
ModeActif = 0 : FacteurScore = 1
ShotsMDP = Array("ORBITE_G", "UPLOAD", "DOWNLOAD", "ORBITE_D")

Sub InitModesJoueur(p)
    ModeSuivant(p) = 1
    ModesJoues(p) = 0
End Sub

' Appele par la cartouche quand aucun mode n'est en cours
Sub DemarrerMode()
    Dim i
    If ModesJoues(CurPlayer) >= NbModes Then
        ModeActif = 8
        ModeTemps = 45
        ModesJoues(CurPlayer) = 0          ' le cycle recommence apres OVERRIDE
        ModeSuivant(CurPlayer) = 1
    Else
        ModeActif = ModeSuivant(CurPlayer)
        ModeTemps = 30
        ModeSuivant(CurPlayer) = ModeSuivant(CurPlayer) Mod NbModes + 1
        ModesJoues(CurPlayer) = ModesJoues(CurPlayer) + 1
    End If
    ModeCompte = 0 : ModeTotal = 0 : ModeEtape = 0 : FacteurScore = 1
    Select Case ModeActif
        Case 1 : ModeCibles = "ORBITE_G ORBITE_D"
        Case 2 : ModeCibles = "PHONE"
        Case 3
            For i = 0 To 3
                MDPSequence(i) = ShotsMDP(Int(Rnd * 4))
            Next
            ModeCibles = MDPSequence(0)
        Case 4 : ModeCibles = "SPIN"
        Case 5 : ModeCibles = "UPLOAD DOWNLOAD"
        Case 6 : ModeCibles = "GLITCH"
                 If Not MANETTES_ACTIVES Then VirusSortir ModeTemps * 1000, 2      ' v1.18
        Case 7
            ModeCibles = "CPU"
            FacteurScore = 2
            VitesseVentilo = 36
        Case 8 : ModeCibles = "ORBITE_G ORBITE_D UPLOAD DOWNLOAD CPU GLITCH"
                 If Not MANETTES_ACTIVES Then VirusSortir ModeTemps * 1000, 2      ' v1.18
    End Select
    SonInterface "snd_hack"
    DOF DOF_ModeDebut, 2
    If ModeActif = 8 Then DOF DOF_Override, 1
    tmrMessage.Enabled = False
    DMDAnim "ordi", 3
    DMDMessage NomsModes(ModeActif), ConsigneMode(), 2500
    tmrMode.Interval = 1000
    tmrMode.Enabled = True
    MajLumieres
End Sub

Function ConsigneMode()
    Select Case ModeActif
        Case 1 : ConsigneMode = "TIREZ LES ORBITES"
        Case 2 : ConsigneMode = "ENTREZ DANS LE SMARTPHONE"
        Case 3 : ConsigneMode = "CODE : " & NomTir(ModeCibles)
        Case 4 : ConsigneMode = "FAITES TOURNER LE SPINNER"
        Case 5 : ConsigneMode = "TIREZ LES RAMPES"
        Case 6 : If MANETTES_ACTIVES Then ConsigneMode = "VISEZ LA CIBLE GLITCH" Else ConsigneMode = "TOUCHEZ LE VIRUS 3 FOIS"
        Case 7 : ConsigneMode = "POINTS X2 - VISEZ LE CPU"
        Case 8 : ConsigneMode = "TOUS LES TIRS : 250 000"
    End Select
End Function

Function NomTir(t)
    Select Case t
        Case "ORBITE_G" : NomTir = "ORBITE GAUCHE"
        Case "ORBITE_D" : NomTir = "ORBITE DROITE"
        Case "UPLOAD" : NomTir = "UPLOAD"
        Case "DOWNLOAD" : NomTir = "DOWNLOAD"
        Case Else : NomTir = t
    End Select
End Function

' Le tir t est-il encore attendu par le mode ?
Function TirAttendu(t)
    TirAttendu = (ModeActif > 0) And (InStr(" " & ModeCibles & " ", " " & t & " ") > 0)
End Function

Sub RetirerCible(t)
    ModeCibles = Trim(Replace(" " & ModeCibles & " ", " " & t & " ", " "))
End Sub

' Evenements de jeu transmis au mode en cours
Sub EvenementMode(t)
    If ModeActif = 0 Or Not GameOn Or Tilted Then Exit Sub
    Select Case ModeActif
        Case 1          ' BOOT : les deux orbites
            If TirAttendu(t) Then GainMode 50000, t, 2, 100000
        Case 2          ' PHISHING : trois entrees dans le smartphone (v0.66)
            If t = "PHONE" Then
                ModeCompte = ModeCompte + 1
                AjoutScore 40000, 0
                ModeTotal = ModeTotal + 40000
                SonInterface "snd_lane"
                DMDMessage NomsModes(ModeActif) & " " & ModeCompte & "/3", "+" & FormatScore(40000 * FacteurScore), 1200
                If ModeCompte >= 3 Then FinMode True, 150000
            End If
        Case 3          ' MOT DE PASSE : 4 tirs dans l'ordre
            If t = ModeCibles Then
                ModeEtape = ModeEtape + 1
                ModeCompte = ModeEtape
                AjoutScore 50000, 0
                ModeTotal = ModeTotal + 50000
                SonInterface "snd_bip"
                If ModeEtape >= 4 Then
                    FinMode True, 200000
                Else
                    ModeCibles = MDPSequence(ModeEtape)
                    DMDMessage "CODE " & ModeEtape & "/4 OK", "SUIVANT : " & NomTir(ModeCibles), 1500
                End If
            End If
        Case 4          ' BRUTE FORCE : spinner
            If t = "SPIN" Then
                ModeCompte = ModeCompte + 1
                AjoutScore 2000, 0
                ModeTotal = ModeTotal + 2000
                If ModeCompte >= 60 Then FinMode True, 150000
            End If
        Case 5          ' TELECHARGEMENT : 4 rampes
            If t = "UPLOAD" Or t = "DOWNLOAD" Then
                ModeCompte = ModeCompte + 1
                AjoutScore 75000, 0
                ModeTotal = ModeTotal + 75000
                SonInterface "snd_lane"
                DMDMessage "TELECHARGEMENT", ModeCompte * 25 & " %", 1200
                If ModeCompte >= 4 Then FinMode True, 250000
            End If
        Case 6          ' RETRO GLITCH : 3 coups sur la cible GLITCH
            If t = "GLITCH" Then
                ModeCompte = ModeCompte + 1
                AjoutScore 50000, 0
                ModeTotal = ModeTotal + 50000
                SonInterface "snd_glitch"
                DMDMessage "G!L#T%C@H " & ModeCompte & "/" & GlitchBut, "8-BIT MODE", 1200
                If ModeCompte >= GlitchBut Then FinMode True, 150000
            End If
        Case 7          ' OVERCLOCK : points x2, CPU 200 000
            If t = "CPU" Then
                AjoutScore 100000, 0      ' x2 = 200 000
                ModeTotal = ModeTotal + 200000
                SonInterface "snd_jackpot"
                DMDMessage "OVERCLOCK", "CPU 200,000", 1500
            End If
        Case 8          ' OVERRIDE : tous les tirs
            If TirAttendu(t) Then
                RetirerCible t
                ModeCompte = ModeCompte + 1
                AjoutScore 250000, 0
                ModeTotal = ModeTotal + 250000
                SonInterface "snd_jackpot"
                DOF DOF_Jackpot, 2
                DMDMessage "OVERRIDE " & ModeCompte & "/6", "+250,000", 1200
                If ModeCibles = "" Then FinMode True, 1000000
            End If
    End Select
    MajLumieres
End Sub

' Un tir attendu de plus (modes ou chaque cible ne compte qu'une fois)
Sub GainMode(valeur, t, nb, bonus)
    RetirerCible t
    ModeCompte = ModeCompte + 1
    AjoutScore valeur, 0
    ModeTotal = ModeTotal + valeur
    SonInterface "snd_lane"
    DMDMessage NomsModes(ModeActif) & " " & ModeCompte & "/" & nb, "+" & FormatScore(valeur * FacteurScore), 1200
    If ModeCompte >= nb Then FinMode True, bonus
End Sub

Sub tmrMode_Timer()
    If ModeActif = 0 Then
        tmrMode.Enabled = False
        Exit Sub
    End If
    ModeTemps = ModeTemps - 1
    If ModeTemps = 5 Then SonInterface "snd_bip"
    If ModeTemps <= 0 Then
        FinMode False, 0
    ElseIf Not MsgActif Then
        DMDScore
    End If
End Sub

' Fin du mode : reussi (bonus) ou temps ecoule
Sub FinMode(reussi, bonus)
    Dim nom
    If VirusRaison = 2 Then VirusRentrer          ' v1.18
    nom = NomsModes(ModeActif)
    tmrMode.Enabled = False
    If ModeActif = 7 Then VitesseVentilo = 6
    If ModeActif = 8 Then DOF DOF_Override, 0
    FacteurScore = 1
    If reussi Then
        AjoutScore bonus, 0
        ModeTotal = ModeTotal + bonus
        SonInterface "snd_rgb"
        DOF DOF_ModeFin, 2
        tmrMessage.Enabled = False
        If ModeActif = 8 Then
            KnockerSolenoid
            DMDMessage "SYSTEME OVERRIDE", "TOTAL " & FormatScore(ModeTotal), 3500
        Else
            DMDMessage nom & " REUSSI", "TOTAL " & FormatScore(ModeTotal), 2500
        End If
    Else
        tmrMessage.Enabled = False
        DMDMessage nom & " TERMINE", "TOTAL " & FormatScore(ModeTotal), 2000
    End If
    ModeActif = 0
    ModeCibles = ""
    MajLumieres
End Sub

'==============================================================================
' v0.80 : NEON RUN - LE NEXACORE SE RETOURNE
'   Quand les 4 barrettes de RAM sont enfoncees (hors multiball et hors mode de la cartouche), le bloc
'   ventirad monte, fait un demi-tour vers la droite et montre son ecran. v0.97 : la course aux tirs est
'   remplacee par le mini-jeu video NEON RUN sur le DMD (voir plus bas), bille bloquee pendant le jeu.
'==============================================================================
Const PivotX = 468, PivotY = 722        ' centre du bloc (pc3d.VENTI_PIVOT)
Const FanDY = 30, FanZ = 44             ' ventilateur par rapport au pivot (pc3d.VENTI_FAN)
Const BlocMontee = 16
Dim CourseActive, CourseFin, CourseNb(4)
Dim BlocEtat, BlocPas, BlocAngle, BlocHaut, BlocDepart, CourseImage, CoursePause
CourseActive = False : BlocEtat = 0 : BlocAngle = 0 : BlocHaut = 0 : CourseFin = 0
' BlocEtat : 0 repos, 1 montee, 2 demi-tour, 3 ecran face au joueur, 4 demi-tour retour, 5 descente
' CourseFin : 0 en cours, 1 gagne, 2 perdu, 3 interrompu

Sub LancerCourse()
    CourseActive = True
    CourseNb(CurPlayer) = CourseNb(CurPlayer) + 1
    CourseFin = 0 : CoursePause = 0 : CourseImage = 0
    SonInterface "snd_d_video_mode"         ' v1.08 (Daniel) : activation du video mode (remplace snd_hack ici)
    PlaySoundAtLevelStatic "snd_rotation_bloc", 1.0, Ventirad     ' v0.92 : moteur et engrenages du NEXACORE qui tourne
    tmrMessage.Enabled = False
    tmrSequence.Enabled = False
    BlocEtat = 1 : BlocPas = 0
    DOF DOF_Nexacore, 1
    tmrCourseBloc.Enabled = True
    tmrCourseEcran.Enabled = True
    LancerMiniJeu                           ' v0.97 : la bille reste bloquee, le jeu se joue sur le DMD
    MajLumieres
End Sub

' Fin de balle, tilt ou multiball : le mini-jeu s'arrete et le bloc revient
Sub ArreterCourse()
    If Not CourseActive Then Exit Sub
    FinMiniJeu True
    If CourseFin = 0 Then CourseFin = 3
    If BlocEtat >= 1 And BlocEtat <= 3 Then RetournerBloc
End Sub

Sub RetournerBloc()
    BlocEtat = 4 : BlocPas = 0 : BlocDepart = BlocAngle
    DOF DOF_Nexacore, 1
    PlaySoundAtLevelStatic "snd_rotation_bloc", 1.0, Ventirad     ' v0.92 : meme mecanisme au retour
    tmrCourseBloc.Enabled = True
End Sub

Function Lisse(k)
    If k > 1 Then k = 1
    Lisse = k * k * (3 - 2 * k)
End Function

' Mouvement du bloc (20 ms) : montee 0,4 s, demi-tour 1,2 s ; retour dans l'autre sens
Sub tmrCourseBloc_Timer()
    BlocPas = BlocPas + 1
    Select Case BlocEtat
        Case 1
            BlocHaut = BlocMontee * Lisse(BlocPas / 20)
            If BlocPas >= 20 Then BlocEtat = 2 : BlocPas = 0
        Case 2
            BlocAngle = -180 * Lisse(BlocPas / 60)       ' angle negatif : la face avant part vers la droite
            If BlocPas >= 60 Then BlocEtat = 3 : BlocPas = 0 : tmrCourseBloc.Enabled = False : DOF DOF_Nexacore, 0
        Case 4
            BlocAngle = BlocDepart * (1 - Lisse(BlocPas / 60))
            If BlocPas >= 60 Then BlocEtat = 5 : BlocPas = 0 : BlocDepart = BlocHaut
        Case 5
            BlocHaut = BlocDepart * (1 - Lisse(BlocPas / 20))
            If BlocPas >= 20 Then
                BlocEtat = 0 : BlocAngle = 0 : BlocHaut = 0
                DOF DOF_Nexacore, 0
                CourseActive = False : CourseFin = 0
                tmrCourseBloc.Enabled = False
                tmrCourseEcran.Enabled = False
                MajLumieres
            End If
        Case Else
            tmrCourseBloc.Enabled = False
    End Select
    PlacerBloc
End Sub

' Corps, liseré et ecran tournent autour du pivot ; pales et anneau sont deplaces autour de lui
Sub PlacerBloc()
    Dim a
    a = BlocAngle * 3.14159265 / 180
    Ventirad.RotZ = BlocAngle : Ventirad.TransZ = BlocHaut
    VentiradLum.RotZ = BlocAngle : VentiradLum.TransZ = BlocHaut
    EcranCourse.RotZ = BlocAngle : EcranCourse.TransZ = BlocHaut
    VentiradPales.X = PivotX - FanDY * Sin(a) : VentiradPales.Y = PivotY + FanDY * Cos(a)
    VentiradPales.Z = FanZ + BlocHaut : VentiradPales.RotZ = BlocAngle
    VentiradAnneau.X = VentiradPales.X : VentiradAnneau.Y = VentiradPales.Y
    VentiradAnneau.Z = VentiradPales.Z : VentiradAnneau.RotZ = BlocAngle
End Sub

' Ecran du NEXACORE : animation (70 ms) qui avance avec les esquives, puis image de fin pendant le retour
Sub tmrCourseEcran_Timer()
    Dim e
    CourseImage = (CourseImage + 1) Mod 12
    If CourseFin = 1 Then
        EcranCourse.Image = "course_gagne"
    ElseIf CourseFin >= 2 Then
        EcranCourse.Image = "course_perdu"
    Else
        e = MJEsquives \ 3
        If e > 4 Then e = 4
        EcranCourse.Image = "course_" & e & "_" & CourseImage
    End If
End Sub

'==============================================================================
' v0.97 : NEON RUN, MINI-JEU VIDEO SUR LE DMD (demande de Daniel du 06/12/2026)
'   Les 4 barrettes H-A-C-K tombees : la bille reste bloquee la ou elle a frappe, le NEXACORE se
'   retourne et le DMD lance NEON RUN : une moto neon roule tout droit dans un monde numerique, vue de
'   derriere. Flip gauche / droit = une voie a gauche / a droite (3 voies). v0.98 : 7 secteurs, 47 obstacles :
'     1 PARE-FEU (murs seuls et paires decalees)     2 BARRETTES RAM (paires et portes : 2 voies bloquees)
'     3 VIRUS GLITCH (inchange : 2 virus qui sautent sur la voie de la moto)
'     4 TEMPETE DE DONNEES (paquets rapides, souvent par paires)   5 OVERCLOCK (6 portes de plus en plus vite)
'     6 ESSAIM DE DRONES (la breche change de voie en route)      7 NOYAU NEXACORE (portes et paire finale)
'   Chaque obstacle esquive double le gain (1 000 x2 x2 ... jusqu'a x8192), puis +100 000 par obstacle ; un
'   crash termine le jeu (le gain est garde), la victoire rapporte en plus 2 000 000. Pendant le jeu le plateau s'assombrit : seules les rampes
'   neon et les fleches animees restent allumees. A la fin la bille repart et le NEXACORE revient en place.
'   Images : generateurs/minijeu_dmd.py (textures/dmd_*.png, lues par FlexDMD dans la table : "VPX.nom").
'==============================================================================
Const MJ_VOIE = 36, MJ_HORIZON = 21, MJ_FOCALE = 53   ' memes calculs que minijeu_dmd.py (v1.04 : 128 x 75)
Const MJ_Z_DEPART = 10                  ' distance d'apparition des obstacles (1 = la moto)
Const MJ_Z_SAUT = 3.8                   ' v0.97 plus dur : le virus saute plus tard (4,6 avant)
Const MJ_REPIT = 3                      ' v0.97 plus dur : pause apres une esquive (8 tops avant)
Const MJ_GAIN_BASE = 1000, MJ_GAIN_VICTOIRE = 2000000      ' v0.98 : 2 000 000 (7 secteurs)
Const MJ_X_MAX = 13, MJ_GAIN_APRES = 100000         ' v0.98 : x2 par obstacle jusqu'a x8192, puis +100 000
Const MJ_ECART = 2.6                    ' v0.98 : distance entre les 2 obstacles d'une paire decalee
Const MJ_Z_ESSAIM = 6                   ' v0.98 : distance ou l'essaim de drones deplace la breche
Const MJ_SON_AMBIANCE = "snd_nr_musique"    ' v1.10 : musique du mini-jeu (boucle de 32 s), apres le compte a rebours
Dim MJPret, MJEtat, MJPas, MJTop, MJSecteur, MJVague, MJEsquives, MJVoie, MJMotoX, MJPhaseF
Dim MJAttente, MJFlash, MJGagne, MJGain, MJNoir, MJCompte
Dim MJObsZ(1), MJObsV(1), MJObsX(1), MJSaut(1), MJObsT, MJTotal, MJLibre, MJDOFSect
MJDOFSect = -1
Dim MJGroupe, MJFonds(6, 7), MJBannieres(6), MJTitre, MJMotos(2), MJObs(1, 4, 11), MJBooms(3)
Dim MJLbl1, MJLbl2, MJLblX, MJLblN, MJFntGros, MJFntMoyen, MJFntPetit, MJFntOr, MJFntTitre
Dim MJVu(15), MJNbVu
Dim MJW, MJH, MJEch, MJNomsSect, MJMotifs, MJVit, MJAccel, MJTypeObs, MJNbSect
MJPret = False : MJEtat = 0 : MJNbVu = 0 : MJSecteur = 0 : MJEsquives = 0
MJW = Array(45, 42, 26, 36, 30) : MJH = Array(22, 20, 26, 22, 21)  ' taille des obstacles a la distance 1 (v1.04 : x 1,5)
MJEch = Array(0.10, 0.13, 0.17, 0.21, 0.26, 0.32, 0.40, 0.50, 0.62, 0.76, 0.88, 1.00)
' v0.98 (Daniel : plus rapide, plus de secteurs ; le virus reste tel quel)
MJNomsSect = Array("PARE-FEU", "BARRETTES RAM", "VIRUS GLITCH", "TEMPETE DE DONNEES", "OVERCLOCK", _
    "ESSAIM DE DRONES", "NOYAU NEXACORE")
MJNbSect = 7
' vagues de chaque secteur : 1 obstacle seul (souvent sur la voie de la moto), 2 paire decalee (2 obstacles
' l'un derriere l'autre sur 2 voies), 3 porte (2 voies bloquees), 4 virus qui saute, 5 essaim (porte dont la
' breche change de voie en route)
MJMotifs = Array(Array(1, 1, 2, 1, 2, 2), Array(1, 3, 2, 3, 3, 2), Array(4, 4), Array(1, 2, 1, 2, 2, 1, 2, 2), _
    Array(3, 3, 3, 3, 3, 3), Array(5, 5, 5, 5), Array(3, 2, 3, 3))
MJVit = Array(0.26, 0.30, 0.28, 0.34, 0.32, 0.30, 0.36)    ' avance par top de 30 ms (v0.97 : 0,20 / 0,24 / 0,28 / 0,32)
MJAccel = Array(0, 0, 0, 0, 0.025, 0, 0)    ' OVERCLOCK : de plus en plus vite a chaque vague (0,32 -> 0,445)
MJTypeObs = Array(0, 1, 2, 4, 1, 3, 3)      ' image : 0 pare-feu, 1 RAM, 2 virus, 3 drone, 4 paquet de donnees
' nombre d'obstacles a esquiver (une paire en compte 2)
Function MJCompterTotal()
    Dim s, v, n
    n = 0
    For s = 0 To MJNbSect - 1
        For v = 0 To UBound(MJMotifs(s))
            If MJMotifs(s)(v) = 2 Then n = n + 2 Else n = n + 1
        Next
    Next
    MJCompterTotal = n
End Function
MJTotal = MJCompterTotal()

' Assombrissement pendant le mini-jeu : un voile noir (VoilePlateau) se pose sur le plateau, sous les fleches
' animees et les lumieres des fleches ; les jouets de MJ_SOMBRES sont teintes en sombre (Color) et perdent leur
' lueur propre (BlendDisableLighting). construire_table.py rend ces jouets dynamiques. Restent allumes : rampes
' neon (SolRampe*, RampesPlexi, bords et boitiers neon), fleches animees, ecran du NEXACORE.
' (L'eclairage global de la table ne se change pas en jeu : le plateau est pre-rendu au lancement.)
Dim MJ_SOMBRES, MJSauveDL()
MJ_SOMBRES = Array(BarrageVisuel, BorneEcran, BorneLum, BornePorteLum, CapBumperB, CapBumperG, CapBumperR, _
    ConsoleD, ConsoleG, DecorParoiLanceurExt, DecorParoisLanceur, DecorPlastiques, DecorPlexi, DecorPlexiChant, _
    DecorPlexiOrbites, DecorPlexiOrbitesChant, FlipperCoeurD, FlipperCoeurG, FlipperPrimD, FlipperPrimG, _
    FlipperRefletD, FlipperRefletG, LogoArcade, PhoneEcran, PhoneTrappeLum, PoteauNeonD, PoteauNeonG, _
    RamALum, RamCLum, RamHLum, RamKLum, RefletBumperB, RefletBumperG, RefletBumperR, RefletPlexi, _
    TablierContourNeon, TunnelBFLum, TunnelUSBLum, VentiradAnneau, VentiradLum, _
    Tablier3D, TablierLevre, TablierContour, BornePorte, CoupelleCPU, CoupellePocheD, CoupellePocheG, _
    DecorBoitiers, DecorCadresSlings, DecorPoteaux, LogoSupport, PhoneCorps, PhonePied, PhoneTrappe, _
    PoteauConsoleD, PoteauConsoleG, RamA, RamC, RamH, RamK, TunnelBFStruct, TunnelUSBStruct, _
    KickPiston, KickPistonD, Ventirad, VentiradPales, Manette, ManetteG)

' Bille bloquee pendant le mini-jeu
Dim BilleGelee, BilleGX, BilleGY, BilleGZ
Set BilleGelee = Nothing
' v0.97 : la bille est aimantee jusqu'au trou du CPU (au lieu de rester figee la ou elle a touche la barrette)
Dim MJAimant, MJAimPas, MJAimX0, MJAimY0, CPUTientMJ
MJAimant = 0 : MJAimPas = 0 : CPUTientMJ = False
Const MJ_AIM_PAS = 35                   ' 35 x 10 ms : glissement vers le trou

'--- Creation des acteurs FlexDMD (appele par InitDMD) ---
Sub InitMiniJeu()
    Dim s, p, k, t, i
    On Error Resume Next
    FlexDMD.TableFile = Table1.Filename & ".vpx"       ' images lues dans la table (prefixe "VPX.")
    Set MJFntGros  = FlexDMD.NewFont("FlexDMD.Resources.udmd-f7by13.fnt", RGB(0, 240, 255), RGB(0, 0, 0), 1)
    Set MJFntPetit = FlexDMD.NewFont("FlexDMD.Resources.udmd-f5by7.fnt", RGB(255, 255, 255), RGB(0, 0, 0), 0)
    Set MJFntOr    = FlexDMD.NewFont("FlexDMD.Resources.udmd-f5by7.fnt", RGB(255, 170, 30), RGB(0, 0, 0), 0)
    Set MJFntMoyen = FlexDMD.NewFont("FlexDMD.Resources.udmd-f6by12.fnt", RGB(0, 240, 255), RGB(0, 0, 0), 1)
    Set MJFntTitre = FlexDMD.NewFont("FlexDMD.Resources.udmd-f12by24.fnt", RGB(0, 240, 255), RGB(0, 0, 0), 1)   ' v1.04
    Set MJGroupe = FlexDMD.NewGroup("MiniJeu")
    MJGroupe.SetBounds 0, 0, 128, DMD_H
    For s = 0 To 6
        For p = 0 To 7 : Set MJFonds(s, p) = MJImage("dmd_fond_" & s & "_" & p) : Next
    Next
    For s = 0 To 6 : Set MJBannieres(s) = MJImage("dmd_banniere_" & s) : Next
    Set MJTitre = MJImage("dmd_titre")
    For k = 0 To 1
        For t = 0 To 4
            For i = 0 To 11 : Set MJObs(k, t, i) = MJImage("dmd_obs_" & t & "_" & i) : Next
        Next
    Next
    For k = 0 To 2 : Set MJMotos(k) = MJImage("dmd_moto_" & k) : Next
    For k = 0 To 3 : Set MJBooms(k) = MJImage("dmd_boum_" & k) : Next
    Set MJLbl1 = FlexDMD.NewLabel("MJ1", MJFntGros, " ")
    Set MJLbl2 = FlexDMD.NewLabel("MJ2", MJFntPetit, " ")
    Set MJLblX = FlexDMD.NewLabel("MJX", MJFntOr, " ")
    Set MJLblN = FlexDMD.NewLabel("MJN", MJFntPetit, " ")
    For Each k In Array(MJLbl1, MJLbl2, MJLblX, MJLblN)
        k.Visible = False
        MJGroupe.AddActor k
    Next
    MJGroupe.Visible = False
    FlexDMD.LockRenderThread
    FlexDMD.Stage.AddActor MJGroupe
    FlexDMD.UnlockRenderThread
    If Err.Number <> 0 Then
        Err.Clear
        MJPret = False
        Exit Sub
    End If
    MJPret = True
End Sub

Function MJImage(nom)
    Set MJImage = FlexDMD.NewImage(nom, "VPX." & nom)
    MJImage.Visible = False
    MJGroupe.AddActor MJImage
End Function

'--- Debut et fin ---
Sub LancerMiniJeu()
    Dim k
    AnimCouper                              ' v1.01
    GelerBille
    DOF DOF_NeonRun, 1
    MJEtat = 1 : MJPas = 0 : MJTop = 0 : MJSecteur = 0 : MJVague = 0 : MJEsquives = 0
    MJVoie = 0 : MJMotoX = 0 : MJPhaseF = 0 : MJAttente = 0 : MJFlash = 0 : MJGagne = False
    MJGain = 0 : MJNoir = 0 : MJCompte = False
    For k = 0 To 1 : MJObsZ(k) = 0 : MJSaut(k) = 0 : Next
    AssombrirDebut
    MJAfficher
    tmrMiniJeu.Enabled = False
    tmrMiniJeu.Enabled = True
End Sub

' abandon : fin de balle, tilt ou multiball (filet de securite : la bille est bloquee, cela ne doit pas arriver)
Sub FinMiniJeu(abandon)
    If MJEtat = 0 Then Exit Sub
    MJEtat = 0
    DOF DOF_NeonRun, 0
    MJLedSecteur -1
    tmrMiniJeu.Enabled = False
    MJMusique False
    If MJPret Then
        FlexDMD.LockRenderThread
        MJGroupe.Visible = False
        FlexDMD.UnlockRenderThread
    End If
    AssombrirFin
    LibererBille
    If abandon Then
        CourseFin = 3
    ElseIf MJGagne Then
        CourseFin = 1
    Else
        CourseFin = 2
    End If
    If BlocEtat >= 1 And BlocEtat <= 3 Then RetournerBloc       ' le NEXACORE revient en place
    MsgActif = False
    If GameOn Then DMDScore
    MajLumieres
End Sub

'--- Bille bloquee : position tenue et vitesse nulle a chaque top ---
Sub GelerBille()
    Dim b, d, dmin
    Set BilleGelee = Nothing
    On Error Resume Next
    Set BilleGelee = ActiveBall
    d = BilleGelee.X                        ' hors collision, ActiveBall n'est pas une vraie bille
    If Err.Number <> 0 Then Set BilleGelee = Nothing
    Err.Clear
    On Error Goto 0
    If BilleGelee Is Nothing Then           ' appel hors collision (filet de securite des barrettes)
        dmin = 1E9
        For Each b In GetBalls
            d = (b.X - DropC.X) ^ 2 + (b.Y - DropC.Y) ^ 2
            If d < dmin Then dmin = d : Set BilleGelee = b
        Next
    End If
    If BilleGelee Is Nothing Then Exit Sub
    BilleGX = BilleGelee.X : BilleGY = BilleGelee.Y : BilleGZ = 25
    MJAimX0 = BilleGX : MJAimY0 = BilleGY : MJAimPas = 0 : MJAimant = 1 : CPUTientMJ = False
    TenirBille
    tmrBilleGelee.Enabled = True
End Sub

' Glissement aimante jusqu'au centre du trou du CPU, puis la bille y est tenue (et non capturee par le
' kicker, pour ne pas compter de verrou) jusqu'a la fin du mini-jeu.
Sub AimanterBille()
    Dim f
    MJAimPas = MJAimPas + 1
    f = Lisse(MJAimPas / MJ_AIM_PAS)
    BilleGX = MJAimX0 + (KickerCPU.X - MJAimX0) * f
    BilleGY = MJAimY0 + (KickerCPU.Y - MJAimY0) * f
    TenirBille
    If MJAimPas >= MJ_AIM_PAS Then MJAimant = 0         ' au centre du trou : simplement tenue
End Sub

Sub TenirBille()
    BilleGelee.X = BilleGX : BilleGelee.Y = BilleGY : BilleGelee.Z = BilleGZ
    BilleGelee.VelX = 0 : BilleGelee.VelY = 0 : BilleGelee.VelZ = 0
End Sub

Sub tmrBilleGelee_Timer()
    If BilleGelee Is Nothing Then
        tmrBilleGelee.Enabled = False
    ElseIf MJAimant > 0 Then
        AimanterBille
    Else
        TenirBille
    End If
End Sub

Sub LibererBille()
    tmrBilleGelee.Enabled = False
    MJAimant = 0
    If CPUTientMJ Then                      ' v0.97 : la bille ressort du trou comme d'habitude
        CPUTientMJ = False
        Set BilleGelee = Nothing
        tmrCPU_Timer
        Exit Sub
    End If
    If BilleGelee Is Nothing Then Exit Sub
    TenirBille
    If (BilleGX - KickerCPU.X) ^ 2 + (BilleGY - KickerCPU.Y) ^ 2 < 100 Then
        ' v0.97 : tenue dans le trou du CPU : elle en ressort comme a l'ejection habituelle (barrettes baissees)
        SoundSaucerKick 1, KickerCPU
        DropH.IsDropped = True : DropA.IsDropped = True : DropC.IsDropped = True : DropK.IsDropped = True
        BilleGelee.VelX = (Rnd - 0.5) * 3 : BilleGelee.VelY = 9
        tmrRaiseHack.Enabled = True
    Else
        BilleGelee.VelY = 4                 ' la bille repart vers le bas du plateau
    End If
    Set BilleGelee = Nothing
End Sub

'--- Assombrissement du plateau ---
Sub AssombrirDebut()
    Dim i
    ReDim MJSauveDL(UBound(MJ_SOMBRES))
    For i = 0 To UBound(MJ_SOMBRES) : MJSauveDL(i) = MJ_SOMBRES(i).BlendDisableLighting : Next
    LumieresMiniJeu
End Sub

' f : 0 = eclairage normal, 1 = plateau sombre
Sub AppliquerNoir(f)
    ' teinte : tous ces jouets sont blancs (#ffffff) dans la table ; VPX rend .Color dans un type que VBScript
    ' ne sait pas calculer (erreur 458), la couleur d'origine n'est donc pas relue
    Dim i, c
    c = Int(255 * (1 - 0.93 * f) + 0.5)        ' rendu HDR : il faut descendre fort pour que ca se voie
    For i = 0 To UBound(MJ_SOMBRES)
        MJ_SOMBRES(i).BlendDisableLighting = MJSauveDL(i) * (1 - 0.9 * f)
        MJ_SOMBRES(i).Color = RGB(c, c, c)
    Next
    VoilePlateau.Opacity = 95 * f           ' flasher noir : 95 % (rendu HDR : 80 % paraissait a peine plus sombre)
    VoilePlateau.Visible = (f > 0)
End Sub

Sub AssombrirFin()
    AppliquerNoir 0
    AllumerGI 1
End Sub

' Lumieres pendant le mini-jeu : tout est eteint sauf les fleches, qui clignotent
Sub LumieresMiniJeu()
    Dim l
    For Each l In LumieresJeu : l.State = 0 : Next
    AllumerGI 0
    For Each l In Array(lBumpR, lBumpG, lBumpB, lLaneSelR, lLaneSelG, lLaneSelB) : l.State = 0 : Next
    If IsArray(CarteL) Then
        For Each l In CarteL : l.State = 0 : Next
    End If
    For Each l In Array(lLaneR, lLaneG, lLaneB, lUpload, lDownload, lOrbiteG, lOrbiteD) : l.State = 2 : Next
End Sub

'--- Commandes : flip gauche / droit ---
Sub MiniJeuTouche(sens)
    Select Case MJEtat
        Case 1, 2                           ' un flip passe l'introduction
            MJEtat = 3 : MJPas = 0
        Case 4, 5
            If sens < 0 Then SonInterface "snd_nr_flip_g" Else SonInterface "snd_nr_flip_d"     ' v1.10
            MJVoie = MJVoie + sens
            If MJVoie < -1 Then
                MJVoie = -1
            ElseIf MJVoie > 1 Then
                MJVoie = 1
            ElseIf sens < 0 Then
                DOF DOF_MJVoieG, 2
            Else
                DOF DOF_MJVoieD, 2
            End If
    End Select
End Sub

' v0.98 : rubans LED : un evenement allume par secteur (s = -1 : tout eteint)
Sub MJLedSecteur(s)
    If s = MJDOFSect Then Exit Sub
    If MJDOFSect >= 0 Then DOF DOF_MJSecteur + MJDOFSect, 0
    MJDOFSect = s
    If s >= 0 Then DOF DOF_MJSecteur + s, 1
End Sub

'--- Deroulement (30 ms) ---
' MJEtat : 1 titre, 2 regles, 3 annonce du secteur, 4 compte a rebours, 5 course, 6 crash, 7 victoire, 8 resultat
Sub tmrMiniJeu_Timer()
    If MJEtat = 0 Then
        tmrMiniJeu.Enabled = False
        Exit Sub
    End If
    MJPas = MJPas + 1 : MJTop = MJTop + 1
    If MJNoir < 1 Then                      ' le plateau s'assombrit en 0,4 s
        MJNoir = MJNoir + 0.08
        If MJNoir > 1 Then MJNoir = 1
        AppliquerNoir MJNoir
    End If
    If MJTop Mod 50 = 0 Then                ' chevrons des inlanes : vagues continues
        LancerVagueInlane 1 : LancerVagueInlane 2
    End If
    ' la moto glisse vers sa voie (9 pixels par top)
    If MJMotoX < MJVoie * MJ_VOIE Then
        MJMotoX = MJMotoX + 9
        If MJMotoX > MJVoie * MJ_VOIE Then MJMotoX = MJVoie * MJ_VOIE
    ElseIf MJMotoX > MJVoie * MJ_VOIE Then
        MJMotoX = MJMotoX - 9
        If MJMotoX < MJVoie * MJ_VOIE Then MJMotoX = MJVoie * MJ_VOIE
    End If
    Select Case MJEtat
        Case 1
            If MJPas >= 60 Then MJEtat = 2 : MJPas = 0
        Case 2
            If MJPas >= 110 Then MJEtat = 3 : MJPas = 0
        Case 3
            If MJPas = 1 Then SonInterface "snd_hack" : MJLedSecteur MJSecteur
            If MJPas >= 45 Then
                MJPas = 0 : MJAttente = 10 : MJVague = 0
                If MJSecteur = 0 Then MJEtat = 4 Else MJEtat = 5
            End If
        Case 4
            If MJPas Mod 20 = 1 Then SonInterface "snd_bip"
            If MJPas >= 60 Then MJEtat = 5 : MJPas = 0 : MJMusique True      ' v1.10 : musique apres le decompte
        Case 5
            MJAvancer
        Case 6
            If MJPas >= 40 Then MJResultat
        Case 7
            MJPhaseF = MJPhaseF + 1.5
            If MJPas >= 55 Then MJResultat
        Case 8
            If MJPas >= 90 Then FinMiniJeu False
    End Select
    If MJFlash > 0 Then MJFlash = MJFlash - 1
    If MJEtat > 0 Then MJAfficher
End Sub

Sub MJAvancer()
    Dim k, z0, vit, actif
    vit = MJVit(MJSecteur) + MJAccel(MJSecteur) * (MJVague - 1)
    MJPhaseF = MJPhaseF + vit / 0.15        ' la grille defile a la vitesse des obstacles
    actif = False
    For k = 0 To 1
        If MJObsZ(k) > 0 Then
            z0 = MJObsZ(k)
            MJObsZ(k) = z0 - vit
            If MJSaut(k) = 1 And z0 > MJ_Z_SAUT And MJObsZ(k) <= MJ_Z_SAUT Then MJSauter k
            If MJSaut(k) = 2 And z0 > MJ_Z_ESSAIM And MJObsZ(k) <= MJ_Z_ESSAIM Then MJEssaim
            If MJObsX(k) < MJObsV(k) Then
                MJObsX(k) = MJObsX(k) + 0.25
                If MJObsX(k) > MJObsV(k) Then MJObsX(k) = MJObsV(k)
            ElseIf MJObsX(k) > MJObsV(k) Then
                MJObsX(k) = MJObsX(k) - 0.25
                If MJObsX(k) < MJObsV(k) Then MJObsX(k) = MJObsV(k)
            End If
            If z0 > 1 And MJObsZ(k) <= 1 Then       ' l'obstacle arrive a la hauteur de la moto
                If MJObsV(k) = MJVoie Then
                    MJCrash
                    Exit Sub
                End If
                MJCompte = True
            End If
            If MJObsZ(k) < 0.55 Then MJObsZ(k) = 0 Else actif = True
        End If
    Next
    If MJCompte Then MJCompte = False : MJEsquive
    If actif Then Exit Sub
    If MJAttente > 0 Then
        MJAttente = MJAttente - 1
    ElseIf MJVague <= UBound(MJMotifs(MJSecteur)) Then
        MJNouvelleVague
    ElseIf MJSecteur < MJNbSect - 1 Then
        MJSecteur = MJSecteur + 1 : MJEtat = 3 : MJPas = 0
    Else
        MJGagne = True : MJEtat = 7 : MJPas = 0
        MJLedSecteur -1
        DOF DOF_NeonRunGagne, 2
        MJMusique False
        SonInterface "snd_jackpot"
    End If
End Sub

Sub MJNouvelleVague()
    Dim k
    Dim v
    MJVague = MJVague + 1
    MJObsT = MJTypeObs(MJSecteur)
    For k = 0 To 1 : MJObsZ(k) = 0 : MJSaut(k) = 0 : Next
    Select Case MJMotifs(MJSecteur)(MJVague - 1)
        Case 1
            MJPoser 0, MJVoieCible()
        Case 2                              ' paire decalee : le 2e arrive juste apres, sur une autre voie
            v = MJVoieCible()
            MJPoser 0, v
            MJPoser 1, MJAutreVoie(v)
            MJObsZ(1) = MJ_Z_DEPART + MJ_ECART
        Case 4                              ' le virus part d'une autre voie et saute sur celle de la moto
            MJPoser 0, MJAutreVoie(MJVoie)
            MJSaut(0) = 1
        Case 5                              ' essaim : porte dont la breche se deplace a mi-chemin
            MJPorte
            MJSaut(0) = 2
        Case Else
            MJPorte
    End Select
End Sub

' v0.98 : l'essaim de drones se reforme : la breche passe sur une autre voie que celle de la moto
Sub MJEssaim()
    Dim libre, v, k
    libre = MJAutreVoie(MJVoie) : k = 0
    For v = -1 To 1
        If v <> libre Then
            MJObsV(k) = v
            k = k + 1
        End If
    Next
    MJLibre = libre
    SonInterface "snd_bip"
End Sub

Sub MJPoser(k, v)
    MJObsZ(k) = MJ_Z_DEPART : MJObsV(k) = v : MJObsX(k) = v
End Sub

' deux voies bloquees : la breche n'est jamais devant la moto
Sub MJPorte()
    Dim libre, v, k
    libre = MJAutreVoie(MJVoie) : k = 0 : MJLibre = libre
    For v = -1 To 1
        If v <> libre Then
            MJPoser k, v
            k = k + 1
        End If
    Next
End Sub

Function MJAutreVoie(v)
    Dim r
    r = v
    Do While r = v : r = Int(Rnd * 3) - 1 : Loop
    MJAutreVoie = r
End Function

' souvent la voie de la moto, pour obliger a bouger
Function MJVoieCible()
    If Rnd < 0.8 Then MJVoieCible = MJVoie Else MJVoieCible = Int(Rnd * 3) - 1   ' v0.97 : 0,6 avant
End Function

Sub MJSauter(k)
    If MJObsV(k) <> MJVoie Then
        MJObsV(k) = MJVoie
    Else
        MJObsV(k) = MJAutreVoie(MJVoie)
    End If
    SonInterface "snd_bip"
End Sub

Sub MJEsquive()
    MJEsquives = MJEsquives + 1
    MJFlash = 14
    MJAttente = MJ_REPIT
    DOF DOF_MJEsquive, 2
    SonInterface "snd_nr_esquive"           ' v1.10
End Sub

Sub MJCrash()
    MJEtat = 6 : MJPas = 0
    MJLedSecteur -1
    DOF DOF_NeonRunCrash, 2
    MJMusique False
    SonInterface "snd_nr_crash"             ' v1.10
End Sub

' v1.10 : musique du video mode (composition originale synthwave, generateurs/sons_neonrun.py)
Dim MJMusiqueOn : MJMusiqueOn = False
Sub MJMusique(jouer)
    If jouer = MJMusiqueOn Or MJ_SON_AMBIANCE = "" Then Exit Sub
    MJMusiqueOn = jouer
    If jouer Then
        PlaySound MJ_SON_AMBIANCE, -1, OptVolume * 0.6
    Else
        StopSound MJ_SON_AMBIANCE
    End If
End Sub

Sub MJResultat()
    MJEtat = 8 : MJPas = 0
    MJGain = MJCalculGain(MJEsquives)
    If MJGagne Then MJGain = MJGain + MJ_GAIN_VICTOIRE
    AjoutScore MJGain, 0
    MJGain = MJGain * FacteurScore
    SonInterface "snd_nr_fin"               ' v1.10 : fin du video mode (victoire ou crash)
End Sub

' v0.98 : x2 par obstacle esquive jusqu'a x8192, ensuite +100 000 par obstacle
Function MJCalculGain(n)
    If n <= MJ_X_MAX Then
        MJCalculGain = MJ_GAIN_BASE * 2 ^ n
    Else
        MJCalculGain = MJ_GAIN_BASE * 2 ^ MJ_X_MAX + (n - MJ_X_MAX) * MJ_GAIN_APRES
    End If
End Function

Function MJTexteX()
    If MJEsquives <= MJ_X_MAX Then MJTexteX = "X" & (2 ^ MJEsquives) Else MJTexteX = "X" & (2 ^ MJ_X_MAX)
End Function

'--- Affichage (scene recomposee a chaque top) ---
Sub MJMontrer(a, x, y, w, h)
    a.SetBounds x, y, w, h
    a.Visible = True
    Set MJVu(MJNbVu) = a
    MJNbVu = MJNbVu + 1
End Sub

' polices avec contour : 2 pixels de plus par caractere
Sub MJTexte(l1, l2)
    MJTexte1 l1, 24
    TexteAjuste MJLbl2, l2, Array(MJFntMoyen, MJFntPetit, FntMini), Array(9, 6, 5)
    MJLbl2.SetAlignedPosition 64, 57, 4 : MJLbl2.Visible = True
End Sub

Sub MJTexte1(l1, y)
    TexteAjuste MJLbl1, l1, Array(MJFntTitre, MJFntGros, MJFntMoyen, MJFntPetit), Array(15, 10, 9, 6)
    MJLbl1.SetAlignedPosition 64, y, 4 : MJLbl1.Visible = True
End Sub

Function MJIndice(e)
    Dim i, m
    m = 0
    For i = 1 To 11
        If Abs(MJEch(i) - e) < Abs(MJEch(m) - e) Then m = i
    Next
    MJIndice = m
End Function

Sub MJMontrerObs(k)
    Dim z, i, t, w, h
    z = MJObsZ(k)
    If z < 0.55 Then Exit Sub
    t = MJObsT : i = MJIndice(1 / z)
    If i < 0 Then i = 0
    w = Round(MJW(t) * MJEch(i)) : If w < 1 Then w = 1
    h = Round(MJH(t) * MJEch(i)) : If h < 1 Then h = 1
    MJMontrer MJObs(k, t, i), Round(64 + MJObsX(k) * MJ_VOIE / z - w / 2), Round(MJ_HORIZON + MJ_FOCALE / z - h), w, h
End Sub

Sub MJAfficher()
    Dim i, s, k, mx, cible
    If Not MJPret Then Exit Sub
    FlexDMD.LockRenderThread
    For i = 0 To MJNbVu - 1 : MJVu(i).Visible = False : Next
    MJNbVu = 0
    MJLbl1.Visible = False : MJLbl2.Visible = False : MJLblX.Visible = False : MJLblN.Visible = False
    MJGroupe.Visible = True
    s = MJSecteur
    Select Case MJEtat
        Case 1                              ' titre : NEON RUN clignote puis reste allume
            MJMontrer MJTitre, 0, 0, 128, DMD_H
            If MJPas > 30 Or (MJPas \ 5) Mod 2 = 0 Then MJTexte1 "NEON RUN", 22
        Case 2                              ' regles
            MJMontrer MJBannieres(0), 0, 0, 128, DMD_H
            If MJPas < 55 Then MJTexte "ESQUIVE !", "FLIPS = CHANGE VOIE" Else MJTexte "X2", "PAR OBSTACLE EVITE"
        Case 7                              ' victoire : la moto file vers le NEXACORE, puis le texte sur fond sombre
            If MJPas > 15 Then
                MJMontrer MJBannieres(s), 0, 0, 128, DMD_H
                MJTexte "NEXACORE", "SYSTEME PIRATE !"
            Else
                MJMontrer MJFonds(s, Int(MJPhaseF) Mod 8), 0, 0, 128, DMD_H
                MJMontrer MJMotos(1), Round(64 + MJMotoX - 26), 47, 52, 28
            End If
        Case 3                              ' annonce du secteur
            MJMontrer MJBannieres(s), 0, 0, 128, DMD_H
            MJTexte "SECTEUR " & (s + 1), MJNomsSect(s)
        Case 8                              ' resultat
            MJMontrer MJBannieres(s), 0, 0, 128, DMD_H
            If MJGagne Then MJTexte "VICTOIRE", "GAIN " & FormatScore(MJGain) Else MJTexte "CRASH !", "GAIN " & FormatScore(MJGain)
        Case Else                           ' 4 compte a rebours, 5 course, 6 crash
            MJMontrer MJFonds(s, Int(MJPhaseF) Mod 8), 0, 0, 128, DMD_H
            For k = 0 To 1
                If MJObsZ(k) > 0 Then MJMontrerObs k
            Next
            mx = Round(64 + MJMotoX - 26)       ' v1.04 : moto x 2 (52 x 28)
            If MJEtat <> 6 Or MJPas < 6 Then
                cible = MJVoie * MJ_VOIE
                k = 1
                If MJMotoX < cible Then k = 2       ' penchee a droite
                If MJMotoX > cible Then k = 0       ' penchee a gauche
                MJMontrer MJMotos(k), mx, 47, 52, 28
            End If
            If MJEtat = 6 And MJPas < 16 Then MJMontrer MJBooms(MJPas \ 4), mx - 14, 27, 80, 48
            If MJEtat = 4 Then MJTexte1 CStr(3 - (MJPas - 1) \ 20), 34
            ' v0.99 (Daniel : le gain au milieu de l'ecran genait) : compteurs dans les coins du haut ; apres une
            ' esquive, le multiplicateur clignote dans son coin (ou affiche +100K au-dela de x8192)
            If MJEtat = 5 And MJFlash > 0 And MJEsquives > MJ_X_MAX Then MJLblX.Text = "+100K" Else MJLblX.Text = MJTexteX()
            MJLblX.SetAlignedPosition 1, 0, 0
            MJLblX.Visible = Not (MJEtat = 5 And MJFlash > 0 And (MJFlash \ 3) Mod 2 = 1)
            MJLblN.Text = MJEsquives & "/" & MJTotal : MJLblN.SetAlignedPosition 127, 0, 2 : MJLblN.Visible = True
            If MJEtat = 6 And MJPas >= 16 Then MJTexte1 "CRASH", 24
    End Select
    FlexDMD.UnlockRenderThread
End Sub

' Fin de balle ou tilt : le mode s'arrete sans message
Sub ArreterMode()
    ' v1.18f (Daniel) : bille perdue (ou tilt) pendant le boss VIRUS de RETRO GLITCH : le mode n'est pas joue,
    ' le prochain tir de la cartouche le relance (les 3 combos, eux, sont remis a zero a la balle suivante)
    If ModeActif = 6 And Not MANETTES_ACTIVES And GameOn Then
        ModeSuivant(CurPlayer) = 6
        If ModesJoues(CurPlayer) > 0 Then ModesJoues(CurPlayer) = ModesJoues(CurPlayer) - 1
    End If
    VirusRentrer                            ' v1.18 : fin de balle ou tilt : le virus redescend
    ArreterCourse                           ' v0.80 : fin de balle ou tilt : le bloc revient
    If ModeActif = 7 Then VitesseVentilo = 6
    If ModeActif = 8 Then DOF DOF_Override, 0
    ModeActif = 0
    ModeCibles = ""
    FacteurScore = 1
    tmrMode.Enabled = False
End Sub

' Lumieres : les tirs attendus par le mode clignotent vite
Sub LumieresMode()
    If ModeActif = 0 Then Exit Sub
    If TirAttendu("ORBITE_G") Then lOrbiteG.State = 2
    If TirAttendu("ORBITE_D") Then lOrbiteD.State = 2
    If TirAttendu("UPLOAD") Then lUpload.State = 2
    If TirAttendu("DOWNLOAD") Then lDownload.State = 2
    If TirAttendu("PHONE") Then lDownload.State = 2
    If TirAttendu("GLITCH") And MANETTES_ACTIVES Then lGlitch.State = 2
    If TirAttendu("CPU") Then lCPU.State = 2
    If ModeActif = 5 Then lUpload.State = 2 : lDownload.State = 2
    lCart.State = 1
End Sub

'==============================================================================
' 9. LUMIERES ET MODE ATTRACT
'==============================================================================
Dim LumiereLane, LumiereCanal, LumiereHack, LumiereMult, LumieresJeu, LumieresGI
LumiereLane  = Array(Nothing, lLaneR, lLaneG, lLaneB)
Dim LumiereSel                      ' v0.82 : fleche blanche intense du couloir choisi pour le tir d'adresse
LumiereSel   = Array(Nothing, lLaneSelR, lLaneSelG, lLaneSelB)
Dim SelCouloir, SelPhase            ' v0.82 : halo additif qui pulse sur le couloir choisi
SelCouloir   = Array(Nothing, SelCouloirR, SelCouloirG, SelCouloirB)
SelPhase = 0
Sub tmrSelCouloir_Timer()
    If VagueAttente Then Exit Sub        ' v0.97 : vague d'attente en cours (sans credit)
    Dim i
    SelPhase = SelPhase + 1
    For i = 1 To 3
        If MJEtat > 0 Then                  ' v0.97 : mini-jeu : les 3 fleches R, G, B pulsent en vague au-dessus du voile
            SelCouloir(i).Opacity = 55 + 45 * Sin(SelPhase * 0.25 - i * 2.1)
        ElseIf GameOn And Not Tilted And SkillActif And i = SkillLane Then
            SelCouloir(i).Opacity = 70 + 30 * Sin(SelPhase * 0.3)
        Else
            SelCouloir(i).Opacity = 0
        End If
    Next
End Sub
LumiereCanal = Array(Nothing, lChanR, lChanG, lChanB)
LumiereHack  = Array(Nothing, lHackH, lHackA, lHackC, lHackK)
LumiereMult  = Array(Nothing, Nothing, lMult2, lMult3, lMult4, lMult5)
LumieresJeu  = Array(lLaneR, lLaneG, lLaneB, lChanR, lChanG, lChanB, _
                     lHackH, lHackA, lHackC, lHackK, lCPU, lMult2, lMult3, lMult4, lMult5, _
                     lCart, lExtraBall, lGlitch, lOrbiteG, lOrbiteD, _
                     lInG, lOutG, lInD, lOutD, lShootAgain, lUpload, lDownload)
LumieresGI   = Array(gi1, gi2, gi3, gi4, gi5, gi6, gi7, gi8)

' v0.69 : fleches du couloir du lanceur : une vague lumineuse monte de fleche en fleche (du bas vers le haut)
' puis repart en boucle. Seule la forme de chaque fleche s'allume (primitives additives FlecheL1..12) ;
' la fleche de tete est pleine, les precedentes s'eteignent en fondu (trainee).
Dim FlechesLanceur, VagueLanceur, NiveauFleche(11)
Dim FlechesKick, PasKick : FlechesKick = Array(KickF1, KickF2, KickF3) : PasKick = 0   ' v0.70 : kickback
Dim FlechesKickD : FlechesKickD = Array(KickFD1, KickFD2, KickFD3)                      ' v0.92 : kickback droit
FlechesLanceur = Array(FlecheL1, FlecheL2, FlecheL3, FlecheL4, FlecheL5, FlecheL6, _
                       FlecheL7, FlecheL8, FlecheL9, FlecheL10, FlecheL11, FlecheL12)
VagueLanceur = -1
Sub tmrVagueLanceur_Timer()
    If VagueAttente Then Exit Sub        ' v0.97 : vague d'attente en cours (sans credit)
    Dim i
    VagueLanceur = (VagueLanceur + 1) Mod (UBound(FlechesLanceur) + 5)   ' 12 fleches + 4 pas de pause
    For i = 0 To UBound(FlechesLanceur)
        If i = VagueLanceur Then NiveauFleche(i) = 1 Else NiveauFleche(i) = NiveauFleche(i) * 0.45
        If NiveauFleche(i) < 0.02 Then NiveauFleche(i) = 0
        FlechesLanceur(i).Opacity = 100 * NiveauFleche(i)
    Next
    ' v0.70 : chevrons du kickback : chenillard montant quand il est arme (un pas tous les 3 tops), eteints sinon
    PasKick = (PasKick + 1) Mod 12
    For i = 0 To 2
        If (KickbackArme Or MJEtat > 0) And GameOn Then         ' v0.97 : animes pendant le mini-jeu
            If PasKick \ 3 = i Then
                FlechesKick(i).Opacity = 100
            ElseIf PasKick \ 3 = 3 Then
                FlechesKick(i).Opacity = 70
            Else
                FlechesKick(i).Opacity = 18
            End If
        Else
            FlechesKick(i).Opacity = 0
        End If
        If (KickbackArmeD Or MJEtat > 0) And GameOn Then  ' v0.92 : chevrons du kickback droit
            If PasKick \ 3 = i Then
                FlechesKickD(i).Opacity = 100
            ElseIf PasKick \ 3 = 3 Then
                FlechesKickD(i).Opacity = 70
            Else
                FlechesKickD(i).Opacity = 18
            End If
        Else
            FlechesKickD(i).Opacity = 0
        End If
    Next
End Sub

' v0.77 : chevrons des inlanes : quand une bille termine sa course au bout d'un rail, les chevrons de
' l'inlane s'allument en vague vers le bas (deux passages), comme les fleches du couloir du lanceur.
' Rail UPLOAD -> inlane droit (InD), rail DOWNLOAD -> inlane gauche (InG).
Dim FlechesInG, FlechesInD, VagueIn(2), NiveauIn(2, 10)
FlechesInG = Array(InG1, InG2, InG3, InG4, InG5, InG6, InG7, InG8, InG9, InG10, InG11)
FlechesInD = Array(InD1, InD2, InD3, InD4, InD5, InD6, InD7, InD8, InD9, InD10, InD11)
VagueIn(1) = -1 : VagueIn(2) = -1
Sub TrigFinUpload_Hit()
    If ActiveBall.VelY > 0 Then LancerVagueInlane 2
End Sub
Sub TrigFinDownload_Hit()
    If ActiveBall.VelY > 0 Then LancerVagueInlane 1
End Sub
' v0.93 : toute bille qui descend l'inlane (derriere le slingshot) anime les chevrons, pas seulement celles
' qui sortent des rails ; une vague deja partie depuis la fin du rail n'est pas relancee (pas de saccade).
Sub VagueInlaneBille(c)
    If ActiveBall.VelY <= 0 Then Exit Sub
    If VagueIn(c) >= 0 And VagueIn(c) < 8 Then Exit Sub
    VagueIn(c) = 3                      ' part du chevron a hauteur de la bille (TrigIn, y 1580)
    tmrVagueInlane.Enabled = True
End Sub
Sub LancerVagueInlane(c)
    VagueIn(c) = 0
    tmrVagueInlane.Enabled = True
End Sub
Sub tmrVagueInlane_Timer()
    If VagueAttente Then Exit Sub        ' v0.97 : vague d'attente en cours (sans credit)
    Dim c, i, fl, pos, actif
    actif = False
    For c = 1 To 2
        If c = 1 Then fl = FlechesInG Else fl = FlechesInD
        pos = -1
        If VagueIn(c) >= 0 Then
            pos = VagueIn(c) Mod 14                      ' 11 chevrons + 3 pas de pause
            VagueIn(c) = VagueIn(c) + 1
            If VagueIn(c) >= 28 Then VagueIn(c) = -1     ' deux passages
            actif = True
        End If
        For i = 0 To 10
            If i = pos Then NiveauIn(c, i) = 1 Else NiveauIn(c, i) = NiveauIn(c, i) * 0.45
            If NiveauIn(c, i) < 0.02 Then NiveauIn(c, i) = 0 Else actif = True
            fl(i).Opacity = 100 * NiveauIn(c, i)
        Next
    Next
    If Not actif Then tmrVagueInlane.Enabled = False
End Sub

' v0.77 : arceaux des tunnels USB (ArcU) et BRUTE FORCE (ArcB) : chaque arceau s'allume au moment ou la
' bille passe dessous, puis s'eteint en fondu (la lumiere suit la bille). Y des arceaux : decor3d.arceaux_tunnels.
Dim ArceauxU, ArceauxB, ArceauxUY, ArceauxBY, NivArcU(7), NivArcB(5)
ArceauxU = Array(ArcU1, ArcU2, ArcU3, ArcU4, ArcU5, ArcU6, ArcU7, ArcU8)
ArceauxB = Array(ArcB1, ArcB2, ArcB3, ArcB4, ArcB5, ArcB6)
ArceauxUY = Array(646, 677, 747, 817, 887, 957, 1027, 1064)
ArceauxBY = Array(756, 787, 857, 927, 997, 1064)
' v1.05b (Daniel) : son des tunnels des que la bille commence a y entrer (par le bas ou par le haut).
' Zones : tunnel USB y 610-1100 (portails 646 et 1064), BRUTE FORCE y 720-1100 (portails 756 et 1064) ;
' le son part quand une bille arrive dans une zone vide (20 ms : la bille avance de quelques unites).
Dim TunnelOcc(2) : TunnelOcc(1) = False : TunnelOcc(2) = False
Sub SonEntreeTunnels()
    Dim b, dedans(2)
    dedans(1) = False : dedans(2) = False
    For Each b In GetBalls
        If b.Y < 1100 Then
            If b.Y > 610 And Abs(b.X - 35) < 40 Then dedans(1) = True
            If b.Y > 720 And Abs(b.X - 860.5) < 40 Then dedans(2) = True
        End If
    Next
    If GameOn And Not Tilted Then
        If (dedans(1) And Not TunnelOcc(1)) Or (dedans(2) And Not TunnelOcc(2)) Then SonDaniel "snd_d_tunnel", 600
    End If
    TunnelOcc(1) = dedans(1) : TunnelOcc(2) = dedans(2)
End Sub

Sub tmrArceaux_Timer()
    SonEntreeTunnels                     ' v1.05b
    If VagueAttente Then Exit Sub        ' v0.97 : vague d'attente en cours (sans credit)
    Dim b, i, n
    For i = 0 To 7 : NivArcU(i) = NivArcU(i) * 0.8 : Next
    For i = 0 To 5 : NivArcB(i) = NivArcB(i) * 0.8 : Next
    For Each b In GetBalls
        If b.Y > 610 And b.Y < 1100 Then
            If Abs(b.X - 35) < 40 Then
                For i = 0 To 7
                    If Abs(b.Y - ArceauxUY(i)) < 28 Then NivArcU(i) = 1
                Next
            ElseIf Abs(b.X - 860.5) < 40 Then
                For i = 0 To 5
                    If Abs(b.Y - ArceauxBY(i)) < 28 Then NivArcB(i) = 1
                Next
            End If
        End If
    Next
    For i = 0 To 7
        If NivArcU(i) < 0.02 Then NivArcU(i) = 0
        n = Int(100 * NivArcU(i))
        If ArceauxU(i).Opacity <> n Then ArceauxU(i).Opacity = n
    Next
    For i = 0 To 5
        If NivArcB(i) < 0.02 Then NivArcB(i) = 0
        n = Int(100 * NivArcB(i))
        If ArceauxB(i).Opacity <> n Then ArceauxB(i).Opacity = n
    Next
End Sub

Sub ToutesLumieres(etat)
    Dim l
    For Each l In LumieresJeu
        l.State = etat
    Next
    MajSelection                    ' v0.82 : fleches de selection eteintes hors tir d'adresse
End Sub

Sub AllumerGI(etat)
    Dim l
    For Each l In LumieresGI
        l.State = etat
    Next
End Sub

' v0.82 : tir d'adresse : seul le couloir choisi par les flippers porte la fleche blanche intense
Sub MajSelection()
    Dim i
    For i = 1 To 3
        If GameOn And Not Tilted And SkillActif And i = SkillLane Then
            LumiereSel(i).State = 1
        Else
            LumiereSel(i).State = 0
        End If
    Next
End Sub

' Met a jour les lumieres selon l'etat du jeu
' v0.96 : les ronds des inlanes (blancs) et des outlanes (orange) clignotent vite quand une bille passe
' dans leur couloir (1 = lInG, 2 = lOutG, 3 = lInD, 4 = lOutD), environ 1,2 s, puis reprennent leur etat
' normal (MajLumieres : allume, ou clignotement lent du kickback arme).
Const ROND_PAS = 24                          ' nombre de pas de tmrRonds (50 ms) : 1,2 s
Dim RondReste(4)
Sub ClignoteRond(i)
    RondReste(i) = ROND_PAS
    tmrRonds.Enabled = True
End Sub
Function EclatRond(i)
    Select Case i
        Case 1 : Set EclatRond = RondInG
        Case 2 : Set EclatRond = RondOutG
        Case 3 : Set EclatRond = RondInD
        Case Else : Set EclatRond = RondOutD
    End Select
End Function
Function LumiereRond(i)
    Select Case i
        Case 1 : Set LumiereRond = lInG
        Case 2 : Set LumiereRond = lOutG
        Case 3 : Set LumiereRond = lInD
        Case Else : Set LumiereRond = lOutD
    End Select
End Function
Sub tmrRonds_Timer()
    If VagueAttente Then Exit Sub        ' v0.97 : vague d'attente en cours (sans credit)
    Dim i, actif, fini
    actif = False : fini = False
    For i = 1 To 4
        If RondReste(i) > 0 Then
            RondReste(i) = RondReste(i) - 1
            If RondReste(i) = 0 Then
                fini = True
                EclatRond(i).Opacity = 0
            Else
                LumiereRond(i).State = RondReste(i) Mod 2     ' allume / eteint a chaque pas
                EclatRond(i).Opacity = 100 * (RondReste(i) Mod 2)
                actif = True
            End If
        End If
    Next
    If fini Then
        If GameOn Then
            MajLumieres
        Else
            lInG.State = 0 : lOutG.State = 0 : lInD.State = 0 : lOutD.State = 0
        End If
    End If
    If Not actif Then tmrRonds.Enabled = False
End Sub

Sub MajLumieres()
    Dim i
    MajSelection
    If Not GameOn Or Tilted Then Exit Sub
    If MJEtat > 0 Then LumieresMiniJeu : Exit Sub      ' v0.97 : plateau sombre, fleches seules
    For i = 1 To 3
        If SkillActif And i = SkillLane Then
            LumiereLane(i).State = 2
        ElseIf SkillActif Then
            LumiereLane(i).State = 0            ' pendant le tir d'adresse, seul le couloir choisi est allume
        ElseIf Canal(i) Then
            LumiereLane(i).State = 1
        Else
            LumiereLane(i).State = 2       ' v0.49 : couloir a prendre : clignote
        End If
        If Canal(i) Then LumiereCanal(i).State = 1 Else LumiereCanal(i).State = 0
    Next
    ' (les lumieres des bumpers ne flashent qu'au contact de la bille : voir Bumper)
    For i = 1 To 4
        If DropBas(i) Then LumiereHack(i).State = 1 Else LumiereHack(i).State = 0
    Next
    If CPUOuvert Then lCPU.State = 2 Else lCPU.State = 0
    If MultiballActif And SuperJackpotAllume Then
        lCPU.BlinkInterval = 60
    Else
        lCPU.BlinkInterval = 125
    End If
    For i = 2 To 5
        If BonusMult >= i Then LumiereMult(i).State = 1 Else LumiereMult(i).State = 0
    Next
    If SuperMystere Then lCart.State = 2 Else lCart.State = 1
    If ExtraBallAllumee Then lExtraBall.State = 2 Else lExtraBall.State = 0
    If Not MANETTES_ACTIVES Then
        lGlitch.State = 0                   ' v1.17 : plus de manette au-dessus de ce voyant
    ElseIf GlitchCoups Mod 5 = 4 Then
        lGlitch.State = 2
    Else
        lGlitch.State = 1
    End If
    If ComboCote = 2 Then lOrbiteG.State = 2 Else lOrbiteG.State = 0
    If ComboCote = 1 Then lOrbiteD.State = 2 Else lOrbiteD.State = 0
    lInG.State = 1 : lInD.State = 1
    If KickbackArme And GameOn Then lOutG.State = 2 Else lOutG.State = 1     ' v0.70 : kickback arme
    If KickbackArmeD And GameOn Then lOutD.State = 2 Else lOutD.State = 1    ' v0.92 : kickback droit arme
    ' fleches des rampes : clignotent quand l'autre rampe donne le combo
    If MultiballActif Then
        ' jackpots : la fleche clignote tant que le jackpot de la rampe est disponible
        If (JackpotsRampes And 1) = 0 Then lUpload.State = 2 Else lUpload.State = 1
        If (JackpotsRampes And 2) = 0 Then lDownload.State = 2 Else lDownload.State = 1
    Else
        If DerniereRampe = 2 Then lUpload.State = 2 Else lUpload.State = 1
        If DerniereRampe = 1 Then lDownload.State = 2 Else lDownload.State = 1
    End If
    If Not BallSaveActif Then
        If ExtraBalls > 0 Then lShootAgain.State = 1 Else lShootAgain.State = 0
    End If
    LumieresMode
End Sub

'--- v0.97 : VAGUE D'ATTENTE (demande de Daniel) ---
' Table allumee sans credit : toutes les lumieres (lampes visibles et overlays lumineux) s'allument ensemble
' du bas vers le haut du plateau, restent allumees un instant, s'eteignent, puis la vague repart. Les fleches
' du centre se remplissent chevron par chevron (images fcp_*). Des qu'un credit est mis (ou qu'une partie
' commence), chaque lumiere reprend son etat et son animation normale.
' Liste des elements et de leur y : generee par construire_table.py (InitVagueAttente, a la fin du script).
Dim VagueAttente, VAPas, VASauve
VagueAttente = False : VAPas = 0
Const VA_BAS = 2150, VA_HAUT = -80          ' la vague part sous le bas du plateau et sort par le haut
Const VA_MONTEE = 64, VA_TENUE = 22, VA_NOIR = 14   ' tops de 25 ms : 1,6 s de montee, 0,55 s allume, 0,35 s eteint
Const VA_FONDU = 70                         ' bord doux de la vague (overlays)

Sub DebutVagueAttente()
    Dim i
    If VagueAttente Then Exit Sub
    If Not IsArray(VAObj) Then InitVagueAttente
    ReDim VASauve(UBound(VAObj))
    For i = 0 To UBound(VAObj)
        If VAType(i) = 0 Then VASauve(i) = VAObj(i).State Else VASauve(i) = VAObj(i).Opacity
    Next
    VagueAttente = True : VAPas = 0
    tmrVagueAttente.Enabled = True
    DOF DOF_VagueAttente, 1
End Sub

Sub FinVagueAttente()
    Dim i
    If Not VagueAttente Then Exit Sub
    VagueAttente = False
    tmrVagueAttente.Enabled = False
    DOF DOF_VagueAttente, 0
    For i = 0 To UBound(VAObj)
        If VAType(i) = 0 Then VAObj(i).State = VASauve(i) Else VAObj(i).Opacity = VASauve(i)
    Next
    For i = 0 To 2
        FlechesCentre(i).Image = "fc_" & i & "_" & FCPas(i)
        FlechesCentre(i).Opacity = 100
    Next
End Sub

Function VAFrontY(pas)
    If pas <= VA_MONTEE Then
        VAFrontY = VA_BAS + (VA_HAUT - VA_BAS) * pas / VA_MONTEE
    ElseIf pas <= VA_MONTEE + VA_TENUE Then
        VAFrontY = -100000                  ' tout allume
    Else
        VAFrontY = 100000                   ' tout eteint
    End If
End Function

Sub tmrVagueAttente_Timer()
    Dim i, front, v, k, a, ys
    VAPas = VAPas + 1
    If VAPas > VA_MONTEE + VA_TENUE + VA_NOIR Then VAPas = 1
    front = VAFrontY(VAPas)
    For i = 0 To UBound(VAObj)
        If VAType(i) = 0 Then
            If VAY(i) >= front Then VAObj(i).State = 1 Else VAObj(i).State = 0
        Else
            v = (VAY(i) - front) / VA_FONDU
            If v > 1 Then v = 1
            If v < 0 Then v = 0
            VAObj(i).Opacity = 100 * v
        End If
    Next
    For a = 0 To 2
        ys = VAFlecheY(a) : k = 0
        For i = 0 To UBound(ys)
            If ys(i) >= front Then k = k + 1
        Next
        FlechesCentre(a).Image = "fcp_" & a & "_" & k
        FlechesCentre(a).Opacity = 100
    Next
End Sub

'--- Mode attract : balayage des lumieres et pages d'ecran ---
Dim AttractPas, AttractPage, AttractCompteur
' v1.03 (Daniel) : tant que personne n'a appuye sur le bouton de credit, une main glisse une piece dans le
' monnayeur (INSERER UNE PIECE) au chargement puis toutes les 4 s. Les scores defilent sur le petit jeu.
Const COIN_TICKS = 40                       ' v1.16 : 40 x 150 ms = 6 s (la piece dure 3,2 s)
Dim CoinFini, CoinCompteur : CoinFini = False : CoinCompteur = 0

Sub DebutAttract()
    AttractPas = 0
    AttractPage = 0
    AttractCompteur = 0
    CoinCompteur = 0
    AllumerGI 1
    ToutesLumieres 0
    FondDMD 0                               ' v1.03 : jeu de plateforme derriere les scores
    tmrAttract.Enabled = True
    PageAttract
    If Not CoinFini Then DMDAnimAttract "piece"
    DOF DOF_BilleLanceur, 0
    LedLanceur False
    MajDOFStart
    If Credits = 0 And CreditsPartie > 0 And IsArray(FlechesCentre) Then DebutVagueAttente    ' v0.97 (au demarrage : fin de l'init)
    DOF DOF_Attract, 1
End Sub

Sub FinAttract()
    MenuActif = False                       ' v1.22
    FinVagueAttente                         ' v0.97
    DOF DOF_StartPossible, 0
    tmrAttract.Enabled = False
    If AnimEnCours >= 0 Then AnimCouper     ' v1.03 : piece en cours
    ToutesLumieres 0
    DOF DOF_Attract, 0
End Sub

Sub tmrAttract_Timer()
    Dim n, i
    n = UBound(LumieresJeu) + 1
    ' une vague de lumieres qui parcourt la table (v0.97 : sauf pendant la vague d'attente sans credit)
    If Not VagueAttente Then
    For i = 0 To n - 1
        If ((i + AttractPas) Mod 6) < 2 Then LumieresJeu(i).State = 1 Else LumieresJeu(i).State = 0
    Next
    End If
    AttractPas = AttractPas + 1
    If FacActif Then Exit Sub               ' v1.28 : menu des reglages ouvert
    If MenuActif Then                       ' v1.22 : menu des missions ouvert : ni piece ni pages
        MenuInactif = MenuInactif + 1
        If MenuInactif >= MENU_INACTIF Then FermerMenu
        Exit Sub
    End If
    If Not CoinFini Then                    ' v1.03 : la piece toutes les 4 s
        CoinCompteur = CoinCompteur + 1
        If CoinCompteur >= COIN_TICKS Then CoinCompteur = 0 : DMDAnimAttract "piece"
    End If
    If AnimEnCours >= 0 Then Exit Sub       ' v1.03 : la page attend la fin de l'animation
    AttractCompteur = AttractCompteur + 1
    If AttractCompteur >= 20 Then          ' environ 3 secondes par page
        AttractCompteur = 0
        AttractPage = (AttractPage + 1) Mod 5
        PageAttract
    End If
End Sub

Sub PageAttract()
    Select Case AttractPage
        Case 0 : DMDEcran "RGB OVERRIDE", "PIX VS NEXACORE"
        Case 1
            If CreditsPartie = 0 Then
                DMDEcran "FREE PLAY", "APPUYEZ SUR START"
            ElseIf Credits >= CreditsPartie Then
                DMDEcran TexteCredits(), "APPUYEZ SUR START"
            Else
                DMDEcran TexteCredits(), CreditsPartie & " CREDITS = 1 PARTIE"
            End If
        Case 2, 3 : DMDTableauHS AttractPage - 2     ' v1.14 : records 1-2 puis 3-4 (3 s chacun), au-dessus du jeu de PIX
        Case 4
            If DernierScore(1) > 0 Then
                DMDEcran "DERNIER SCORE", FormatScore(DernierScore(1))
            Else
                DMDEcran "VERSION " & cVersion, "TABLE ORIGINALE"
            End If
    End Select
End Sub

' v1.22 (Daniel) : MENU DES MISSIONS. Hors partie (avant de mettre un credit ou en attendant START), un flipper
' ouvre le menu : flipper droit = mission suivante, gauche = precedente. Le petit jeu de PIX est cache, l'ecran
' entier sert au menu : titre (7x13), 5 lignes (5x7), page en bas. START, une piece ou 30 s sans flipper : sortie.
' Le texte vient de generateurs/missions.py (qui ecrit aussi MISSIONS.txt).
' --- MISSIONS (missions.py) ---
Const MIS_NB = 31
Dim MisT : MisT = Array("MISSIONS", "SKILL SHOT", "CANAUX RGB", "BOUCLE RGB", "PARE-FEU", "H-A-C-K", "NEON RUN", "PIRATAGE CPU", "ROOT ACCESS", "CARTOUCHE", "MODE 1 BOOT", "MODE 2 PHISHING", "MOT DE PASSE", "BRUTE FORCE", "TELECHARGEMENT", "RETRO GLITCH", "OVERCLOCK", "OVERRIDE", "SMARTPHONE", "ORBITES", "RAMPES", "SERIE X3", "TRIPLE COMBO X4", "SUPER COMBO X5", "MULTIPLICATEUR", "BOSS VIRUS", "PORTES DEROBEES", "KICKBACKS", "SPINNERS", "EXTRA BALL", "BONUS")
Dim MisL : MisL = Array( _
    "FLIPPER DROIT :|MISSION SUIVANTE|FLIPPER GAUCHE :|MISSION PRECEDENTE|START : JOUER", _
    "AU LANCEMENT, UN|COULOIR R G B|CLIGNOTE. FLIPPERS|POUR LE CHOISIR.|DEDANS = 50 000", _
    "COULOIRS DU HAUT :|R G B = 5 000 CHACUN.|FLIPPERS = ROTATION.|R+G+B = BLANC :|BONUS +1 (MAX X5)", _
    "RAMPE LOOP RGB,|VISEE DU FLIPPER|DROIT : 20 000|ET ALLUME LE CANAL|RGB SUIVANT", _
    "BUMPERS : 1 000.|3 000 SI LE CANAL|DE LEUR COULEUR|EST ALLUME|", _
    "4 BARRETTES DE RAM :|5 000 CHACUNE.|LES 4 ABAISSEES|OUVRENT LE CPU|", _
    "H-A-C-K COMPLET (HORS|MULTIBALL ET MODE) :|LE NEXACORE TOURNE.|MINI-JEU SUR LE DMD :|ESQUIVE AUX FLIPPERS", _
    "TROU DU CPU OUVERT :|50 000, PUIS +25 000|A CHAQUE FOIS.|LA BILLE EST|VERROUILLEE", _
    "3 BILLES VERROUILLEES|= MULTIBALL 3 BILLES.|RAMPE = JACKPOT|LES 2 RAMPES : SUPER|JACKPOT AU CPU", _
    "EXTRA BALL ALLUMEE :|ELLE LA DONNE.|SINON : LANCE LE|MODE SUIVANT (30 S)|OU UN MYSTERE", _
    "LES DEUX ORBITES :|50 000 CHACUNE||REUSSI : +100 000|TEMPS : 30 S", _
    "3 BILLES DANS LE|SMARTPHONE :|40 000 CHACUNE|REUSSI : +150 000|TEMPS : 30 S", _
    "MODE 3 : 4 TIRS DANS|L ORDRE AFFICHE|(ORBITES, RAMPES) :|50 000 CHACUN|REUSSI : +200 000", _
    "MODE 4 : SPINNER|BRUTE FORCE :|2 000 PAR TOUR|60 TOURS : +150 000|TEMPS : 30 S", _
    "MODE 5 : 4 RAMPES|UPLOAD OU DOWNLOAD :|75 000 CHACUNE|REUSSI : +250 000|TEMPS : 30 S", _
    "MODE 6 : LE BOSS|VIRUS SORT. TOUCHE-|LE 3 FOIS : 50 000|CHACUNE. +150 000|PERDUE : A REJOUER", _
    "MODE 7 : TOUS LES|POINTS X2.|CPU = 200 000|VENTILATEUR AU MAX|TEMPS : 30 S", _
    "APRES LES 7 MODES :|45 S, 6 TIRS (ORBITES|RAMPES, CPU, VIRUS) :|250 000 CHACUN|LES 6 : +1 000 000", _
    "CHAQUE BILLE = SMS,|LA 3E = APPEL.|ECRAN TACTILE R G B :|3 BILLES = 20 000|ET CARTOUCHE X2", _
    "ORBITE : 2 000.|L AUTRE ORBITE EN|MOINS DE 3 S :|COMBO 15 000|ET SCORE X2", _
    "UPLOAD / DOWNLOAD :|10 000.|L AUTRE RAMPE EN|MOINS DE 4 S :|COMBO 25 000", _
    "3 BILLES D AFFILEE|BORNE OU SMARTPHONE|(MEME JOUET) :|250 000, SCORE X3|ET LE VIRUS SORT", _
    "UPLOAD + LOOP RGB +|DOWNLOAD EN MOINS|DE 10 S (ORDRE|LIBRE) :|SCORE X4", _
    "LES 2 ORBITES, LES 2|RAMPES ET LA LOOP|RGB EN MOINS DE 20 S|(ORDRE LIBRE) :|SCORE X5", _
    "SCORE X2 A X5 :|TOUS LES POINTS|PENDANT 30 S. LE PLUS|FORT EST GARDE.|BILLE PERDUE = FIN", _
    "3 COMBOS OU UNE SERIE|X3 : LE VIRUS SORT|15 S. 3 COUPS AVANT|QU IL RENTRE : VIRUS|ELIMINE 500 000", _
    "POCHES A GAUCHE ET|A DROITE : 7 500.|LA BILLE REPART|SUR LE RAIL|LE PLUS PROCHE", _
    "ALLUMES A CHAQUE|BILLE : RENVOIENT LA|BILLE (10 000).|RALLUMES PAR|R+G+B = BLANC", _
    "TUNNELS USB ET|BRUTE FORCE :|100 PAR TOUR||", _
    "BALL SAVE 10 S A|CHAQUE BILLE.|2E PIRATAGE DU CPU :|EXTRA BALL A PRENDRE|DANS LA CARTOUCHE", _
    "FIN DE BILLE :|BONUS ACCUMULE X LE|MULTIPLICATEUR DE|BONUS (X1 A X5)|1 A 4 JOUEURS")
' --- FIN MISSIONS ---
Const MENU_INACTIF = 200                    ' x 150 ms (tmrAttract) = 30 s
Dim MenuActif, MenuPage, MenuInactif : MenuActif = False : MenuPage = 0 : MenuInactif = 0
Sub MenuMissions(sens)
    If Not MenuActif Then
        MenuActif = True : MenuPage = 0
        AnimCouper
        FondDMD -1
    Else
        MenuPage = (MenuPage + sens + MIS_NB) Mod MIS_NB
    End If
    MenuInactif = 0
    SonInterface "snd_bip"
    AfficherMission
End Sub
Sub FermerMenu()
    If Not MenuActif Then Exit Sub
    MenuActif = False
    FondDMD 0
    AttractCompteur = 0
    PageAttract
End Sub
Sub AfficherMission()
    Dim l, i, lbls
    l = Split(Tr(MisL(MenuPage)), "|")       ' v1.28 : les 5 lignes traduites en bloc
    If TextesSecours Then DMDLigne1.Text = Tr(MisT(MenuPage)) : DMDLigne2.Text = l(0) & " " & l(1)
    If Not UseFlex Then Exit Sub
    On Error Resume Next
    FlexDMD.LockRenderThread
    CacherTextes
    lbls = Array(LblHS(1), LblHS(2), LblHS(3), LblHS(4), LblL1)
    TexteAjuste LblHS(0), MisT(MenuPage), Array(FntGros, FntMoyen, FntPetit), Array(8, 7, 6)
    LblHS(0).SetAlignedPosition 64, 0, 1
    LblHS(0).Visible = True
    For i = 0 To 4
        If l(i) = "" Then l(i) = " "
        TexteAjuste lbls(i), l(i), Array(FntPetit, FntMini), Array(6, 5)
        lbls(i).SetAlignedPosition 64, 16 + 9 * i, 1
        lbls(i).Visible = True
    Next
    If MenuPage = 0 Then
        TexteAjuste LblL3, MIS_NB - 1 & " MISSIONS  >", Array(FntJaune, FntMini), Array(6, 5)
    Else
        TexteAjuste LblL3, "<   " & MenuPage & "/" & (MIS_NB - 1) & "   >", Array(FntJaune, FntMini), Array(6, 5)
    End If
    LblL3.SetAlignedPosition 64, 67, 1
    LblL3.Visible = True
    FlexDMD.UnlockRenderThread
    Err.Clear
End Sub

' v1.04 : tableau des meilleurs scores en plein ecran (par-dessus le petit jeu de PIX)
Sub DMDTableauHS(page)
    Dim i, j
    If FacActif Then Exit Sub
    AnimCouper
    If Not UseFlex Then
        If TextesSecours Then DMDLigne1.Text = "1. " & HSNom(1) : DMDLigne2.Text = FormatScore(HSScore(1))
        Exit Sub
    End If
    On Error Resume Next
    FlexDMD.LockRenderThread
    CacherTextes
    LblHS(0).Text = Tr("MEILLEURS SCORES")
    LblHS(0).SetAlignedPosition 64, 1, 1
    LblHS(0).Visible = True
    ' v1.14 (Daniel : rien ne se chevauche) : 2 records par page, lignes 10-22 et 28-40 ; lignes 48-74 : jeu de PIX
    For j = 0 To 1
        i = 1 + 2 * page + j
        If i = 1 Then
            TexteAjuste LblHS(i), i & " " & HSNom(i) & " " & FormatScore(HSScore(i)), Array(FntGros, FntMoyen, FntPetit), Array(8, 7, 6)
        Else
            TexteAjuste LblHS(i), i & " " & HSNom(i) & " " & FormatScore(HSScore(i)), Array(FntGrosM, FntMoyen, FntPetit), Array(8, 7, 6)
        End If
        LblHS(i).SetAlignedPosition 64, 10 + j * 18, 1
        LblHS(i).Visible = True
    Next
    FlexDMD.UnlockRenderThread
    Err.Clear
End Sub

'==============================================================================
' 9b. v1.28 (Daniel) : MENU DES REGLAGES (FACTORY) ET LANGUES DU DMD
' Hors partie, START tenu 3 s ouvre le menu sur le DMD (un appui court lance la partie au relachement).
'   Flippers : reglage precedent / suivant.  START : modifier (la valeur clignote, flippers = moins / plus,
'   START = valider ; la langue, les volumes et les luminosites changent tout de suite pour essayer).
'   Au bout de la liste : REGLAGES D USINE, QUITTER SANS SAUVER, SAUVER ET REDEMARRER (START) : les reglages
'   sont enregistres (SaveValue, cle "Fac...") et appliques aussitot, la table repart en attente.
' Les textes du DMD passent tous par Tr() : texte entier traduit, sinon mot a mot (bloc genere par
' generateurs/langues.py). Pas d'accents (absents des polices du DMD).
'==============================================================================
Const FAC_LANGUE = 0, FAC_VOLGEN = 1, FAC_VOLMUS = 2, FAC_VOLEFF = 3, FAC_VOLMECA = 4, FAC_VOLBILLE = 5
Const FAC_VOLPERDUE = 6, FAC_LUMDMD = 7, FAC_LUMTABLE = 8, FAC_JOUETS = 9, FAC_RUBANS = 10
Const FAC_BILLES = 11, FAC_BALLSAVE = 12, FAC_TILT = 13, FAC_CREDITS = 14
Const FAC_NB = 15                                       ' 15 reglages, puis 3 actions
Const FAC_USINE = 15, FAC_QUITTER = 16, FAC_SAUVER = 17, FAC_LIGNES = 18
Const FAC_TENUE_MS = 3000                               ' START tenu 3 s
Dim FacVal(14), FacAvant(14)
Dim FacNom : FacNom = Array("LANGUE", "VOLUME GENERAL", "VOLUME MUSIQUE", "VOLUME EFFETS", "VOLUME MECANIQUE", _
    "VOLUME BILLE", "VOLUME BILLE PERDUE", "LUMINOSITE DMD", "LUMINOSITE TABLE", "JOUETS DOF", "RUBANS LED", _
    "BILLES PAR PARTIE", "BALL SAVE", "AVERTISSEMENTS TILT", "CREDITS PAR PARTIE", _
    "REGLAGES D USINE", "QUITTER SANS SAUVER", "SAUVER ET REDEMARRER")
Dim FacCle : FacCle = Array("Langue", "VolGeneral", "VolMusique", "VolEffets", "VolMeca", "VolBille", "VolPerdue", _
    "LumDMD", "LumTable", "Jouets", "Rubans", "Billes", "BallSave", "Tilt", "CreditsPartie")
'                          LG  VG  VM  VE  VMe VB  VP  LD  LT  JO  RU  BI  BS  TI  CR
Dim FacMin : FacMin = Array(0, 0, 0, 0, 0, 0, 0, 1, 5, 0, 0, 3, 0, 0, 0)
Dim FacMax : FacMax = Array(4, 10, 10, 10, 10, 10, 10, 4, 15, 1, 1, 5, 4, 5, 3)
Dim FacDef : FacDef = Array(0, 10, 7, 8, 8, 5, 6, 4, 10, 1, 1, 3, 2, 2, 3)
' valeurs d'origine : musique 0,7 ; effets 1,0 (0,8 pour l'interface) ; mecanique 0,8 ; roulement 0,5 ;
' bille perdue 0,6 (0,8 avant la v1.28, trop fort) ; ball save 2 = 10 s ; credits 0 = free play
Dim FacActif, FacPos, FacEdit, FacClig, StartTenu, StartAppui, StartConsomme
FacActif = False : FacPos = 0 : FacEdit = False : FacClig = True
StartTenu = False : StartAppui = 0 : StartConsomme = False
Dim VolGeneral, VolMusique, VolPerdue, LumF
VolGeneral = 1 : VolMusique = 0.7 : VolPerdue = 0.6 : LumF = 1
Dim DOFJouets, DOFRubans : DOFJouets = True : DOFRubans = True
Dim Langue, LangDic, LangCache, LangMots, LangRe
Langue = 0

Function VolMax1(v)
    If v > 1 Then VolMax1 = 1 Else VolMax1 = v
End Function

Sub FacCharger()
    Dim i, v
    For i = 0 To FAC_NB - 1
        v = LoadValue(cGameName, "Fac" & FacCle(i))
        If IsNumeric(v) Then
            If v <> "" Then v = CInt(v) Else v = FacDef(i)
        Else
            v = FacDef(i)
        End If
        If v < FacMin(i) Or v > FacMax(i) Then v = FacDef(i)
        FacVal(i) = v
    Next
End Sub

Sub FacSauver()
    Dim i
    For i = 0 To FAC_NB - 1 : SaveValue cGameName, "Fac" & FacCle(i), FacVal(i) : Next
End Sub

' applique tous les reglages (au demarrage, pendant le menu pour essayer, a la sauvegarde)
Sub FacAppliquer()
    If Langue <> FacVal(FAC_LANGUE) Or Not IsObject(LangDic) Then
        Langue = FacVal(FAC_LANGUE)
        LangCharger
        LangMotsCharger
    End If
    VolGeneral = FacVal(FAC_VOLGEN) / 10
    OptVolume = VolGeneral * FacVal(FAC_VOLEFF) / 8         ' 8 = volume d'origine des effets
    VolMusique = VolGeneral * FacVal(FAC_VOLMUS) / 10
    VolPerdue = VolGeneral * FacVal(FAC_VOLPERDUE) / 10
    VolumeDial = VolGeneral * FacVal(FAC_VOLMECA) / 10      ' sons mecaniques (vpw_physique.vbs)
    BallRollVolume = VolGeneral * FacVal(FAC_VOLBILLE) / 10
    RampRollVolume = BallRollVolume
    OptBallsPerGame = FacVal(FAC_BILLES)
    OptBallSaveTime = 5 * FacVal(FAC_BALLSAVE)
    OptTiltWarnings = FacVal(FAC_TILT)
    CreditsPartie = FacVal(FAC_CREDITS)
    If DOFJouets And FacVal(FAC_JOUETS) = 0 Then DOFToutEteindre 101, 299
    If DOFRubans And FacVal(FAC_RUBANS) = 0 Then DOFToutEteindre 300, 599
    DOFJouets = (FacVal(FAC_JOUETS) = 1)
    DOFRubans = (FacVal(FAC_RUBANS) = 1)
    LumDMDAppliquer
    LumTableAppliquer
    MusVolAct = -1
    If MusAttract Then                      ' musique d'attente relancee au nouveau volume (tmrMusique)
        StopSound "mus_attente"
        MusAttract = False
    End If
End Sub

' --- DOF : jouets (101 a 299) et rubans LED (300 a 599) desactivables ---
Function DOFPermis(numero, v)
    DOFPermis = True
    If v = 0 Then Exit Function             ' eteindre est toujours permis
    If numero >= 101 And numero <= 299 And Not DOFJouets Then DOFPermis = False
    If numero >= 300 And numero <= 599 And Not DOFRubans Then DOFPermis = False
End Function

Sub DOFToutEteindre(a, b)
    Dim n
    If Not DOFDirectOn And Not B2SOn Then Exit Sub
    For n = a To b : DOFEnvoyer n, 0 : Next
End Sub

' --- luminosite du DMD : voile noir transparent par-dessus tout (textures dmd_voile_1..3 : 25, 50, 75 %) ---
Dim VoileImgs(3), VoilePret : VoilePret = False
Sub InitVoile()
    Dim n
    On Error Resume Next
    FlexDMD.LockRenderThread
    For n = 1 To 3
        Set VoileImgs(n) = FlexDMD.NewImage("Voile" & n, "VPX.dmd_voile_" & n)
        VoileImgs(n).Visible = False
        FlexDMD.Stage.AddActor VoileImgs(n)
    Next
    FlexDMD.UnlockRenderThread
    If Err.Number = 0 Then VoilePret = True
    Err.Clear
End Sub

Sub LumDMDAppliquer()
    Dim n
    If Not UseFlex Or Not VoilePret Then Exit Sub
    On Error Resume Next
    FlexDMD.LockRenderThread
    For n = 1 To 3 : VoileImgs(n).Visible = (FacVal(FAC_LUMDMD) = 4 - n) : Next
    FlexDMD.UnlockRenderThread
    Err.Clear
End Sub

' --- luminosite de la table : table de couleurs (LUT) appliquee par VPX a toute l'image, relue a chaque image
' (textures lut_lum_05..15 = 50 a 150 %). Essai v1.28 : EnvironmentEmissionScale, LightEmissionScale et
' IntensityScale changes en cours de partie ne changent rien a l'ecran dans VPX 10.8.
Sub LumTableAppliquer()
    LumF = FacVal(FAC_LUMTABLE) / 10
    On Error Resume Next
    If FacVal(FAC_LUMTABLE) = 10 Then
        Table1.ColorGradeImage = ""
    Else
        Table1.ColorGradeImage = "lut_lum_" & Right("0" & FacVal(FAC_LUMTABLE), 2)
    End If
    Err.Clear
End Sub

' --- START : appui court = partie (au relachement), tenu 3 s = menu des reglages ---
Function AttenteLibre()
    AttenteLibre = Not GameOn And Not AttenteFinPartie And MJEtat = 0 And Not SaisieHS
End Function

Sub tmrStartTenu_Timer()
    If Not StartTenu Then tmrStartTenu.Enabled = False : Exit Sub
    If GameTime - StartAppui >= FAC_TENUE_MS Then
        tmrStartTenu.Enabled = False
        StartConsomme = True
        If AttenteLibre() Then FacOuvrir
    End If
End Sub

Sub FacOuvrir()
    Dim i
    For i = 0 To FAC_NB - 1 : FacAvant(i) = FacVal(i) : Next
    If MenuActif Then MenuActif = False
    FlipperGauche False : FlipperDroit False    ' les flippers du mode attente retombent
    FacActif = True : FacPos = 0 : FacEdit = False : FacClig = True
    AnimCouper
    tmrMessage.Enabled = False : tmrSequence.Enabled = False : MsgActif = False
    FondDMD -1
    SonInterface "snd_d_confirm"
    FacAfficher
    tmrFacClig.Enabled = True
End Sub

Sub FacFermer(texte)
    FacActif = False : FacEdit = False
    tmrFacClig.Enabled = False
    StartTenu = False : StartConsomme = True    ' le relachement de START ne lance pas de partie
    AnimsLangue                                 ' animations avec des mots dans la nouvelle langue
    FondDMD 0
    DebutAttract                                ' "redemarrage" : la table repart en attente
    DMDMessage texte, "", 1800
End Sub

Sub FacTouche(keycode)
    Dim s, i
    If keycode = AddCreditKey Or keycode = AddCreditKey2 Then AjoutCredit : Exit Sub
    If keycode = LeftFlipperKey Or keycode = RightFlipperKey Then
        If keycode = LeftFlipperKey Then s = -1 Else s = 1
        If FacEdit Then
            FacVal(FacPos) = FacVal(FacPos) + s
            If FacVal(FacPos) > FacMax(FacPos) Then FacVal(FacPos) = FacMin(FacPos)
            If FacVal(FacPos) < FacMin(FacPos) Then FacVal(FacPos) = FacMax(FacPos)
            FacAppliquer                        ' essai immediat
            FacApercuSon
        Else
            FacPos = (FacPos + s + FAC_LIGNES) Mod FAC_LIGNES
            SonInterface "snd_bip"
        End If
        FacClig = True
        FacAfficher
    ElseIf keycode = StartGameKey Then
        If FacPos < FAC_NB Then
            FacEdit = Not FacEdit
            SonInterface "snd_d_confirm"
            FacClig = True
            FacAfficher
        ElseIf FacPos = FAC_USINE Then
            For i = 0 To FAC_NB - 1 : FacVal(i) = FacDef(i) : Next
            FacAppliquer
            SonInterface "snd_d_confirm"
            FacAfficher
            FacInfo "REGLAGES RESTAURES"
        ElseIf FacPos = FAC_QUITTER Then
            For i = 0 To FAC_NB - 1 : FacVal(i) = FacAvant(i) : Next
            FacAppliquer
            SonInterface "snd_bip"
            FacFermer "ANNULE"
        Else
            FacSauver
            FacAppliquer
            SonInterface "snd_d_confirm"
            FacFermer "REDEMARRAGE"
        End If
    End If
End Sub

' un son pour entendre le nouveau volume
Sub FacApercuSon()
    Select Case FacPos
        Case FAC_VOLGEN, FAC_VOLEFF : SonInterface "snd_bip"
        Case FAC_VOLMECA : PlaySoundAtLevelStatic "Flipper_L01", 1, LeftFlipper
        Case FAC_VOLPERDUE : StopSound "snd_d_game_over" : PlaySound "snd_d_game_over", 0, VolMax1(VolPerdue)
        Case FAC_VOLMUS                     ' la musique d'attente repart au nouveau volume
        Case Else : SonInterface "snd_bip"
    End Select
End Sub

Function FacTexteValeur(i)
    Dim v : v = FacVal(i)
    Select Case i
        Case FAC_LANGUE : FacTexteValeur = LangNoms(v)
        Case FAC_VOLGEN, FAC_VOLMUS, FAC_VOLEFF, FAC_VOLMECA, FAC_VOLBILLE, FAC_VOLPERDUE, FAC_LUMTABLE
            FacTexteValeur = CStr(10 * v)            ' pas de % dans les polices du DMD : 0 a 100
        Case FAC_LUMDMD : FacTexteValeur = CStr(25 * v)
        Case FAC_JOUETS, FAC_RUBANS : If v = 1 Then FacTexteValeur = "ON" Else FacTexteValeur = "OFF"
        Case FAC_BALLSAVE : If v = 0 Then FacTexteValeur = "OFF" Else FacTexteValeur = (5 * v) & " S"
        Case FAC_CREDITS : If v = 0 Then FacTexteValeur = Tr("FREE PLAY") Else FacTexteValeur = CStr(v)
        Case Else : FacTexteValeur = CStr(v)
    End Select
End Function

Sub FacAfficher()
    Dim val, aide1, aide2
    If FacPos < FAC_NB Then
        val = FacTexteValeur(FacPos)
        If FacEdit Then
            val = "< " & val & " >" : aide1 = "FLIPPERS : REGLER" : aide2 = "START : VALIDER"
        Else
            aide1 = "FLIPPERS : CHOISIR" : aide2 = "START : MODIFIER"
        End If
    Else
        val = "" : aide1 = "FLIPPERS : CHOISIR" : aide2 = "START : OK"
    End If
    If TextesSecours Then DMDLigne1.Text = Tr(FacNom(FacPos)) : DMDLigne2.Text = val
    If Not UseFlex Then Exit Sub
    On Error Resume Next
    FlexDMD.LockRenderThread
    CacherTextes
    TexteAjuste LblHS(0), Tr("REGLAGES") & "  " & (FacPos + 1) & "/" & FAC_LIGNES, Array(FntJaune, FntMini), Array(6, 5)
    LblHS(0).SetAlignedPosition 64, 1, 1
    TexteAjuste LblHS(1), FacNom(FacPos), Array(FntGros, FntMoyen, FntPetit, FntMini), Array(8, 7, 6, 5)
    LblHS(1).SetAlignedPosition 64, 13, 1
    TexteAjuste LblHS(2), val, Array(FntGrosM, FntMoyen, FntPetit), Array(8, 7, 6)
    LblHS(2).SetAlignedPosition 64, 32, 1
    TexteAjuste LblHS(3), aide1, Array(FntPetit, FntMini), Array(6, 5)
    LblHS(3).SetAlignedPosition 64, 56, 1
    TexteAjuste LblHS(4), aide2, Array(FntPetit, FntMini), Array(6, 5)
    LblHS(4).SetAlignedPosition 64, 66, 1
    LblHS(0).Visible = True : LblHS(1).Visible = True : LblHS(2).Visible = (FacClig Or Not FacEdit)
    LblHS(3).Visible = True : LblHS(4).Visible = True
    FlexDMD.UnlockRenderThread
    Err.Clear
End Sub

' message bref a la place de la valeur (ex. REGLAGES RESTAURES)
Sub FacInfo(texte)
    If Not UseFlex Then Exit Sub
    On Error Resume Next
    FlexDMD.LockRenderThread
    TexteAjuste LblHS(2), texte, Array(FntGrosM, FntMoyen, FntPetit, FntMini), Array(8, 7, 6, 5)
    LblHS(2).SetAlignedPosition 64, 32, 1
    LblHS(2).Visible = True
    FlexDMD.UnlockRenderThread
    Err.Clear
End Sub

Sub tmrFacClig_Timer()
    If Not FacActif Then tmrFacClig.Enabled = False : Exit Sub
    If Not FacEdit Then Exit Sub
    FacClig = Not FacClig
    On Error Resume Next
    LblHS(2).Visible = FacClig
    Err.Clear
End Sub

' --- traduction des textes du DMD ---
Sub LangAjout(fr, en, es, it, pt)
    Select Case Langue
        Case 1 : LangDic(fr) = en
        Case 2 : LangDic(fr) = es
        Case 3 : LangDic(fr) = it
        Case 4 : LangDic(fr) = pt
    End Select
End Sub

Function EstLettre(c)
    EstLettre = (c >= "A" And c <= "Z")
End Function

Function Tr(ByVal txt)
    Tr = txt
    If Langue = 0 Or Not IsObject(LangDic) Then Exit Function
    If LangDic.Exists(txt) Then Tr = LangDic(txt) : Exit Function
    If LangCache.Exists(txt) Then Tr = LangCache(txt) : Exit Function
    If Not IsObject(LangRe) Then
        Set LangRe = New RegExp
        LangRe.Pattern = "[A-Z][A-Z]"
    End If
    If Not LangRe.Test(txt) Then Exit Function      ' aucun mot (scores, nombres)
    Tr = TrMots(txt)
    If LangCache.Count < 3000 Then LangCache(txt) = Tr
End Function

' mot a mot : a chaque debut de mot, l'expression connue la plus longue (mots entiers) est remplacee
Function TrMots(txt)
    Dim i, n, k, m, r, trouve, c
    n = Len(txt) : i = 1 : r = ""
    Do While i <= n
        trouve = False
        If i = 1 Then c = " " Else c = Mid(txt, i - 1, 1)
        If Not EstLettre(c) And EstLettre(Mid(txt, i, 1)) Then
            For k = 0 To UBound(LangMots)
                m = LangMots(k)
                If Mid(txt, i, Len(m)) = m Then
                    If i + Len(m) > n Then c = " " Else c = Mid(txt, i + Len(m), 1)
                    If Not EstLettre(c) Then
                        r = r & LangDic(m) : i = i + Len(m) : trouve = True
                        Exit For
                    End If
                End If
            Next
        End If
        If Not trouve Then r = r & Mid(txt, i, 1) : i = i + 1
    Loop
    TrMots = r
End Function

' --- LANGUES (langues.py) ---
' v1.28 : genere par generateurs/langues.py (ne pas modifier a la main)
Const LANG_NB = 5
Dim LangNoms : LangNoms = Array("FRANCAIS", "ENGLISH", "ESPANOL", "ITALIANO", "PORTUGUES")
Sub LangCharger()
    Set LangDic = CreateObject("Scripting.Dictionary")
    Set LangCache = CreateObject("Scripting.Dictionary")
    If Langue = 0 Then Exit Sub
    LangAjout "JOUEUR", "PLAYER", "JUGADOR", "GIOCATORE", "JOGADOR"
    LangAjout "BALLE", "BALL", "BOLA", "PALLA", "BOLA"
    LangAjout "BILLE", "BALL", "BOLA", "PALLA", "BOLA"
    LangAjout "BILLES", "BALLS", "BOLAS", "PALLE", "BOLAS"
    LangAjout "RECORD", "RECORD", "RECORD", "RECORD", "RECORDE"
    LangAjout "PERDUE !", "LOST !", "PERDIDA !", "PERSA !", "PERDIDA !"
    LangAjout "ESSAIE", "TRY", "INTENTA", "RIPROVA", "TENTE"
    LangAjout "ENCORE !", "AGAIN !", "OTRA VEZ", "ANCORA !", "DE NOVO !"
    LangAjout "BILLE PERDUE !", "BALL LOST !", "BOLA PERDIDA !", "PALLA PERSA !", "BOLA PERDIDA !"
    LangAjout "ESSAIE ENCORE !", "TRY AGAIN !", "INTENTALO OTRA VEZ", "RIPROVA ANCORA !", "TENTE DE NOVO !"
    LangAjout "SECONDES", "SECONDS", "SEGUNDOS", "SECONDI", "SEGUNDOS"
    LangAjout "ATTENTION", "WARNING", "CUIDADO", "ATTENZIONE", "ATENCAO"
    LangAjout "AVERTISSEMENT", "WARNING", "AVISO", "AVVISO", "AVISO"
    LangAjout "SYSTEME BLOQUE", "SYSTEM LOCKED", "SISTEMA BLOQUEADO", "SISTEMA BLOCCATO", "SISTEMA BLOQUEADO"
    LangAjout "CREDITS", "CREDITS", "CREDITOS", "CREDITI", "CREDITOS"
    LangAjout "APPUYEZ SUR START", "PRESS START", "PULSA START", "PREMI START", "APERTE START"
    LangAjout "ENCORE", "NEED", "FALTAN", "ANCORA", "FALTAM"
    LangAjout "POUR JOUER", "MORE TO PLAY", "PARA JUGAR", "PER GIOCARE", "PARA JOGAR"
    LangAjout "INSEREZ DES CREDITS", "INSERT CREDITS", "INSERTA CREDITOS", "INSERISCI CREDITI", "INSIRA CREDITOS"
    LangAjout "AJOUTE", "ADDED", "ANADIDO", "AGGIUNTO", "ADICIONADO"
    LangAjout "CONNEXION...", "CONNECTING...", "CONECTANDO...", "CONNESSIONE...", "CONECTANDO..."
    LangAjout "BALLE SAUVEE", "BALL SAVED", "BOLA SALVADA", "PALLA SALVATA", "BOLA SALVA"
    LangAjout "NE BOUGEZ PAS", "HOLD STILL", "NO TE MUEVAS", "NON MUOVERTI", "NAO SE MEXA"
    LangAjout "REJOUEZ", "SHOOT AGAIN", "TIRA OTRA VEZ", "RIGIOCA", "JOGUE DE NOVO"
    LangAjout "MEME JOUEUR", "SAME PLAYER", "MISMO JUGADOR", "STESSO GIOCATORE", "MESMO JOGADOR"
    LangAjout "FIN DE PARTIE", "GAME OVER", "FIN DEL JUEGO", "FINE PARTITA", "FIM DE JOGO"
    LangAjout "DECONNEXION", "DISCONNECTED", "DESCONEXION", "DISCONNESSO", "DESCONECTADO"
    LangAjout "TRIPLE", "TRIPLE", "TRIPLE", "TRIPLO", "TRIPLO"
    LangAjout "CANAL", "CHANNEL", "CANAL", "CANALE", "CANAL"
    LangAjout "CANAL ROUGE", "RED CHANNEL", "CANAL ROJO", "CANALE ROSSO", "CANAL VERMELHO"
    LangAjout "CANAL VERT", "GREEN CHANNEL", "CANAL VERDE", "CANALE VERDE", "CANAL VERDE"
    LangAjout "CANAL BLEU", "BLUE CHANNEL", "CANAL AZUL", "CANALE BLU", "CANAL AZUL"
    LangAjout "PIRATE", "HACKED", "HACKEADO", "HACKERATO", "HACKEADO"
    LangAjout "ROUGE", "RED", "ROJO", "ROSSO", "VERMELHO"
    LangAjout "VERT", "GREEN", "VERDE", "VERDE", "VERDE"
    LangAjout "BLEU", "BLUE", "AZUL", "BLU", "AZUL"
    LangAjout "ECRAN", "SCREEN", "PANTALLA", "SCHERMO", "TELA"
    LangAjout "ECRAN DEVERROUILLE", "SCREEN UNLOCKED", "PANTALLA LIBRE", "SCHERMO SBLOCCATO", "TELA LIBERADA"
    LangAjout "BLANC", "WHITE", "BLANCO", "BIANCO", "BRANCO"
    LangAjout "ACCES CPU OUVERT", "CPU ACCESS OPEN", "ACCESO CPU ABIERTO", "ACCESSO CPU APERTO", "ACESSO CPU ABERTO"
    LangAjout "BILLE VERROUILLEE", "BALL LOCKED", "BOLA BLOQUEADA", "PALLA BLOCCATA", "BOLA TRAVADA"
    LangAjout "VERROU", "LOCK", "BLOQUEO", "BLOCCO", "TRAVA"
    LangAjout "EXTRA BALL ALLUMEE", "EXTRA BALL LIT", "BOLA EXTRA ACTIVA", "EXTRA BALL ACCESA", "BOLA EXTRA ACESA"
    LangAjout "EXTRA BALL", "EXTRA BALL", "BOLA EXTRA", "EXTRA BALL", "BOLA EXTRA"
    LangAjout "CONTINUE ?", "CONTINUE ?", "CONTINUA ?", "CONTINUA ?", "CONTINUA ?"
    LangAjout "CARTOUCHE", "CARTRIDGE", "CARTUCHO", "CARTUCCIA", "CARTUCHO"
    LangAjout "ALERTE VIRUS", "VIRUS ALERT", "ALERTA VIRUS", "ALLARME VIRUS", "ALERTA VIRUS"
    LangAjout "TOUCHEZ-LE", "HIT IT", "GOLPEALO", "COLPISCILO", "ACERTE-O"
    LangAjout "FOIS", "TIMES", "VECES", "VOLTE", "VEZES"
    LangAjout "VIRUS ELIMINE", "VIRUS DESTROYED", "VIRUS ELIMINADO", "VIRUS ELIMINATO", "VIRUS ELIMINADO"
    LangAjout "VIRUS TOUCHE", "VIRUS HIT", "VIRUS TOCADO", "VIRUS COLPITO", "VIRUS ATINGIDO"
    LangAjout "BOUCLE RGB", "RGB LOOP", "BUCLE RGB", "LOOP RGB", "LOOP RGB"
    LangAjout "CANAL ALLUME", "CHANNEL ON", "CANAL ACTIVO", "CANALE ACCESO", "CANAL ACESO"
    LangAjout "ORBITES", "ORBITS", "ORBITAS", "ORBITE", "ORBITAS"
    LangAjout "BILLE RENVOYEE", "BALL RETURNED", "BOLA DEVUELTA", "PALLA RESPINTA", "BOLA DEVOLVIDA"
    LangAjout "PORTE DEROBEE", "BACKDOOR", "PUERTA TRASERA", "BACKDOOR", "PORTA SECRETA"
    LangAjout "COMBO RAMPES", "RAMP COMBO", "COMBO RAMPAS", "COMBO RAMPE", "COMBO RAMPAS"
    LangAjout "DONNEES ENVOYEES", "DATA SENT", "DATOS ENVIADOS", "DATI INVIATI", "DADOS ENVIADOS"
    LangAjout "BORNE ARCADE", "ARCADE CABINET", "MAQUINA ARCADE", "CABINATO ARCADE", "MAQUINA ARCADE"
    LangAjout "VISEZ LE CPU", "SHOOT THE CPU", "APUNTA AL CPU", "MIRA LA CPU", "MIRE NA CPU"
    LangAjout "SUPER JACKPOT BLANC", "WHITE SUPER JACKPOT", "SUPER JACKPOT BLANCO", "SUPER JACKPOT BIANCO", "SUPER JACKPOT BRANCO"
    LangAjout "FIN ROOT ACCESS", "ROOT ACCESS OVER", "FIN ROOT ACCESS", "FINE ROOT ACCESS", "FIM ROOT ACCESS"
    LangAjout "TOTAL", "TOTAL", "TOTAL", "TOTALE", "TOTAL"
    LangAjout "MOT DE PASSE", "PASSWORD", "CONTRASENA", "PASSWORD", "SENHA"
    LangAjout "TELECHARGEMENT", "TRANSFER", "TRANSFERENCIA", "TRASFERIMENTO", "TRANSFERENCIA"
    LangAjout "TIREZ LES ORBITES", "SHOOT THE ORBITS", "TIRA A LAS ORBITAS", "TIRA ALLE ORBITE", "ACERTE AS ORBITAS"
    LangAjout "ENTREZ DANS LE SMARTPHONE", "ENTER THE SMARTPHONE", "ENTRA EN EL SMARTPHONE", "ENTRA NELLO SMARTPHONE", "ENTRE NO SMARTPHONE"
    LangAjout "CODE", "CODE", "CODIGO", "CODICE", "CODIGO"
    LangAjout "FAITES TOURNER LE SPINNER", "SPIN THE SPINNER", "GIRA EL SPINNER", "FAI GIRARE LO SPINNER", "GIRE O SPINNER"
    LangAjout "TIREZ LES RAMPES", "SHOOT THE RAMPS", "TIRA A LAS RAMPAS", "TIRA ALLE RAMPE", "ACERTE AS RAMPAS"
    LangAjout "VISEZ LA CIBLE GLITCH", "HIT THE GLITCH TARGET", "APUNTA AL GLITCH", "MIRA AL GLITCH", "MIRE NO GLITCH"
    LangAjout "TOUCHEZ LE VIRUS 3 FOIS", "HIT THE VIRUS 3 TIMES", "GOLPEA EL VIRUS 3 VECES", "COLPISCI IL VIRUS 3 VOLTE", "ACERTE O VIRUS 3 VEZES"
    LangAjout "POINTS X2 - VISEZ LE CPU", "POINTS X2 - SHOOT CPU", "PUNTOS X2 - APUNTA CPU", "PUNTI X2 - MIRA LA CPU", "PONTOS X2 - MIRE A CPU"
    LangAjout "TOUS LES TIRS : 250 000", "ALL SHOTS : 250 000", "TODOS LOS TIROS : 250 000", "TUTTI I TIRI : 250 000", "TODOS OS TIROS : 250 000"
    LangAjout "ORBITE GAUCHE", "LEFT ORBIT", "ORBITA IZQUIERDA", "ORBITA SINISTRA", "ORBITA ESQUERDA"
    LangAjout "ORBITE DROITE", "RIGHT ORBIT", "ORBITA DERECHA", "ORBITA DESTRA", "ORBITA DIREITA"
    LangAjout "SUIVANT", "NEXT", "SIGUIENTE", "PROSSIMO", "PROXIMO"
    LangAjout "SYSTEME OVERRIDE", "SYSTEM OVERRIDE", "SISTEMA OVERRIDE", "SISTEMA OVERRIDE", "SISTEMA OVERRIDE"
    LangAjout "REUSSI", "COMPLETE", "COMPLETADO", "COMPLETATO", "CONCLUIDO"
    LangAjout "TERMINE", "ENDED", "TERMINADO", "TERMINATO", "TERMINADO"
    LangAjout "PARE-FEU", "FIREWALL", "CORTAFUEGOS", "FIREWALL", "FIREWALL"
    LangAjout "BARRETTES RAM", "RAM STICKS", "MODULOS RAM", "BANCHI RAM", "MODULOS RAM"
    LangAjout "TEMPETE DE DONNEES", "DATA STORM", "TORMENTA DE DATOS", "TEMPESTA DI DATI", "TEMPESTADE DE DADOS"
    LangAjout "ESSAIM DE DRONES", "DRONE SWARM", "ENJAMBRE DE DRONES", "SCIAME DI DRONI", "ENXAME DE DRONES"
    LangAjout "NOYAU NEXACORE", "NEXACORE CORE", "NUCLEO NEXACORE", "NUCLEO NEXACORE", "NUCLEO NEXACORE"
    LangAjout "ESQUIVE !", "DODGE !", "ESQUIVA !", "SCHIVA !", "DESVIE !"
    LangAjout "FLIPS = CHANGE VOIE", "FLIPS = CHANGE LANE", "FLIPS = CAMBIA CARRIL", "FLIP = CAMBIA CORSIA", "FLIPS = MUDA PISTA"
    LangAjout "PAR OBSTACLE EVITE", "PER OBSTACLE DODGED", "POR OBSTACULO EVITADO", "PER OSTACOLO EVITATO", "POR OBSTACULO EVITADO"
    LangAjout "SYSTEME PIRATE !", "SYSTEM HACKED !", "SISTEMA HACKEADO !", "SISTEMA HACKERATO !", "SISTEMA HACKEADO !"
    LangAjout "SECTEUR", "SECTOR", "SECTOR", "SETTORE", "SETOR"
    LangAjout "VICTOIRE", "VICTORY", "VICTORIA", "VITTORIA", "VITORIA"
    LangAjout "GAIN", "WIN", "PREMIO", "PREMIO", "PREMIO"
    LangAjout "PARTIE", "GAME", "PARTIDA", "PARTITA", "PARTIDA"
    LangAjout "DERNIER SCORE", "LAST SCORE", "ULTIMA PUNTUACION", "ULTIMO PUNTEGGIO", "ULTIMA PONTUACAO"
    LangAjout "VERSION", "VERSION", "VERSION", "VERSIONE", "VERSAO"
    LangAjout "TABLE ORIGINALE", "ORIGINAL TABLE", "MESA ORIGINAL", "TAVOLO ORIGINALE", "MESA ORIGINAL"
    LangAjout "MISSIONS", "MISSIONS", "MISIONES", "MISSIONI", "MISSOES"
    LangAjout "MEILLEURS SCORES", "HIGH SCORES", "MEJORES PUNTUACIONES", "MIGLIORI PUNTEGGI", "MELHORES PONTUACOES"
    LangAjout "FREE PLAY", "FREE PLAY", "JUEGO LIBRE", "GIOCO LIBERO", "JOGO LIVRE"
    LangAjout "REGLAGES", "SETTINGS", "AJUSTES", "IMPOSTAZIONI", "AJUSTES"
    LangAjout "LANGUE", "LANGUAGE", "IDIOMA", "LINGUA", "IDIOMA"
    LangAjout "VOLUME GENERAL", "MASTER VOLUME", "VOLUMEN GENERAL", "VOLUME GENERALE", "VOLUME GERAL"
    LangAjout "VOLUME MUSIQUE", "MUSIC VOLUME", "VOLUMEN MUSICA", "VOLUME MUSICA", "VOLUME MUSICA"
    LangAjout "VOLUME EFFETS", "EFFECTS VOLUME", "VOLUMEN EFECTOS", "VOLUME EFFETTI", "VOLUME EFEITOS"
    LangAjout "VOLUME MECANIQUE", "MECHANICAL VOLUME", "VOLUMEN MECANICO", "VOLUME MECCANICA", "VOLUME MECANICO"
    LangAjout "VOLUME BILLE", "BALL ROLL VOLUME", "VOLUMEN BOLA", "VOLUME PALLA", "VOLUME BOLA"
    LangAjout "VOLUME BILLE PERDUE", "BALL LOST VOLUME", "VOLUMEN BOLA PERDIDA", "VOLUME PALLA PERSA", "VOLUME BOLA PERDIDA"
    LangAjout "LUMINOSITE DMD", "DMD BRIGHTNESS", "BRILLO DMD", "LUMINOSITA DMD", "BRILHO DMD"
    LangAjout "LUMINOSITE TABLE", "TABLE BRIGHTNESS", "BRILLO MESA", "LUMINOSITA TAVOLO", "BRILHO MESA"
    LangAjout "JOUETS DOF", "DOF TOYS", "JUGUETES DOF", "TOY DOF", "BRINQUEDOS DOF"
    LangAjout "RUBANS LED", "LED STRIPS", "TIRAS LED", "STRISCE LED", "FITAS LED"
    LangAjout "BILLES PAR PARTIE", "BALLS PER GAME", "BOLAS POR PARTIDA", "PALLE PER PARTITA", "BOLAS POR PARTIDA"
    LangAjout "AVERTISSEMENTS TILT", "TILT WARNINGS", "AVISOS DE TILT", "AVVISI TILT", "AVISOS DE TILT"
    LangAjout "CREDITS PAR PARTIE", "CREDITS PER GAME", "CREDITOS POR PARTIDA", "CREDITI PER PARTITA", "CREDITOS POR PARTIDA"
    LangAjout "REGLAGES D USINE", "FACTORY RESET", "VALORES DE FABRICA", "VALORI DI FABBRICA", "PADROES DE FABRICA"
    LangAjout "QUITTER SANS SAUVER", "EXIT WITHOUT SAVING", "SALIR SIN GUARDAR", "ESCI SENZA SALVARE", "SAIR SEM SALVAR"
    LangAjout "SAUVER ET REDEMARRER", "SAVE AND RESTART", "GUARDAR Y REINICIAR", "SALVA E RIAVVIA", "SALVAR E REINICIAR"
    LangAjout "FLIPPERS : CHOISIR", "FLIPPERS : SELECT", "FLIPPERS : ELEGIR", "FLIPPER : SCEGLI", "FLIPPERS : ESCOLHER"
    LangAjout "FLIPPERS : REGLER", "FLIPPERS : ADJUST", "FLIPPERS : AJUSTAR", "FLIPPER : REGOLA", "FLIPPERS : AJUSTAR"
    LangAjout "START : MODIFIER", "START : CHANGE", "START : CAMBIAR", "START : MODIFICA", "START : ALTERAR"
    LangAjout "START : VALIDER", "START : CONFIRM", "START : CONFIRMAR", "START : CONFERMA", "START : CONFIRMAR"
    LangAjout "START : OK", "START : OK", "START : OK", "START : OK", "START : OK"
    LangAjout "REDEMARRAGE", "RESTARTING", "REINICIANDO", "RIAVVIO", "REINICIANDO"
    LangAjout "REGLAGES SAUVES", "SETTINGS SAVED", "AJUSTES GUARDADOS", "IMPOSTAZIONI SALVATE", "AJUSTES SALVOS"
    LangAjout "REGLAGES RESTAURES", "DEFAULTS RESTORED", "VALORES RESTAURADOS", "VALORI RIPRISTINATI", "PADROES RESTAURADOS"
    LangAjout "ANNULE", "CANCELLED", "CANCELADO", "ANNULLATO", "CANCELADO"
    LangAjout "FLIPPER DROIT :|MISSION SUIVANTE|FLIPPER GAUCHE :|MISSION PRECEDENTE|START : JOUER", "RIGHT FLIPPER :|NEXT MISSION|LEFT FLIPPER :|PREVIOUS MISSION|START : PLAY", "FLIPPER DERECHO :|MISION SIGUIENTE|FLIPPER IZQUIERDO :|MISION ANTERIOR|START : JUGAR", "FLIPPER DESTRO :|MISSIONE SUCCESSIVA|FLIPPER SINISTRO :|MISSIONE PRECEDENTE|START : GIOCA", "FLIPPER DIREITO :|PROXIMA MISSAO|FLIPPER ESQUERDO :|MISSAO ANTERIOR|START : JOGAR"
    LangAjout "SKILL SHOT", "SKILL SHOT", "SKILL SHOT", "SKILL SHOT", "SKILL SHOT"
    LangAjout "AU LANCEMENT, UN|COULOIR R G B|CLIGNOTE. FLIPPERS|POUR LE CHOISIR.|DEDANS = 50 000", "ON LAUNCH, AN R G B|LANE FLASHES. USE|THE FLIPPERS TO|PICK IT.|IN IT = 50 000", "AL LANZAR, UN|CARRIL R G B|PARPADEA. FLIPPERS|PARA ELEGIRLO.|DENTRO = 50 000", "AL LANCIO UNA|CORSIA R G B|LAMPEGGIA. FLIPPER|PER SCEGLIERLA.|DENTRO = 50 000", "NO LANCAMENTO, UMA|PISTA R G B PISCA.|FLIPPERS PARA|ESCOLHE-LA.|DENTRO = 50 000"
    LangAjout "CANAUX RGB", "RGB CHANNELS", "CANALES RGB", "CANALI RGB", "CANAIS RGB"
    LangAjout "COULOIRS DU HAUT :|R G B = 5 000 CHACUN.|FLIPPERS = ROTATION.|R+G+B = BLANC :|BONUS +1 (MAX X5)", "TOP LANES :|R G B = 5 000 EACH.|FLIPPERS = ROTATE.|R+G+B = WHITE :|BONUS +1 (MAX X5)", "CARRILES DE ARRIBA :|R G B : 5 000 CADA.|FLIPPERS = ROTACION.|R+G+B = BLANCO :|BONUS +1 (MAX X5)", "CORSIE IN ALTO :|R G B = 5 000 L UNA.|FLIPPER = ROTAZIONE.|R+G+B = BIANCO :|BONUS +1 (MAX X5)", "PISTAS DE CIMA :|R G B = 5 000 CADA.|FLIPPERS = ROTACAO.|R+G+B = BRANCO :|BONUS +1 (MAX X5)"
    LangAjout "RAMPE LOOP RGB,|VISEE DU FLIPPER|DROIT : 20 000|ET ALLUME LE CANAL|RGB SUIVANT", "LOOP RGB RAMP, SHOT|FROM RIGHT FLIPPER :|20 000 AND LIGHTS|THE NEXT RGB|CHANNEL", "RAMPA LOOP RGB,|DESDE EL FLIPPER|DERECHO : 20 000|Y ENCIENDE EL CANAL|RGB SIGUIENTE", "RAMPA LOOP RGB,|DAL FLIPPER DESTRO :|20 000 E ACCENDE|IL CANALE RGB|SUCCESSIVO", "RAMPA LOOP RGB,|DO FLIPPER DIREITO :|20 000 E ACENDE|O PROXIMO CANAL|RGB"
    LangAjout "BUMPERS : 1 000.|3 000 SI LE CANAL|DE LEUR COULEUR|EST ALLUME|", "BUMPERS : 1 000.|3 000 IF THEIR|COLOUR CHANNEL|IS LIT|", "BUMPERS : 1 000.|3 000 SI EL CANAL|DE SU COLOR|ESTA ENCENDIDO|", "BUMPER : 1 000.|3 000 SE IL CANALE|DEL LORO COLORE|E ACCESO|", "BUMPERS : 1 000.|3 000 SE O CANAL|DA SUA COR|ESTIVER ACESO|"
    LangAjout "H-A-C-K", "H-A-C-K", "H-A-C-K", "H-A-C-K", "H-A-C-K"
    LangAjout "4 BARRETTES DE RAM :|5 000 CHACUNE.|LES 4 ABAISSEES|OUVRENT LE CPU|", "4 RAM STICKS :|5 000 EACH.|ALL 4 DOWN|OPEN THE CPU|", "4 MODULOS DE RAM :|5 000 CADA UNO.|LOS 4 ABATIDOS|ABREN EL CPU|", "4 BANCHI DI RAM :|5 000 L UNO.|TUTTI E 4 GIU|APRONO LA CPU|", "4 MODULOS DE RAM :|5 000 CADA.|OS 4 ABAIXADOS|ABREM A CPU|"
    LangAjout "NEON RUN", "NEON RUN", "NEON RUN", "NEON RUN", "NEON RUN"
    LangAjout "H-A-C-K COMPLET (HORS|MULTIBALL ET MODE) :|LE NEXACORE TOURNE.|MINI-JEU SUR LE DMD :|ESQUIVE AUX FLIPPERS", "FULL H-A-C-K (NOT IN|MULTIBALL OR MODE) :|THE NEXACORE TURNS.|DMD MINI-GAME :|DODGE WITH FLIPPERS", "H-A-C-K COMPLETO (SIN|MULTIBALL NI MODO) :|EL NEXACORE GIRA.|MINIJUEGO EN EL DMD :|ESQUIVA CON FLIPPERS", "H-A-C-K COMPLETO (NO|MULTIBALL NE MODO) :|IL NEXACORE GIRA.|MINIGIOCO SUL DMD :|SCHIVA COI FLIPPER", "H-A-C-K COMPLETO (SEM|MULTIBALL NEM MODO) :|O NEXACORE GIRA.|MINIJOGO NO DMD :|DESVIE COM FLIPPERS"
    LangAjout "PIRATAGE CPU", "CPU HACK", "HACKEO CPU", "HACK CPU", "HACK DA CPU"
    LangAjout "TROU DU CPU OUVERT :|50 000, PUIS +25 000|A CHAQUE FOIS.|LA BILLE EST|VERROUILLEE", "OPEN CPU HOLE :|50 000, THEN +25 000|EACH TIME.|THE BALL IS|LOCKED", "AGUJERO CPU ABIERTO:|50 000, LUEGO +25 000|CADA VEZ.|LA BOLA QUEDA|BLOQUEADA", "BUCA CPU APERTA :|50 000, POI +25 000|OGNI VOLTA.|LA PALLA VIENE|BLOCCATA", "BURACO CPU ABERTO :|50 000, APOS +25 000|CADA VEZ.|A BOLA FICA|TRAVADA"
    LangAjout "ROOT ACCESS", "ROOT ACCESS", "ROOT ACCESS", "ROOT ACCESS", "ROOT ACCESS"
    LangAjout "3 BILLES VERROUILLEES|= MULTIBALL 3 BILLES.|RAMPE = JACKPOT|LES 2 RAMPES : SUPER|JACKPOT AU CPU", "3 LOCKED BALLS|= 3-BALL MULTIBALL.|RAMP = JACKPOT|BOTH RAMPS : SUPER|JACKPOT AT THE CPU", "3 BOLAS BLOQUEADAS|= MULTIBALL 3 BOLAS.|RAMPA = JACKPOT|LAS 2 RAMPAS : SUPER|JACKPOT EN EL CPU", "3 PALLE BLOCCATE|= MULTIBALL 3 PALLE.|RAMPA = JACKPOT|LE 2 RAMPE : SUPER|JACKPOT ALLA CPU", "3 BOLAS TRAVADAS|= MULTIBALL 3 BOLAS.|RAMPA = JACKPOT|AS 2 RAMPAS : SUPER|JACKPOT NA CPU"
    LangAjout "EXTRA BALL ALLUMEE :|ELLE LA DONNE.|SINON : LANCE LE|MODE SUIVANT (30 S)|OU UN MYSTERE", "EXTRA BALL LIT :|IT GIVES IT.|OTHERWISE : STARTS|THE NEXT MODE (30 S)|OR A MYSTERY", "BOLA EXTRA ACTIVA :|LA ENTREGA.|SI NO : INICIA EL|MODO SIGUIENTE (30 S)|O UN MISTERIO", "EXTRA BALL ACCESA :|LA ASSEGNA.|ALTRIMENTI : AVVIA|IL MODO DOPO (30 S)|O UN MISTERO", "BOLA EXTRA ACESA :|ELE A ENTREGA.|SENAO : INICIA O|PROXIMO MODO (30 S)|OU UM MISTERIO"
    LangAjout "MODE 1 BOOT", "MODE 1 BOOT", "MODO 1 BOOT", "MODO 1 BOOT", "MODO 1 BOOT"
    LangAjout "LES DEUX ORBITES :|50 000 CHACUNE||REUSSI : +100 000|TEMPS : 30 S", "BOTH ORBITS :|50 000 EACH||DONE : +100 000|TIME : 30 S", "LAS DOS ORBITAS :|50 000 CADA UNA||LOGRADO : +100 000|TIEMPO : 30 S", "ENTRAMBE LE ORBITE :|50 000 L UNA||RIUSCITO : +100 000|TEMPO : 30 S", "AS DUAS ORBITAS :|50 000 CADA||CONCLUIDO : +100 000|TEMPO : 30 S"
    LangAjout "MODE 2 PHISHING", "MODE 2 PHISHING", "MODO 2 PHISHING", "MODO 2 PHISHING", "MODO 2 PHISHING"
    LangAjout "3 BILLES DANS LE|SMARTPHONE :|40 000 CHACUNE|REUSSI : +150 000|TEMPS : 30 S", "3 BALLS INTO THE|SMARTPHONE :|40 000 EACH|DONE : +150 000|TIME : 30 S", "3 BOLAS EN EL|SMARTPHONE :|40 000 CADA UNA|LOGRADO : +150 000|TIEMPO : 30 S", "3 PALLE NELLO|SMARTPHONE :|40 000 L UNA|RIUSCITO : +150 000|TEMPO : 30 S", "3 BOLAS NO|SMARTPHONE :|40 000 CADA|CONCLUIDO : +150 000|TEMPO : 30 S"
    LangAjout "MODE 3 : 4 TIRS DANS|L ORDRE AFFICHE|(ORBITES, RAMPES) :|50 000 CHACUN|REUSSI : +200 000", "MODE 3 : 4 SHOTS IN|THE ORDER SHOWN|(ORBITS, RAMPS) :|50 000 EACH|DONE : +200 000", "MODO 3 : 4 TIROS EN|EL ORDEN MOSTRADO|(ORBITAS, RAMPAS) :|50 000 CADA UNO|LOGRADO : +200 000", "MODO 3 : 4 TIRI|NELL ORDINE INDICATO|(ORBITE, RAMPE) :|50 000 L UNO|RIUSCITO : +200 000", "MODO 3 : 4 TIROS NA|ORDEM MOSTRADA|(ORBITAS, RAMPAS) :|50 000 CADA|CONCLUIDO : +200 000"
    LangAjout "BRUTE FORCE", "BRUTE FORCE", "BRUTE FORCE", "BRUTE FORCE", "BRUTE FORCE"
    LangAjout "MODE 4 : SPINNER|BRUTE FORCE :|2 000 PAR TOUR|60 TOURS : +150 000|TEMPS : 30 S", "MODE 4 : SPINNER|BRUTE FORCE :|2 000 PER SPIN|60 SPINS : +150 000|TIME : 30 S", "MODO 4 : SPINNER|BRUTE FORCE :|2 000 POR VUELTA|60 VUELTAS : +150 000|TIEMPO : 30 S", "MODO 4 : SPINNER|BRUTE FORCE :|2 000 PER GIRO|60 GIRI : +150 000|TEMPO : 30 S", "MODO 4 : SPINNER|BRUTE FORCE :|2 000 POR VOLTA|60 VOLTAS : +150 000|TEMPO : 30 S"
    LangAjout "MODE 5 : 4 RAMPES|UPLOAD OU DOWNLOAD :|75 000 CHACUNE|REUSSI : +250 000|TEMPS : 30 S", "MODE 5 : 4 RAMPS|UPLOAD OR DOWNLOAD :|75 000 EACH|DONE : +250 000|TIME : 30 S", "MODO 5 : 4 RAMPAS|UPLOAD O DOWNLOAD :|75 000 CADA UNA|LOGRADO : +250 000|TIEMPO : 30 S", "MODO 5 : 4 RAMPE|UPLOAD O DOWNLOAD :|75 000 L UNA|RIUSCITO : +250 000|TEMPO : 30 S", "MODO 5 : 4 RAMPAS|UPLOAD OU DOWNLOAD :|75 000 CADA|CONCLUIDO : +250 000|TEMPO : 30 S"
    LangAjout "RETRO GLITCH", "RETRO GLITCH", "RETRO GLITCH", "RETRO GLITCH", "RETRO GLITCH"
    LangAjout "MODE 6 : LE BOSS|VIRUS SORT. TOUCHE-|LE 3 FOIS : 50 000|CHACUNE. +150 000|PERDUE : A REJOUER", "MODE 6 : THE VIRUS|BOSS COMES OUT. HIT|IT 3 TIMES : 50 000|EACH. +150 000|LOST : PLAY AGAIN", "MODO 6 : SALE EL|JEFE VIRUS. GOLPEALO|3 VECES : 50 000|CADA UNA. +150 000|PERDIDO : REPETIR", "MODO 6 : ESCE IL|BOSS VIRUS. COLPISCI-|LO 3 VOLTE : 50 000|L UNA. +150 000|PERSO : DA RIFARE", "MODO 6 : O CHEFE|VIRUS SAI. ACERTE-O|3 VEZES : 50 000|CADA. +150 000|PERDIDO : REPETIR"
    LangAjout "OVERCLOCK", "OVERCLOCK", "OVERCLOCK", "OVERCLOCK", "OVERCLOCK"
    LangAjout "MODE 7 : TOUS LES|POINTS X2.|CPU = 200 000|VENTILATEUR AU MAX|TEMPS : 30 S", "MODE 7 : ALL|POINTS X2.|CPU = 200 000|FAN AT MAX|TIME : 30 S", "MODO 7 : TODOS LOS|PUNTOS X2.|CPU = 200 000|VENTILADOR AL MAXIMO|TIEMPO : 30 S", "MODO 7 : TUTTI I|PUNTI X2.|CPU = 200 000|VENTOLA AL MASSIMO|TEMPO : 30 S", "MODO 7 : TODOS OS|PONTOS X2.|CPU = 200 000|VENTOINHA NO MAXIMO|TEMPO : 30 S"
    LangAjout "OVERRIDE", "OVERRIDE", "OVERRIDE", "OVERRIDE", "OVERRIDE"
    LangAjout "APRES LES 7 MODES :|45 S, 6 TIRS (ORBITES|RAMPES, CPU, VIRUS) :|250 000 CHACUN|LES 6 : +1 000 000", "AFTER THE 7 MODES :|45 S, 6 SHOTS (ORBITS|RAMPS, CPU, VIRUS) :|250 000 EACH|ALL 6 : +1 000 000", "7 MODOS HECHOS : 45 S|6 TIROS (ORBITAS,|RAMPAS, CPU, VIRUS) :|250 000 CADA UNO|LOS 6 : +1 000 000", "DOPO I 7 MODI :|45 S, 6 TIRI (ORBITE|RAMPE, CPU, VIRUS) :|250 000 L UNO|I 6 : +1 000 000", "7 MODOS FEITOS : 45 S|6 TIROS (ORBITAS,|RAMPAS, CPU, VIRUS) :|250 000 CADA|OS 6 : +1 000 000"
    LangAjout "SMARTPHONE", "SMARTPHONE", "SMARTPHONE", "SMARTPHONE", "SMARTPHONE"
    LangAjout "CHAQUE BILLE = SMS,|LA 3E = APPEL.|ECRAN TACTILE R G B :|3 BILLES = 20 000|ET CARTOUCHE X2", "EACH BALL = SMS,|THE 3RD = A CALL.|R G B TOUCHSCREEN :|3 BALLS = 20 000|AND CARTRIDGE X2", "CADA BOLA = SMS,|LA 3A = LLAMADA.|PANTALLA TACTIL RGB:|3 BOLAS = 20 000|Y CARTUCHO X2", "OGNI PALLA = SMS,|LA 3A = CHIAMATA.|TOUCHSCREEN R G B :|3 PALLE = 20 000|E CARTUCCIA X2", "CADA BOLA = SMS,|A 3A = CHAMADA.|TELA TATIL R G B :|3 BOLAS = 20 000|E CARTUCHO X2"
    LangAjout "ORBITE : 2 000.|L AUTRE ORBITE EN|MOINS DE 3 S :|COMBO 15 000|ET SCORE X2", "ORBIT : 2 000.|THE OTHER ORBIT IN|UNDER 3 S :|COMBO 15 000|AND SCORE X2", "ORBITA : 2 000.|LA OTRA ORBITA EN|MENOS DE 3 S :|COMBO 15 000|Y SCORE X2", "ORBITA : 2 000.|L ALTRA ORBITA IN|MENO DI 3 S :|COMBO 15 000|E SCORE X2", "ORBITA : 2 000.|A OUTRA ORBITA EM|MENOS DE 3 S :|COMBO 15 000|E SCORE X2"
    LangAjout "RAMPES", "RAMPS", "RAMPAS", "RAMPE", "RAMPAS"
    LangAjout "UPLOAD / DOWNLOAD :|10 000.|L AUTRE RAMPE EN|MOINS DE 4 S :|COMBO 25 000", "UPLOAD / DOWNLOAD :|10 000.|THE OTHER RAMP IN|UNDER 4 S :|COMBO 25 000", "UPLOAD / DOWNLOAD :|10 000.|LA OTRA RAMPA EN|MENOS DE 4 S :|COMBO 25 000", "UPLOAD / DOWNLOAD :|10 000.|L ALTRA RAMPA IN|MENO DI 4 S :|COMBO 25 000", "UPLOAD / DOWNLOAD :|10 000.|A OUTRA RAMPA EM|MENOS DE 4 S :|COMBO 25 000"
    LangAjout "SERIE X3", "STREAK X3", "SERIE X3", "SERIE X3", "SERIE X3"
    LangAjout "3 BILLES D AFFILEE|BORNE OU SMARTPHONE|(MEME JOUET) :|250 000, SCORE X3|ET LE VIRUS SORT", "3 BALLS IN A ROW|CABINET OR SMARTPHONE|(SAME TOY) :|250 000, SCORE X3|AND VIRUS COMES OUT", "3 BOLAS SEGUIDAS|ARCADE O SMARTPHONE|(MISMO JUGUETE) :|250 000, SCORE X3|Y SALE EL VIRUS", "3 PALLE DI FILA|CABINATO O SMARTPHONE|(STESSO GIOCO) :|250 000, SCORE X3|ED ESCE IL VIRUS", "3 BOLAS SEGUIDAS|ARCADE OU SMARTPHONE|(MESMO BRINQUEDO) :|250 000, SCORE X3|E O VIRUS SAI"
    LangAjout "TRIPLE COMBO X4", "TRIPLE COMBO X4", "TRIPLE COMBO X4", "TRIPLO COMBO X4", "TRIPLO COMBO X4"
    LangAjout "UPLOAD + LOOP RGB +|DOWNLOAD EN MOINS|DE 10 S (ORDRE|LIBRE) :|SCORE X4", "UPLOAD + LOOP RGB +|DOWNLOAD IN UNDER|10 S (ANY|ORDER) :|SCORE X4", "UPLOAD + LOOP RGB +|DOWNLOAD EN MENOS|DE 10 S (ORDEN|LIBRE) :|SCORE X4", "UPLOAD + LOOP RGB +|DOWNLOAD IN MENO|DI 10 S (ORDINE|LIBERO) :|SCORE X4", "UPLOAD + LOOP RGB +|DOWNLOAD EM MENOS|DE 10 S (ORDEM|LIVRE) :|SCORE X4"
    LangAjout "SUPER COMBO X5", "SUPER COMBO X5", "SUPER COMBO X5", "SUPER COMBO X5", "SUPER COMBO X5"
    LangAjout "LES 2 ORBITES, LES 2|RAMPES ET LA LOOP|RGB EN MOINS DE 20 S|(ORDRE LIBRE) :|SCORE X5", "BOTH ORBITS, BOTH|RAMPS AND THE LOOP|RGB IN UNDER 20 S|(ANY ORDER) :|SCORE X5", "LAS 2 ORBITAS, LAS 2|RAMPAS Y EL LOOP|RGB EN MENOS DE 20 S|(ORDEN LIBRE) :|SCORE X5", "LE 2 ORBITE, LE 2|RAMPE E IL LOOP|RGB IN MENO DI 20 S|(ORDINE LIBERO) :|SCORE X5", "AS 2 ORBITAS, AS 2|RAMPAS E O LOOP|RGB EM MENOS DE 20 S|(ORDEM LIVRE) :|SCORE X5"
    LangAjout "MULTIPLICATEUR", "MULTIPLIER", "MULTIPLICADOR", "MOLTIPLICATORE", "MULTIPLICADOR"
    LangAjout "SCORE X2 A X5 :|TOUS LES POINTS|PENDANT 30 S. LE PLUS|FORT EST GARDE.|BILLE PERDUE = FIN", "SCORE X2 TO X5 :|ALL POINTS FOR|30 S. THE HIGHEST|ONE IS KEPT.|BALL LOST = END", "SCORE X2 A X5 :|TODOS LOS PUNTOS|DURANTE 30 S. SE|GUARDA EL MAYOR.|BOLA PERDIDA = FIN", "SCORE DA X2 A X5 :|TUTTI I PUNTI PER|30 S. SI TIENE IL|PIU ALTO.|PALLA PERSA = FINE", "SCORE X2 A X5 :|TODOS OS PONTOS|DURANTE 30 S. FICA|O MAIOR.|BOLA PERDIDA = FIM"
    LangAjout "BOSS VIRUS", "VIRUS BOSS", "JEFE VIRUS", "BOSS VIRUS", "CHEFE VIRUS"
    LangAjout "3 COMBOS OU UNE SERIE|X3 : LE VIRUS SORT|15 S. 3 COUPS AVANT|QU IL RENTRE : VIRUS|ELIMINE 500 000", "3 COMBOS OR A STREAK|X3 : THE VIRUS COMES|OUT FOR 15 S. 3 HITS|BEFORE IT HIDES :|VIRUS DOWN 500 000", "3 COMBOS O UNA SERIE|X3 : SALE EL VIRUS|15 S. 3 GOLPES ANTES|DE QUE ENTRE : VIRUS|ELIMINADO 500 000", "3 COMBO O UNA SERIE|X3 : ESCE IL VIRUS|15 S. 3 COLPI PRIMA|CHE RIENTRI : VIRUS|ELIMINATO 500 000", "3 COMBOS OU UMA SERIE|X3 : O VIRUS SAI|15 S. 3 ACERTOS ANTES|DE VOLTAR : VIRUS|ELIMINADO 500 000"
    LangAjout "PORTES DEROBEES", "BACKDOORS", "PUERTAS TRASERAS", "BACKDOOR", "PORTAS SECRETAS"
    LangAjout "POCHES A GAUCHE ET|A DROITE : 7 500.|LA BILLE REPART|SUR LE RAIL|LE PLUS PROCHE", "LEFT AND RIGHT|POCKETS : 7 500.|THE BALL LEAVES|ON THE NEAREST|RAIL", "BOLSILLOS IZQUIERDO|Y DERECHO : 7 500.|LA BOLA SALE|POR EL RIEL|MAS CERCANO", "BUCHE A SINISTRA E|A DESTRA : 7 500.|LA PALLA RIPARTE|SUL BINARIO|PIU VICINO", "BOLSOS ESQUERDO E|DIREITO : 7 500.|A BOLA SAI|PELO TRILHO|MAIS PROXIMO"
    LangAjout "KICKBACKS", "KICKBACKS", "KICKBACKS", "KICKBACKS", "KICKBACKS"
    LangAjout "ALLUMES A CHAQUE|BILLE : RENVOIENT LA|BILLE (10 000).|RALLUMES PAR|R+G+B = BLANC", "LIT ON EVERY|BALL : THEY SEND THE|BALL BACK (10 000).|RELIT BY|R+G+B = WHITE", "ENCENDIDOS EN CADA|BOLA : DEVUELVEN LA|BOLA (10 000).|REACTIVADOS CON|R+G+B = BLANCO", "ACCESI A OGNI|PALLA : RIMANDANO LA|PALLA (10 000).|RIACCESI CON|R+G+B = BIANCO", "ACESOS EM CADA|BOLA : DEVOLVEM A|BOLA (10 000).|REACESOS COM|R+G+B = BRANCO"
    LangAjout "SPINNERS", "SPINNERS", "SPINNERS", "SPINNER", "SPINNERS"
    LangAjout "TUNNELS USB ET|BRUTE FORCE :|100 PAR TOUR||", "USB AND BRUTE FORCE|TUNNELS :|100 PER SPIN||", "TUNELES USB Y|BRUTE FORCE :|100 POR VUELTA||", "TUNNEL USB E|BRUTE FORCE :|100 PER GIRO||", "TUNEIS USB E|BRUTE FORCE :|100 POR VOLTA||"
    LangAjout "BALL SAVE 10 S A|CHAQUE BILLE.|2E PIRATAGE DU CPU :|EXTRA BALL A PRENDRE|DANS LA CARTOUCHE", "BALL SAVE 10 S ON|EVERY BALL.|2ND CPU HACK :|EXTRA BALL TO GRAB|IN THE CARTRIDGE", "BALL SAVE 10 S EN|CADA BOLA.|2O HACKEO DEL CPU :|BOLA EXTRA PARA|COGER EN EL CARTUCHO", "BALL SAVE 10 S A|OGNI PALLA.|2O HACK DELLA CPU :|EXTRA BALL DA|PRENDERE IN CARTUCCIA", "BALL SAVE 10 S EM|CADA BOLA.|2O HACK DA CPU :|BOLA EXTRA PARA|PEGAR NO CARTUCHO"
    LangAjout "BONUS", "BONUS", "BONUS", "BONUS", "BONUS"
    LangAjout "FIN DE BILLE :|BONUS ACCUMULE X LE|MULTIPLICATEUR DE|BONUS (X1 A X5)|1 A 4 JOUEURS", "END OF BALL :|BONUS EARNED X THE|BONUS MULTIPLIER|(X1 TO X5)|1 TO 4 PLAYERS", "FIN DE BOLA :|BONUS ACUMULADO X EL|MULTIPLICADOR DE|BONUS (X1 A X5)|1 A 4 JUGADORES", "FINE PALLA :|BONUS ACCUMULATO X IL|MOLTIPLICATORE DI|BONUS (DA X1 A X5)|DA 1 A 4 GIOCATORI", "FIM DA BOLA :|BONUS ACUMULADO X O|MULTIPLICADOR DE|BONUS (X1 A X5)|1 A 4 JOGADORES"
End Sub
Sub LangMotsCharger()
    Dim l : l = ""
    l = l & "ENTREZ DANS LE SMARTPHONE|FAITES TOURNER LE SPINNER|POINTS X2 - VISEZ LE CPU|TOUCHEZ LE VIRUS 3 FOIS|TOUS LES TIRS : 250 000|VISEZ LA CIBLE GLITCH|SAUVER ET REDEMARRER|AVERTISSEMENTS TILT|FLIPS = CHANGE VOIE|INSEREZ DES CREDITS|QUITTER SANS SAUVER|SUPER JACKPOT BLANC|"
    l = l & "VOLUME BILLE PERDUE|CREDITS PAR PARTIE|ECRAN DEVERROUILLE|EXTRA BALL ALLUMEE|FLIPPERS : CHOISIR|PAR OBSTACLE EVITE|REGLAGES RESTAURES|TEMPETE DE DONNEES|APPUYEZ SUR START|BILLE VERROUILLEE|BILLES PAR PARTIE|FLIPPERS : REGLER|"
    l = l & "TIREZ LES ORBITES|ACCES CPU OUVERT|DONNEES ENVOYEES|ESSAIM DE DRONES|LUMINOSITE TABLE|MEILLEURS SCORES|REGLAGES D USINE|START : MODIFIER|SYSTEME OVERRIDE|SYSTEME PIRATE !|TIREZ LES RAMPES|VOLUME MECANIQUE|"
    l = l & "ESSAIE ENCORE !|FIN ROOT ACCESS|MODE 2 PHISHING|PORTES DEROBEES|REGLAGES SAUVES|START : VALIDER|TABLE ORIGINALE|TRIPLE COMBO X4|BILLE PERDUE !|BILLE RENVOYEE|LUMINOSITE DMD|MULTIPLICATEUR|"
    l = l & "NOYAU NEXACORE|SUPER COMBO X5|SYSTEME BLOQUE|TELECHARGEMENT|VOLUME GENERAL|VOLUME MUSIQUE|AVERTISSEMENT|BARRETTES RAM|DERNIER SCORE|FIN DE PARTIE|NE BOUGEZ PAS|ORBITE DROITE|"
    l = l & "ORBITE GAUCHE|PORTE DEROBEE|VIRUS ELIMINE|VOLUME EFFETS|ALERTE VIRUS|BALLE SAUVEE|BORNE ARCADE|CANAL ALLUME|COMBO RAMPES|CONNEXION...|MOT DE PASSE|PIRATAGE CPU|"
    l = l & "RETRO GLITCH|VIRUS TOUCHE|VISEZ LE CPU|VOLUME BILLE|BRUTE FORCE|CANAL ROUGE|DECONNEXION|MEME JOUEUR|MODE 1 BOOT|REDEMARRAGE|ROOT ACCESS|BOSS VIRUS|"
    l = l & "BOUCLE RGB|CANAL BLEU|CANAL VERT|CANAUX RGB|CONTINUE ?|EXTRA BALL|JOUETS DOF|POUR JOUER|RUBANS LED|SKILL SHOT|SMARTPHONE|START : OK|"
    l = l & "TOUCHEZ-LE|ATTENTION|CARTOUCHE|ESQUIVE !|FREE PLAY|KICKBACKS|OVERCLOCK|ENCORE !|MISSIONS|NEON RUN|OVERRIDE|PARE-FEU|"
    l = l & "PERDUE !|REGLAGES|SECONDES|SERIE X3|SPINNERS|VICTOIRE|CREDITS|H-A-C-K|ORBITES|REJOUEZ|SECTEUR|SUIVANT|"
    l = l & "TERMINE|VERSION|AJOUTE|ANNULE|BILLES|ENCORE|ESSAIE|JOUEUR|LANGUE|PARTIE|PIRATE|RAMPES|"
    l = l & "RECORD|REUSSI|TRIPLE|VERROU|BALLE|BILLE|BLANC|BONUS|CANAL|ECRAN|ROUGE|TOTAL|"
    l = l & "BLEU|CODE|FOIS|GAIN|VERT|"
    LangMots = Split(Left(l, Len(l) - 1), "|")
End Sub
' --- FIN LANGUES ---

'==============================================================================
' 10. MEILLEURS SCORES (4 places, sauvegardees par VPX)
'==============================================================================
Dim HSNom(5), HSScore(5)
Dim SaisieHS, JoueurHS, HSLettres(3), HSPos, HSRang
Const HSAlphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789 <"
SaisieHS = False

Sub ChargerHighScores()
    Dim i, v
    Dim noms, scores
    noms = Array("", "PIX", "NEX", "RGB", "CPU")
    scores = Array(0, 2000000, 1500000, 1000000, 500000)
    For i = 1 To 4
        v = LoadValue(cGameName, "HSNom" & i)
        If v = "" Then HSNom(i) = noms(i) Else HSNom(i) = v
        v = LoadValue(cGameName, "HSScore" & i)
        If v = "" Then HSScore(i) = scores(i) Else HSScore(i) = CDbl(v)
    Next
End Sub

Sub SauverHighScores()
    Dim i
    For i = 1 To 4
        SaveValue cGameName, "HSNom" & i, HSNom(i)
        SaveValue cGameName, "HSScore" & i, HSScore(i)
    Next
End Sub

' Cherche le prochain joueur qui entre au tableau des meilleurs scores
Sub HSSuivant()
    Dim i
    Do
        JoueurHS = JoueurHS + 1
        If JoueurHS > NbJoueurs Then
            SaisieHS = False
            SauverHighScores
            DebutAttract
            Exit Sub
        End If
        HSRang = 0
        For i = 4 To 1 Step -1
            If Score(JoueurHS) > HSScore(i) Then HSRang = i
        Next
    Loop While HSRang = 0
    ' saisie des initiales
    SaisieHS = True
    HSLettres(0) = 0 : HSLettres(1) = 0 : HSLettres(2) = 0
    HSPos = 0
    SonInterface "snd_extraball"
    AfficherSaisieHS
End Sub

Function HSTexte()
    Dim i, s
    s = ""
    For i = 0 To 2
        If i < HSPos Then
            s = s & Mid(HSAlphabet, HSLettres(i) + 1, 1)
        ElseIf i = HSPos Then
            s = s & Mid(HSAlphabet, HSLettres(i) + 1, 1)
        Else
            s = s & "-"                         ' v1.14 : les polices du DMD n'ont ni [ ] ni _
        End If
    Next
    HSTexte = s
End Function

Sub AfficherSaisieHS()
    DMDEcran "JOUEUR " & JoueurHS & " : RECORD", HSTexte()
End Sub

Sub ToucheHS(keycode)
    Dim n, lettre
    n = Len(HSAlphabet)
    If keycode = LeftFlipperKey Then
        HSLettres(HSPos) = (HSLettres(HSPos) + n - 1) Mod n
        SonInterface "snd_bip"
    ElseIf keycode = RightFlipperKey Then
        HSLettres(HSPos) = (HSLettres(HSPos) + 1) Mod n
        SonInterface "snd_bip"
    ElseIf keycode = StartGameKey Or keycode = PlungerKey Then
        lettre = Mid(HSAlphabet, HSLettres(HSPos) + 1, 1)
        If lettre = "<" Then
            ' effacer : revenir a la lettre precedente
            If HSPos > 0 Then HSPos = HSPos - 1
            HSLettres(HSPos) = 0
        Else
            HSPos = HSPos + 1
            SonInterface "snd_d_confirm"        ' v1.14 (Daniel) : confirm.mp3 a chaque initiale validee
            If HSPos > 2 Then
                EnregistrerHS
                Exit Sub
            End If
            HSLettres(HSPos) = HSLettres(HSPos - 1)
        End If
    End If
    AfficherSaisieHS
End Sub

Sub EnregistrerHS()
    Dim i, nom
    nom = ""
    For i = 0 To 2
        nom = nom & Mid(HSAlphabet, HSLettres(i) + 1, 1)
    Next
    For i = 4 To HSRang + 1 Step -1
        HSNom(i) = HSNom(i - 1)
        HSScore(i) = HSScore(i - 1)
    Next
    HSNom(HSRang) = nom
    HSScore(HSRang) = Score(JoueurHS)
    SaisieHS = False
    DMDEcran "RECORD " & HSRang, nom & " " & FormatScore(Score(JoueurHS))
    HSSuivant
End Sub

'==============================================================================
' 11. BANC D'ESSAI AUTOMATIQUE (developpement uniquement)
'   Actif seulement si VPX est lance avec :  -c1 autotest -c2 "<dossier>"
'   Lit <dossier>\autotest_scenarios.txt, une ligne par essai :
'       lot;type;x;y;vx*100;vy*100;duree_ms
'   Tous les essais d'un meme lot sont lances en meme temps (jusqu'a 8 billes).
'   type B = bille posee en (x,y) avec la vitesse (vx,vy) ; type P = tir du lanceur a fond.
'   Ecrit les trajectoires toutes les 20 ms dans <dossier>\autotest_journal.txt
'==============================================================================
Const ATMax = 8
Dim AutoTest, ATDossier, ATScen, ATLigne, ATLot, ATTicks, ATEtat, ATAttente, ATTampon, ATFso
Dim ATDuree, ATNb, ATTirLanceur, ATEnTransit
ATEnTransit = 0
Dim ATBalle(8), ATIdx(8)
AutoTest = False

Sub AutoTestInit()
    Dim p, f, i
    On Error Resume Next
    p = GetCustomParam(1)
    If Err.Number <> 0 Then
        Err.Clear
        Exit Sub
    End If
    On Error Goto 0
    If LCase(Trim(p)) <> "autotest" Then Exit Sub
    ATDossier = Trim(GetCustomParam(2))
    Set ATFso = CreateObject("Scripting.FileSystemObject")
    Set f = ATFso.OpenTextFile(ATDossier & "\autotest_scenarios.txt", 1)
    ATScen = Split(Replace(f.ReadAll, vbCr, ""), vbLf)
    f.Close
    Set f = ATFso.CreateTextFile(ATDossier & "\autotest_journal.txt", True)
    f.WriteLine "DEBUT;" & (UBound(ATScen) + 1)
    f.Close
    For i = 1 To ATMax
        Set ATBalle(i) = Nothing
    Next
    AutoTest = True
    FinAttract
    DMDEcran "BANC D'ESSAI", "AUTOMATIQUE"
    ATLigne = 0
    ATEtat = 0
    ATTampon = ""
    tmrAutoTest.Interval = 20
    tmrAutoTest.Enabled = True
End Sub

Sub ATEcrire(texte)
    Dim f
    Set f = ATFso.OpenTextFile(ATDossier & "\autotest_journal.txt", 8, True)
    f.Write texte
    f.Close
End Sub

' La bille qui arrive au drain est celle du lot la plus proche du drain
Sub AutoTestDrain(k)
    Dim i, meilleur, d, dmin
    meilleur = 0 : dmin = 1000000
    For i = 1 To ATMax
        If Not ATBalle(i) Is Nothing Then
            If Not BilleValide(ATBalle(i)) Then Set ATBalle(i) = Nothing     ' bille deja detruite (banc)
        End If
        If Not ATBalle(i) Is Nothing Then
            d = (ATBalle(i).X - k.X) ^ 2 + (ATBalle(i).Y - k.Y) ^ 2
            If d < dmin Then dmin = d : meilleur = i
        End If
    Next
    k.DestroyBall
    If meilleur > 0 Then
        ATTampon = ATTampon & ATIdx(meilleur) & ";DRAIN;" & ATTicks & vbCrLf
        Set ATBalle(meilleur) = Nothing
    End If
End Sub

' numero de la bille suivie la plus proche d'un point (relais des rampes, drain)
Function ATSlotProche(x, y)
    Dim i, d, dmin
    ATSlotProche = 0 : dmin = 1000000
    For i = 1 To ATMax
        If Not ATBalle(i) Is Nothing Then
            If Not BilleValide(ATBalle(i)) Then Set ATBalle(i) = Nothing
        End If
        If Not ATBalle(i) Is Nothing Then
            d = (ATBalle(i).X - x) ^ 2 + (ATBalle(i).Y - y) ^ 2
            If d < dmin Then dmin = d : ATSlotProche = i
        End If
    Next
End Function

Function ATActives()
    Dim i, n
    n = ATEnTransit
    For i = 1 To ATMax
        If Not ATBalle(i) Is Nothing Then n = n + 1
    Next
    ATActives = n
End Function

Sub tmrAutoTest_Timer()
    Dim c, i, lot
    Select Case ATEtat
        Case 0      ' demarrer un lot : toutes les lignes qui portent le meme numero de lot
            Do While ATLigne <= UBound(ATScen)
                If Trim(ATScen(ATLigne)) <> "" Then Exit Do
                ATLigne = ATLigne + 1
            Loop
            If ATLigne > UBound(ATScen) Then
                tmrAutoTest.Enabled = False
                ATEcrire "FIN" & vbCrLf
                DMDEcran "BANC D'ESSAI", "TERMINE"
                Exit Sub
            End If
            lot = Split(ATScen(ATLigne), ";")(0)
            ATNb = 0 : ATDuree = 0 : ATTirLanceur = False
            ATTampon = ""
            Do While ATLigne <= UBound(ATScen) And ATNb < ATMax
                If Trim(ATScen(ATLigne)) = "" Then Exit Do
                c = Split(ATScen(ATLigne), ";")
                If c(0) <> lot Then Exit Do
                ATNb = ATNb + 1
                ATIdx(ATNb) = ATLigne
                Set ATBalle(ATNb) = BallRelease.CreateSizedBall(25)
                If c(1) = "B" Or c(1) = "BD" Or c(1) = "BB" Then
                    If c(1) = "BD" Then                  ' v0.83 : essai avec les barrettes de RAM abaissees
                        DropH.IsDropped = True : DropA.IsDropped = True : DropC.IsDropped = True : DropK.IsDropped = True
                        Barrage.IsDropped = True : BarrageVisuel.TransZ = -60
                    ElseIf c(1) = "BB" Then              ' v0.83 : essai avec le barrage leve
                        Barrage.IsDropped = False : BarrageVisuel.TransZ = 0
                    End If
                    BallRelease.Kick 0, 0                ' libere la bille avant de la deplacer
                    ATBalle(ATNb).X = CLng(c(2))
                    ATBalle(ATNb).Y = CLng(c(3))
                    ATBalle(ATNb).Z = 25
                    If UBound(c) >= 7 Then ATBalle(ATNb).Z = CLng(c(7))     ' v0.92 : hauteur de depart (bille posee sur un rail)
                    ATBalle(ATNb).VelX = CLng(c(4)) / 100
                    ATBalle(ATNb).VelY = CLng(c(5)) / 100
                    ATBalle(ATNb).VelZ = 0
                ElseIf c(1) = "K" Then
                    BallRelease.Kick 0, CLng(c(4)) / 100   ' lancement automatique du multiball
                Else
                    BallRelease.Kick 180, 1              ' comme en jeu : la bille tombe sur la tirette
                    Plunger.PullBack
                    ATTirLanceur = True
                End If
                If CLng(c(6)) > ATDuree Then ATDuree = CLng(c(6))
                ATTampon = ATTampon & ATLigne & ";DEBUT;" & Mid(ATScen(ATLigne), Len(lot) + 2) & vbCrLf
                ATLigne = ATLigne + 1
            Loop
            ATTicks = 0
            DMDEcran "BANC D'ESSAI", "LOT " & lot
            ATEtat = 1
        Case 1      ' enregistrer les trajectoires
            ATTicks = ATTicks + 1
            If ATTirLanceur And ATTicks = 60 Then Plunger.Fire
            For i = 1 To ATNb
                If Not ATBalle(i) Is Nothing Then
                    ATTampon = ATTampon & ATIdx(i) & ";" & ATTicks & ";" & Round(ATBalle(i).X, 1) & ";" & Round(ATBalle(i).Y, 1) & ";" & _
                               Round(ATBalle(i).Z, 1) & ";" & Round(ATBalle(i).VelX, 2) & ";" & Round(ATBalle(i).VelY, 2) & vbCrLf
                End If
            Next
            If ATTicks * 20 >= ATDuree Or ATActives() = 0 Then
                ATEcrire ATTampon
                ATTampon = ""
                ATAttente = 0
                ATEtat = 2
            End If
        Case 2      ' renvoyer une bille restante par tick au drain, puis lot suivant
            ATAttente = ATAttente + 1
            For i = 1 To ATNb
                If ATAttente Mod 6 <> 1 Then Exit For          ' une bille toutes les 120 ms
                If Not ATBalle(i) Is Nothing Then
                    ATBalle(i).X = 448 : ATBalle(i).Y = 2110 : ATBalle(i).Z = 25
                    ATBalle(i).VelX = 0 : ATBalle(i).VelY = 3
                    Exit For
                End If
            Next
            If ATActives() = 0 Or ATAttente > 150 Then
                For i = 1 To ATNb
                    If Not ATBalle(i) Is Nothing Then ATTampon = ATTampon & ATIdx(i) & ";PERDUE" & vbCrLf
                    Set ATBalle(i) = Nothing
                Next
                If ATTampon <> "" Then ATEcrire ATTampon
                ATTampon = ""
                ATEtat = 0
            End If
    End Select
End Sub


'==============================================================================
'  PHYSIQUE ET SONS MECANIQUES - repris de la table d'exemple VPW
'  (VPin Workshop Example Resource Table, v1.6)
'  https://vpuniverse.com/files/file/7787-vpin-workshop-example-resource-table/
'
'  Credits (d'apres la table d'exemple) :
'    Flipper and physics corrections : nFozzy, Rothbauerw
'    Rubber dampeners                : nFozzy
'    Ramp rolling sounds             : nFozzy
'    Sound effects package           : Fleep
'    Rubberizer                      : iaakki
'    Table d'exemple                 : VPW (apophis, Wylte, iaakki, Sixtoe et al.)
'
'  Fichier genere par generateurs/importer_vpw.py : ne pas modifier a la main.
'  Adaptations : tableau global gBOT remplace par GetBalls (notre table cree et
'  detruit des billes) ; procedures liees a des objets absents retirees.
'==============================================================================

' Constantes attendues par le code VPW
Const BallSize = 50
Const BallMass = 1
Const tnob = 16         ' nombre maximum de billes suivies (multiball + relais des rampes)
Const lob = 0
Dim tablewidth : tablewidth = Table1.width
Dim tableheight : tableheight = Table1.height
Dim VolumeDial : VolumeDial = 0.8          ' volume des sons mecaniques (0 a 1)
Dim BallRollVolume : BallRollVolume = 0.5  ' volume du roulement de la bille
Dim RampRollVolume : RampRollVolume = 0.5  ' volume du roulement sur les rampes
Dim StagedFlippers : StagedFlippers = 0

' Fonctions et constantes que le code VPW attend de core.vbs (inutile sans ROM) :
' les evenements DOF de notre table sont envoyes par la procedure DOF du script principal.
Const DOFOff = 0, DOFOn = 1, DOFPulse = 2
Const DOFContactors = 1, DOFKnocker = 2, DOFChimes = 3, DOFBell = 4, DOFGear = 5
Const DOFShaker = 6, DOFFlippers = 7, DOFTargets = 8, DOFDropTargets = 9
Function SoundFX(Sound, Effect)
	SoundFX = Sound
End Function
Dim KnockerPosition : Set KnockerPosition = lShootAgain   ' son du knocker : bas de la table

'**********************************
' 	ZMAT: General Math Functions
'**********************************
' These get used throughout the script. 

Dim PI
PI = 4 * Atn(1)

Function dSin(degrees)
	dsin = Sin(degrees * Pi / 180)
End Function

Function dCos(degrees)
	dcos = Cos(degrees * Pi / 180)
End Function

Function Atn2(dy, dx)
	If dx > 0 Then
		Atn2 = Atn(dy / dx)
	ElseIf dx < 0 Then
		If dy = 0 Then
			Atn2 = pi
		Else
			Atn2 = Sgn(dy) * (pi - Atn(Abs(dy / dx)))
		End If
	ElseIf dx = 0 Then
		If dy = 0 Then
			Atn2 = 0
		Else
			Atn2 = Sgn(dy) * pi / 2
		End If
	End If
End Function

Function ArcCos(x)
	If x = 1 Then
		ArcCos = 0/180*PI
	ElseIf x = -1 Then
		ArcCos = 180/180*PI
	Else
		ArcCos = Atn(-x/Sqr(-x * x + 1)) + 2 * Atn(1)
	End If
End Function

Function max(a,b)
	If a > b Then
		max = a
	Else
		max = b
	End If
End Function

Function min(a,b)
	If a > b Then
		min = b
	Else
		min = a
	End If
End Function

' Used for drop targets
Function InRect(px,py,ax,ay,bx,by,cx,cy,dx,dy) 'Determines if a Points (px,py) is inside a 4 point polygon A-D in Clockwise/CCW order
	Dim AB, BC, CD, DA
	AB = (bx * py) - (by * px) - (ax * py) + (ay * px) + (ax * by) - (ay * bx)
	BC = (cx * py) - (cy * px) - (bx * py) + (by * px) + (bx * cy) - (by * cx)
	CD = (dx * py) - (dy * px) - (cx * py) + (cy * px) + (cx * dy) - (cy * dx)
	DA = (ax * py) - (ay * px) - (dx * py) + (dy * px) + (dx * ay) - (dy * ax)
	
	If (AB <= 0 And BC <= 0 And CD <= 0 And DA <= 0) Or (AB >= 0 And BC >= 0 And CD >= 0 And DA >= 0) Then
		InRect = True
	Else
		InRect = False
	End If
End Function

Function InRotRect(ballx,bally,px,py,angle,ax,ay,bx,by,cx,cy,dx,dy)
	Dim rax,ray,rbx,rby,rcx,rcy,rdx,rdy
	Dim rotxy
	rotxy = RotPoint(ax,ay,angle)
	rax = rotxy(0) + px
	ray = rotxy(1) + py
	rotxy = RotPoint(bx,by,angle)
	rbx = rotxy(0) + px
	rby = rotxy(1) + py
	rotxy = RotPoint(cx,cy,angle)
	rcx = rotxy(0) + px
	rcy = rotxy(1) + py
	rotxy = RotPoint(dx,dy,angle)
	rdx = rotxy(0) + px
	rdy = rotxy(1) + py
	
	InRotRect = InRect(ballx,bally,rax,ray,rbx,rby,rcx,rcy,rdx,rdy)
End Function

Function RotPoint(x,y,angle)
	Dim rx, ry
	rx = x * dCos(angle) - y * dSin(angle)
	ry = x * dSin(angle) + y * dCos(angle)
	RotPoint = Array(rx,ry)
End Function




'******************************************************
'	ZNFF:  FLIPPER CORRECTIONS by nFozzy
'******************************************************
'
' There are several steps for taking advantage of nFozzy's flipper solution.  At a high level we'll need the following:
'	1. flippers with specific physics settings
'	2. custom triggers for each flipper (TriggerLF, TriggerRF)
'	3. and, special scripting
'
' TriggerLF and RF should now be 27 vp units from the flippers. In addition, 3 degrees should be added to the end angle
' when creating these triggers.
'
' RF.ReProcessBalls Activeball and LF.ReProcessBalls Activeball must be added the flipper_collide subs.
'
' A common mistake is incorrect flipper length.  A 3-inch flipper with rubbers will be about 3.125 inches long.
' This translates to about 147 vp units.  Therefore, the flipper start radius + the flipper length + the flipper end
' radius should  equal approximately 147 vp units. Another common mistake is is that sometimes the right flipper
' angle was set with a large postive value (like 238 or something). It should be using negative value (like -122).
'
' The following settings are a solid starting point for various eras of pinballs.
' |                    | EM's           | late 70's to mid 80's | mid 80's to early 90's | mid 90's and later |
' | ------------------ | -------------- | --------------------- | ---------------------- | ------------------ |
' | Mass               | 1              | 1                     | 1                      | 1                  |
' | Strength           | 500-1000 (750) | 1400-1600 (1500)      | 2000-2600              | 3200-3300 (3250)   |
' | Elasticity         | 0.88           | 0.88                  | 0.88                   | 0.88               |
' | Elasticity Falloff | 0.15           | 0.15                  | 0.15                   | 0.15               |
' | Fricition          | 0.8-0.9        | 0.9                   | 0.9                    | 0.9                |
' | Return Strength    | 0.11           | 0.09                  | 0.07                   | 0.055              |
' | Coil Ramp Up       | 2.5            | 2.5                   | 2.5                    | 2.5                |
' | Scatter Angle      | 0              | 0                     | 0                      | 0                  |
' | EOS Torque         | 0.4            | 0.4                   | 0.375                  | 0.375              |
' | EOS Torque Angle   | 4              | 4                     | 6                      | 6                  |
'

'******************************************************
' Flippers Polarity (Select appropriate sub based on era)
'******************************************************

Dim LF : Set LF = New FlipperPolarity
Dim RF : Set RF = New FlipperPolarity

InitPolarity

'
''*******************************************
'' Late 70's to early 80's
'
'Sub InitPolarity()
'   dim x, a : a = Array(LF, RF)
'	for each x in a
'		x.AddPt "Ycoef", 0, RightFlipper.Y-65, 1 'disabled
'		x.AddPt "Ycoef", 1, RightFlipper.Y-11, 1
'		x.enabled = True
'		x.TimeDelay = 80
'		x.DebugOn=False ' prints some info in debugger
'
'
'        x.AddPt "Polarity", 0, 0, 0
'        x.AddPt "Polarity", 1, 0.05, - 2.7
'        x.AddPt "Polarity", 2, 0.16, - 2.7
'        x.AddPt "Polarity", 3, 0.22, - 0
'        x.AddPt "Polarity", 4, 0.25, - 0
'        x.AddPt "Polarity", 5, 0.3, - 1
'        x.AddPt "Polarity", 6, 0.4, - 2
'        x.AddPt "Polarity", 7, 0.5, - 2.7
'        x.AddPt "Polarity", 8, 0.65, - 1.8
'        x.AddPt "Polarity", 9, 0.75, - 0.5
'        x.AddPt "Polarity", 10, 0.81, - 0.5
'        x.AddPt "Polarity", 11, 0.88, 0
'        x.AddPt "Polarity", 12, 1.3, 0
'
'		x.AddPt "Velocity", 0, 0, 0.85
'		x.AddPt "Velocity", 1, 0.15, 0.85
'		x.AddPt "Velocity", 2, 0.2, 0.9
'		x.AddPt "Velocity", 3, 0.23, 0.95
'		x.AddPt "Velocity", 4, 0.41, 0.95
'		x.AddPt "Velocity", 5, 0.53, 0.95 '0.982
'		x.AddPt "Velocity", 6, 0.62, 1.0
'		x.AddPt "Velocity", 7, 0.702, 0.968
'		x.AddPt "Velocity", 8, 0.95,  0.968
'		x.AddPt "Velocity", 9, 1.03,  0.945
'		x.AddPt "Velocity", 10, 1.5,  0.945
'
'	Next
'
'	' SetObjects arguments: 1: name of object 2: flipper object: 3: Trigger object around flipper
'    LF.SetObjects "LF", LeftFlipper, TriggerLF
'    RF.SetObjects "RF", RightFlipper, TriggerRF
'End Sub
'
'
'
''*******************************************
'' Mid 80's
'
'Sub InitPolarity()
'   dim x, a : a = Array(LF, RF)
'	for each x in a
'		x.AddPt "Ycoef", 0, RightFlipper.Y-65, 1 'disabled
'		x.AddPt "Ycoef", 1, RightFlipper.Y-11, 1
'		x.enabled = True
'		x.TimeDelay = 80
'		x.DebugOn=False ' prints some info in debugger
'
'		x.AddPt "Polarity", 0, 0, 0
'		x.AddPt "Polarity", 1, 0.05, - 3.7
'		x.AddPt "Polarity", 2, 0.16, - 3.7
'		x.AddPt "Polarity", 3, 0.22, - 0
'		x.AddPt "Polarity", 4, 0.25, - 0
'		x.AddPt "Polarity", 5, 0.3, - 2
'		x.AddPt "Polarity", 6, 0.4, - 3
'		x.AddPt "Polarity", 7, 0.5, - 3.7
'		x.AddPt "Polarity", 8, 0.65, - 2.3
'		x.AddPt "Polarity", 9, 0.75, - 1.5
'		x.AddPt "Polarity", 10, 0.81, - 1
'		x.AddPt "Polarity", 11, 0.88, 0
'		x.AddPt "Polarity", 12, 1.3, 0
'
'		x.AddPt "Velocity", 0, 0, 0.85
'		x.AddPt "Velocity", 1, 0.15, 0.85
'		x.AddPt "Velocity", 2, 0.2, 0.9
'		x.AddPt "Velocity", 3, 0.23, 0.95
'		x.AddPt "Velocity", 4, 0.41, 0.95
'		x.AddPt "Velocity", 5, 0.53, 0.95 '0.982
'		x.AddPt "Velocity", 6, 0.62, 1.0
'		x.AddPt "Velocity", 7, 0.702, 0.968
'		x.AddPt "Velocity", 8, 0.95,  0.968
'		x.AddPt "Velocity", 9, 1.03,  0.945
'		x.AddPt "Velocity", 10, 1.5,  0.945
'
'	Next
'
'	' SetObjects arguments: 1: name of object 2: flipper object: 3: Trigger object around flipper
'    LF.SetObjects "LF", LeftFlipper, TriggerLF
'    RF.SetObjects "RF", RightFlipper, TriggerRF
'End Sub
'
''*******************************************
''  Late 80's early 90's
'
'Sub InitPolarity()
'	dim x, a : a = Array(LF, RF)
'	for each x in a
'		x.AddPt "Ycoef", 0, RightFlipper.Y-65, 1 'disabled
'		x.AddPt "Ycoef", 1, RightFlipper.Y-11, 1
'		x.enabled = True
'		x.TimeDelay = 60
'		x.DebugOn=False ' prints some info in debugger
'
'		x.AddPt "Polarity", 0, 0, 0
'		x.AddPt "Polarity", 1, 0.05, - 5
'		x.AddPt "Polarity", 2, 0.16, - 5
'		x.AddPt "Polarity", 3, 0.22, - 0
'		x.AddPt "Polarity", 4, 0.25, - 0
'		x.AddPt "Polarity", 5, 0.3, - 2
'		x.AddPt "Polarity", 6, 0.4, - 3
'		x.AddPt "Polarity", 7, 0.5, - 4.0
'		x.AddPt "Polarity", 8, 0.7, - 3.5
'		x.AddPt "Polarity", 9, 0.75, - 3.0
'		x.AddPt "Polarity", 10, 0.8, - 2.5
'		x.AddPt "Polarity", 11, 0.85, - 2.0
'		x.AddPt "Polarity", 12, 0.9, - 1.5
'		x.AddPt "Polarity", 13, 0.95, - 1.0
'		x.AddPt "Polarity", 14, 1, - 0.5
'		x.AddPt "Polarity", 15, 1.1, 0
'		x.AddPt "Polarity", 16, 1.3, 0
'
'		x.AddPt "Velocity", 0, 0, 0.85
'		x.AddPt "Velocity", 1, 0.15, 0.85
'		x.AddPt "Velocity", 2, 0.2, 0.9
'		x.AddPt "Velocity", 3, 0.23, 0.95
'		x.AddPt "Velocity", 4, 0.41, 0.95
'		x.AddPt "Velocity", 5, 0.53, 0.95 '0.982
'		x.AddPt "Velocity", 6, 0.62, 1.0
'		x.AddPt "Velocity", 7, 0.702, 0.968
'		x.AddPt "Velocity", 8, 0.95,  0.968
'		x.AddPt "Velocity", 9, 1.03,  0.945
'		x.AddPt "Velocity", 10, 1.5,  0.945

'	Next
'
'	' SetObjects arguments: 1: name of object 2: flipper object: 3: Trigger object around flipper
'	LF.SetObjects "LF", LeftFlipper, TriggerLF
'	RF.SetObjects "RF", RightFlipper, TriggerRF
'End Sub

'*******************************************
' Early 90's and after

Sub InitPolarity()
	Dim x, a
	a = Array(LF, RF)
	For Each x In a
		x.AddPt "Ycoef", 0, RightFlipper.Y-65, 1 'disabled
		x.AddPt "Ycoef", 1, RightFlipper.Y-11, 1
		x.enabled = True
		x.TimeDelay = 60
		x.DebugOn=False ' prints some info in debugger

		x.AddPt "Polarity", 0, 0, 0
		x.AddPt "Polarity", 1, 0.05, - 5.5
		x.AddPt "Polarity", 2, 0.16, - 5.5
		x.AddPt "Polarity", 3, 0.20, - 0.75
		x.AddPt "Polarity", 4, 0.25, - 1.25
		x.AddPt "Polarity", 5, 0.3, - 1.75
		x.AddPt "Polarity", 6, 0.4, - 3.5
		x.AddPt "Polarity", 7, 0.5, - 5.25
		x.AddPt "Polarity", 8, 0.7, - 4.0
		x.AddPt "Polarity", 9, 0.75, - 3.5
		x.AddPt "Polarity", 10, 0.8, - 3.0
		x.AddPt "Polarity", 11, 0.85, - 2.5
		x.AddPt "Polarity", 12, 0.9, - 2.0
		x.AddPt "Polarity", 13, 0.95, - 1.5
		x.AddPt "Polarity", 14, 1, - 1.0
		x.AddPt "Polarity", 15, 1.05, -0.5
		x.AddPt "Polarity", 16, 1.1, 0
		x.AddPt "Polarity", 17, 1.3, 0

		x.AddPt "Velocity", 0, 0, 0.85
		x.AddPt "Velocity", 1, 0.23, 0.85
		x.AddPt "Velocity", 2, 0.27, 1
		x.AddPt "Velocity", 3, 0.3, 1
		x.AddPt "Velocity", 4, 0.35, 1
		x.AddPt "Velocity", 5, 0.6, 1 '0.982
		x.AddPt "Velocity", 6, 0.62, 1.0
		x.AddPt "Velocity", 7, 0.702, 0.968
		x.AddPt "Velocity", 8, 0.95,  0.968
		x.AddPt "Velocity", 9, 1.03,  0.945
		x.AddPt "Velocity", 10, 1.5,  0.945

	Next
	
	' SetObjects arguments: 1: name of object 2: flipper object: 3: Trigger object around flipper
	LF.SetObjects "LF", LeftFlipper, TriggerLF
	RF.SetObjects "RF", RightFlipper, TriggerRF
End Sub

'******************************************************
'  FLIPPER CORRECTION FUNCTIONS
'******************************************************

' modified 2023 by nFozzy
' Removed need for 'endpoint' objects
' Added 'createvents' type thing for TriggerLF / TriggerRF triggers.
' Removed AddPt function which complicated setup imo
' made DebugOn do something (prints some stuff in debugger)
'   Otherwise it should function exactly the same as before\
' modified 2024 by rothbauerw
' Added Reprocessballs for flipper collisions (LF.Reprocessballs Activeball and RF.Reprocessballs Activeball must be added to the flipper collide subs
' Improved handling to remove correction for backhand shots when the flipper is raised

Class FlipperPolarity
	Public DebugOn, Enabled
	Private FlipAt		'Timer variable (IE 'flip at 723,530ms...)
	Public TimeDelay		'delay before trigger turns off and polarity is disabled
	Private Flipper, FlipperStart, FlipperEnd, FlipperEndY, LR, PartialFlipCoef, FlipStartAngle
	Private Balls(20), balldata(20)
	Private Name
	
	Dim PolarityIn, PolarityOut
	Dim VelocityIn, VelocityOut
	Dim YcoefIn, YcoefOut
	Public Sub Class_Initialize
		ReDim PolarityIn(0)
		ReDim PolarityOut(0)
		ReDim VelocityIn(0)
		ReDim VelocityOut(0)
		ReDim YcoefIn(0)
		ReDim YcoefOut(0)
		Enabled = True
		TimeDelay = 50
		LR = 1
		Dim x
		For x = 0 To UBound(balls)
			balls(x) = Empty
			Set Balldata(x) = new SpoofBall
		Next
	End Sub
	
	Public Sub SetObjects(aName, aFlipper, aTrigger)
		
		If TypeName(aName) <> "String" Then MsgBox "FlipperPolarity: .SetObjects error: first argument must be a String (And name of Object). Found:" & TypeName(aName) End If
		If TypeName(aFlipper) <> "Flipper" Then MsgBox "FlipperPolarity: .SetObjects error: Second argument must be a flipper. Found:" & TypeName(aFlipper) End If
		If TypeName(aTrigger) <> "Trigger" Then MsgBox "FlipperPolarity: .SetObjects error: third argument must be a trigger. Found:" & TypeName(aTrigger) End If
		If aFlipper.EndAngle > aFlipper.StartAngle Then LR = -1 Else LR = 1 End If
		Name = aName
		Set Flipper = aFlipper
		FlipperStart = aFlipper.x
		FlipperEnd = Flipper.Length * Sin((Flipper.StartAngle / 57.295779513082320876798154814105)) + Flipper.X ' big floats for degree to rad conversion
		FlipperEndY = Flipper.Length * Cos(Flipper.StartAngle / 57.295779513082320876798154814105)*-1 + Flipper.Y
		
		Dim str
		str = "Sub " & aTrigger.name & "_Hit() : " & aName & ".AddBall ActiveBall : End Sub'"
		ExecuteGlobal(str)
		str = "Sub " & aTrigger.name & "_UnHit() : " & aName & ".PolarityCorrect ActiveBall : End Sub'"
		ExecuteGlobal(str)
		
	End Sub
	
	' Legacy: just no op
	Public Property Let EndPoint(aInput)
		
	End Property
	
	Public Sub AddPt(aChooseArray, aIDX, aX, aY) 'Index #, X position, (in) y Position (out)
		Select Case aChooseArray
			Case "Polarity"
				ShuffleArrays PolarityIn, PolarityOut, 1
				PolarityIn(aIDX) = aX
				PolarityOut(aIDX) = aY
				ShuffleArrays PolarityIn, PolarityOut, 0
			Case "Velocity"
				ShuffleArrays VelocityIn, VelocityOut, 1
				VelocityIn(aIDX) = aX
				VelocityOut(aIDX) = aY
				ShuffleArrays VelocityIn, VelocityOut, 0
			Case "Ycoef"
				ShuffleArrays YcoefIn, YcoefOut, 1
				YcoefIn(aIDX) = aX
				YcoefOut(aIDX) = aY
				ShuffleArrays YcoefIn, YcoefOut, 0
		End Select
	End Sub
	
	' [RGB OVERRIDE] notre table detruit des billes (drain, relais des rampes) : une bille
	' memorisee qui n'existe plus provoquerait "Classe non enregistree". On l'oublie.
	Private Sub Purge()
		Dim x, t
		On Error Resume Next
		For x = 0 To UBound(balls)
			If Not IsEmpty(balls(x)) Then
				t = balls(x).ID
				If Err.Number <> 0 Then
					Err.Clear
					balls(x) = Empty
					balldata(x).Reset
				End If
			End If
		Next
	End Sub

	Public Sub AddBall(aBall)
		Dim x
		For x = 0 To UBound(balls)
			If IsEmpty(balls(x)) Then
				Set balls(x) = aBall
				Exit Sub
			End If
		Next
	End Sub
	
	Private Sub RemoveBall(aBall)
		Purge
		Dim x
		For x = 0 To UBound(balls)
			If TypeName(balls(x) ) = "IBall" Then
				If aBall.ID = Balls(x).ID Then
					balls(x) = Empty
					Balldata(x).Reset
				End If
			End If
		Next
	End Sub
	
	Public Sub Fire()
		Purge
		Flipper.RotateToEnd
		processballs
	End Sub
	
	Public Property Get Pos 'returns % position a ball. For debug stuff.
		Dim x
		For x = 0 To UBound(balls)
			If Not IsEmpty(balls(x)) Then
				pos = pSlope(Balls(x).x, FlipperStart, 0, FlipperEnd, 1)
			End If
		Next
	End Property
	
	Public Sub ProcessBalls() 'save data of balls in flipper range
		Purge
		FlipAt = GameTime
		Dim x
		For x = 0 To UBound(balls)
			If Not IsEmpty(balls(x)) Then
				balldata(x).Data = balls(x)
			End If
		Next
		FlipStartAngle = Flipper.currentangle
		PartialFlipCoef = ((Flipper.StartAngle - Flipper.CurrentAngle) / (Flipper.StartAngle - Flipper.EndAngle))
		PartialFlipCoef = abs(PartialFlipCoef-1)
	End Sub

	Public Sub ReProcessBalls(aBall) 'save data of balls in flipper range
		Purge
		If FlipperOn() Then
			Dim x
			For x = 0 To UBound(balls)
				If Not IsEmpty(balls(x)) Then
					if balls(x).ID = aBall.ID Then
						If isempty(balldata(x).ID) Then
							balldata(x).Data = balls(x)
						End If
					End If
				End If
			Next
		End If
	End Sub

	'Timer shutoff for polaritycorrect
	Private Function FlipperOn()
		If GameTime < FlipAt+TimeDelay Then
			FlipperOn = True
		End If
	End Function
	
	Public Sub PolarityCorrect(aBall)
		If FlipperOn() Then
			Dim tmp, BallPos, x, IDX, Ycoef, BalltoFlip, BalltoBase, NoCorrection, checkHit
			Ycoef = 1
			
			'y safety Exit
			If aBall.VelY > -8 Then 'ball going down
				RemoveBall aBall
				Exit Sub
			End If
			
			'Find balldata. BallPos = % on Flipper
			For x = 0 To UBound(Balls)
				If aBall.id = BallData(x).id And Not IsEmpty(BallData(x).id) Then
					idx = x
					BallPos = PSlope(BallData(x).x, FlipperStart, 0, FlipperEnd, 1)
					BalltoFlip = DistanceFromFlipperAngle(BallData(x).x, BallData(x).y, Flipper, FlipStartAngle)
					If ballpos > 0.65 Then  Ycoef = LinearEnvelope(BallData(x).Y, YcoefIn, YcoefOut)								'find safety coefficient 'ycoef' data
				End If
			Next
			
			If BallPos = 0 Then 'no ball data meaning the ball is entering and exiting pretty close to the same position, use current values.
				BallPos = PSlope(aBall.x, FlipperStart, 0, FlipperEnd, 1)
				If ballpos > 0.65 Then  Ycoef = LinearEnvelope(aBall.Y, YcoefIn, YcoefOut)												'find safety coefficient 'ycoef' data
				NoCorrection = 1
			Else
				checkHit = 50 + (20 * BallPos) 

				If BalltoFlip > checkHit or (PartialFlipCoef < 0.5 and BallPos > 0.22) Then
					NoCorrection = 1
				Else
					NoCorrection = 0
				End If
			End If
			
			'Velocity correction
			If Not IsEmpty(VelocityIn(0) ) Then
				Dim VelCoef
				VelCoef = LinearEnvelope(BallPos, VelocityIn, VelocityOut)
				
				'If partialflipcoef < 1 Then VelCoef = PSlope(partialflipcoef, 0, 1, 1, VelCoef)
				
				If Enabled Then aBall.Velx = aBall.Velx*VelCoef
				If Enabled Then aBall.Vely = aBall.Vely*VelCoef
			End If
			
			'Polarity Correction (optional now)
			If Not IsEmpty(PolarityIn(0) ) Then
				Dim AddX
				AddX = LinearEnvelope(BallPos, PolarityIn, PolarityOut) * LR
				
				If Enabled and NoCorrection = 0 Then aBall.VelX = aBall.VelX + 1 * (AddX*ycoef*PartialFlipcoef*VelCoef)
			End If
			If DebugOn Then debug.print "PolarityCorrect" & " " & Name & " @ " & GameTime & " " & Round(BallPos*100) & "%" & " AddX:" & Round(AddX,2) & " Vel%:" & Round(VelCoef*100)
		End If
		RemoveBall aBall
	End Sub
End Class

'******************************************************
'  FLIPPER POLARITY AND RUBBER DAMPENER SUPPORTING FUNCTIONS
'******************************************************

' Used for flipper correction and rubber dampeners
Sub ShuffleArray(ByRef aArray, byVal offset) 'shuffle 1d array
	Dim x, aCount
	aCount = 0
	ReDim a(UBound(aArray) )
	For x = 0 To UBound(aArray)		'Shuffle objects in a temp array
		If Not IsEmpty(aArray(x) ) Then
			If IsObject(aArray(x)) Then
				Set a(aCount) = aArray(x)
			Else
				a(aCount) = aArray(x)
			End If
			aCount = aCount + 1
		End If
	Next
	If offset < 0 Then offset = 0
	ReDim aArray(aCount-1+offset)		'Resize original array
	For x = 0 To aCount-1				'set objects back into original array
		If IsObject(a(x)) Then
			Set aArray(x) = a(x)
		Else
			aArray(x) = a(x)
		End If
	Next
End Sub

' Used for flipper correction and rubber dampeners
Sub ShuffleArrays(aArray1, aArray2, offset)
	ShuffleArray aArray1, offset
	ShuffleArray aArray2, offset
End Sub

' Used for flipper correction, rubber dampeners, and drop targets
Function BallSpeed(ball) 'Calculates the ball speed
	BallSpeed = Sqr(ball.VelX^2 + ball.VelY^2 + ball.VelZ^2)
End Function

' Used for flipper correction and rubber dampeners
Function PSlope(Input, X1, Y1, X2, Y2)		'Set up line via two points, no clamping. Input X, output Y
	Dim x, y, b, m
	x = input
	m = (Y2 - Y1) / (X2 - X1)
	b = Y2 - m*X2
	Y = M*x+b
	PSlope = Y
End Function

' Used for flipper correction
Class spoofball
	Public X, Y, Z, VelX, VelY, VelZ, ID, Mass, Radius
	Public Property Let Data(aBall)
		With aBall
			x = .x
			y = .y
			z = .z
			velx = .velx
			vely = .vely
			velz = .velz
			id = .ID
			mass = .mass
			radius = .radius
		End With
	End Property
	Public Sub Reset()
		x = Empty
		y = Empty
		z = Empty
		velx = Empty
		vely = Empty
		velz = Empty
		id = Empty
		mass = Empty
		radius = Empty
	End Sub
End Class

' Used for flipper correction and rubber dampeners
Function LinearEnvelope(xInput, xKeyFrame, yLvl)
	Dim y 'Y output
	Dim L 'Line
	'find active line
	Dim ii
	For ii = 1 To UBound(xKeyFrame)
		If xInput <= xKeyFrame(ii) Then
			L = ii
			Exit For
		End If
	Next
	If xInput > xKeyFrame(UBound(xKeyFrame) ) Then L = UBound(xKeyFrame)		'catch line overrun
	Y = pSlope(xInput, xKeyFrame(L-1), yLvl(L-1), xKeyFrame(L), yLvl(L) )
	
	If xInput <= xKeyFrame(LBound(xKeyFrame) ) Then Y = yLvl(LBound(xKeyFrame) )		 'Clamp lower
	If xInput >= xKeyFrame(UBound(xKeyFrame) ) Then Y = yLvl(UBound(xKeyFrame) )		'Clamp upper
	
	LinearEnvelope = Y
End Function

'******************************************************
'  FLIPPER TRICKS
'******************************************************
' To add the flipper tricks you must
'	 - Include a call to FlipperCradleCollision from within OnBallBallCollision subroutine
'	 - Include a call the CheckLiveCatch from the LeftFlipper_Collide and RightFlipper_Collide subroutines
'	 - Include FlipperActivate and FlipperDeactivate in the Flipper solenoid subs

RightFlipper.timerinterval = 1
Rightflipper.timerenabled = True

Sub RightFlipper_timer()
	FlipperTricks LeftFlipper, LFPress, LFCount, LFEndAngle, LFState
	FlipperTricks RightFlipper, RFPress, RFCount, RFEndAngle, RFState
	FlipperNudge RightFlipper, RFEndAngle, RFEOSNudge, LeftFlipper, LFEndAngle
	FlipperNudge LeftFlipper, LFEndAngle, LFEOSNudge,  RightFlipper, RFEndAngle
End Sub

Dim LFEOSNudge, RFEOSNudge

Sub FlipperNudge(Flipper1, Endangle1, EOSNudge1, Flipper2, EndAngle2)
	Dim gBOT : gBOT = GetBalls
	Dim b
	'   Dim BOT
	'   BOT = GetBalls
	
	If Flipper1.currentangle = Endangle1 And EOSNudge1 <> 1 Then
		EOSNudge1 = 1
		'   debug.print Flipper1.currentangle &" = "& Endangle1 &"--"& Flipper2.currentangle &" = "& EndAngle2
		If Flipper2.currentangle = EndAngle2 Then
			For b = 0 To UBound(gBOT)
				If FlipperTrigger(gBOT(b).x, gBOT(b).y, Flipper1) Then
					'Debug.Print "ball in flip1. exit"
					Exit Sub
				End If
			Next
			For b = 0 To UBound(gBOT)
				If FlipperTrigger(gBOT(b).x, gBOT(b).y, Flipper2) Then
					gBOT(b).velx = gBOT(b).velx / 1.3
					gBOT(b).vely = gBOT(b).vely - 0.5
				End If
			Next
		End If
	Else
		If Abs(Flipper1.currentangle) > Abs(EndAngle1) + 30 Then EOSNudge1 = 0
	End If
End Sub


Dim FCCDamping: FCCDamping = 0.4

Sub FlipperCradleCollision(ball1, ball2, velocity)
	if velocity < 0.7 then exit sub		'filter out gentle collisions
    Dim DoDamping, coef
    DoDamping = false
    'Check left flipper
    If LeftFlipper.currentangle = LFEndAngle Then
		If FlipperTrigger(ball1.x, ball1.y, LeftFlipper) OR FlipperTrigger(ball2.x, ball2.y, LeftFlipper) Then DoDamping = true
    End If
    'Check right flipper
    If RightFlipper.currentangle = RFEndAngle Then
		If FlipperTrigger(ball1.x, ball1.y, RightFlipper) OR FlipperTrigger(ball2.x, ball2.y, RightFlipper) Then DoDamping = true
    End If
    If DoDamping Then
		coef = FCCDamping
        ball1.velx = ball1.velx * coef: ball1.vely = ball1.vely * coef: ball1.velz = ball1.velz * coef
        ball2.velx = ball2.velx * coef: ball2.vely = ball2.vely * coef: ball2.velz = ball2.velz * coef
    End If
End Sub
	




'*************************************************
'  Check ball distance from Flipper for Rem
'*************************************************

Function Distance(ax,ay,bx,by)
	Distance = Sqr((ax - bx) ^ 2 + (ay - by) ^ 2)
End Function

Function DistancePL(px,py,ax,ay,bx,by) 'Distance between a point and a line where point Is px,py
	DistancePL = Abs((by - ay) * px - (bx - ax) * py + bx * ay - by * ax) / Distance(ax,ay,bx,by)
End Function

Function Radians(Degrees)
	Radians = Degrees * PI / 180
End Function

Function AnglePP(ax,ay,bx,by)
	AnglePP = Atn2((by - ay),(bx - ax)) * 180 / PI
End Function

Function DistanceFromFlipper(ballx, bally, Flipper)
	DistanceFromFlipper = DistancePL(ballx, bally, Flipper.x, Flipper.y, Cos(Radians(Flipper.currentangle + 90)) + Flipper.x, Sin(Radians(Flipper.currentangle + 90)) + Flipper.y)
End Function

Function DistanceFromFlipperAngle(ballx, bally, Flipper, Angle)
	DistanceFromFlipperAngle = DistancePL(ballx, bally, Flipper.x, Flipper.y, Cos(Radians(Angle + 90)) + Flipper.x, Sin(Radians(angle + 90)) + Flipper.y)
End Function

Function FlipperTrigger(ballx, bally, Flipper)
	Dim DiffAngle
	DiffAngle = Abs(Flipper.currentangle - AnglePP(Flipper.x, Flipper.y, ballx, bally) - 90)
	If DiffAngle > 180 Then DiffAngle = DiffAngle - 360
	
	If DistanceFromFlipper(ballx,bally,Flipper) < 48 And DiffAngle <= 90 And Distance(ballx,bally,Flipper.x,Flipper.y) < Flipper.Length Then
		FlipperTrigger = True
	Else
		FlipperTrigger = False
	End If
End Function

'*************************************************
'  End - Check ball distance from Flipper for Rem
'*************************************************

Dim LFPress, RFPress, LFCount, RFCount
Dim LFState, RFState
Dim EOST, EOSA,Frampup, FElasticity,FReturn
Dim RFEndAngle, LFEndAngle

Const FlipperCoilRampupMode = 0 '0 = fast, 1 = medium, 2 = slow (tap passes should work)

LFState = 1
RFState = 1
EOST = leftflipper.eostorque
EOSA = leftflipper.eostorqueangle
Frampup = LeftFlipper.rampup
FElasticity = LeftFlipper.elasticity
FReturn = LeftFlipper.return
'Const EOSTnew = 1.5 'EM's to late 80's - new recommendation by rothbauerw (previously 1)
Const EOSTnew = 1.2 '90's and later - new recommendation by rothbauerw (previously 0.8)
Const EOSAnew = 1
Const EOSRampup = 0
Dim SOSRampup
Select Case FlipperCoilRampupMode
	Case 0
		SOSRampup = 2.5
	Case 1
		SOSRampup = 6
	Case 2
		SOSRampup = 8.5
End Select

Const LiveCatch = 16
Const LiveElasticity = 0.45
Const SOSEM = 0.815
'   Const EOSReturn = 0.055  'EM's
'   Const EOSReturn = 0.045  'late 70's to mid 80's
Const EOSReturn = 0.035  'mid 80's to early 90's
'   Const EOSReturn = 0.025  'mid 90's and later

LFEndAngle = Leftflipper.endangle
RFEndAngle = RightFlipper.endangle

Sub FlipperActivate(Flipper, FlipperPress)
	FlipperPress = 1
	Flipper.Elasticity = FElasticity
	
	Flipper.eostorque = EOST
	Flipper.eostorqueangle = EOSA
End Sub

Sub FlipperDeactivate(Flipper, FlipperPress)
	Dim gBOT : gBOT = GetBalls
	FlipperPress = 0
	Flipper.eostorqueangle = EOSA
	Flipper.eostorque = EOST * EOSReturn / FReturn
	
	If Abs(Flipper.currentangle) <= Abs(Flipper.endangle) + 0.1 Then
		Dim b', BOT
		'		BOT = GetBalls
		
		For b = 0 To UBound(gBOT)
			If Distance(gBOT(b).x, gBOT(b).y, Flipper.x, Flipper.y) < 55 Then 'check for cradle
				If gBOT(b).vely >= - 0.4 Then gBOT(b).vely =  - 0.4
			End If
		Next
	End If
End Sub

Sub FlipperTricks (Flipper, FlipperPress, FCount, FEndAngle, FState)
	Dim Dir
	Dir = Flipper.startangle / Abs(Flipper.startangle) '-1 for Right Flipper
	
	If Abs(Flipper.currentangle) > Abs(Flipper.startangle) - 0.05 Then
		If FState <> 1 Then
			Flipper.rampup = SOSRampup
			Flipper.endangle = FEndAngle - 3 * Dir
			Flipper.Elasticity = FElasticity * SOSEM
			FCount = 0
			FState = 1
		End If
	ElseIf Abs(Flipper.currentangle) <= Abs(Flipper.endangle) And FlipperPress = 1 Then
		If FCount = 0 Then FCount = GameTime
		
		If FState <> 2 Then
			Flipper.eostorqueangle = EOSAnew
			Flipper.eostorque = EOSTnew
			Flipper.rampup = EOSRampup
			Flipper.endangle = FEndAngle
			FState = 2
		End If
	ElseIf Abs(Flipper.currentangle) > Abs(Flipper.endangle) + 0.01 And FlipperPress = 1 Then
		If FState <> 3 Then
			Flipper.eostorque = EOST
			Flipper.eostorqueangle = EOSA
			Flipper.rampup = Frampup
			Flipper.Elasticity = FElasticity
			FState = 3
		End If
	End If
End Sub

Const LiveDistanceMin = 5  'minimum distance In vp units from flipper base live catch dampening will occur
Const LiveDistanceMax = 114 'maximum distance in vp units from flipper base live catch dampening will occur (tip protection)
Const BaseDampen = 0.55

Sub CheckLiveCatch(ball, Flipper, FCount, parm) 'Experimental new live catch
    Dim Dir, LiveDist
    Dir = Flipper.startangle / Abs(Flipper.startangle)    '-1 for Right Flipper
    Dim LiveCatchBounce   'If live catch is not perfect, it won't freeze ball totally
    Dim CatchTime
    CatchTime = GameTime - FCount
    LiveDist = Abs(Flipper.x - ball.x)

    If CatchTime <= LiveCatch And parm > 3 And LiveDist > LiveDistanceMin And LiveDist < LiveDistanceMax Then
        If CatchTime <= LiveCatch * 0.5 Then   'Perfect catch only when catch time happens in the beginning of the window
            LiveCatchBounce = 0
        Else
            LiveCatchBounce = Abs((LiveCatch / 2) - CatchTime)  'Partial catch when catch happens a bit late
        End If
        
        If LiveCatchBounce = 0 And ball.velx * Dir > 0 And LiveDist > 30 Then ball.velx = 0

        If ball.velx * Dir > 0 And LiveDist < 30 Then
            ball.velx = BaseDampen * ball.velx
            ball.vely = BaseDampen * ball.vely
            ball.angmomx = BaseDampen * ball.angmomx
            ball.angmomy = BaseDampen * ball.angmomy
            ball.angmomz = BaseDampen * ball.angmomz
        Elseif LiveDist > 30 Then
            ball.vely = LiveCatchBounce * (32 / LiveCatch) ' Multiplier for inaccuracy bounce
            ball.angmomx = 0
            ball.angmomy = 0
            ball.angmomz = 0
        End If
    Else
        If Abs(Flipper.currentangle) <= Abs(Flipper.endangle) + 1 Then FlippersD.Dampenf ActiveBall, parm
    End If
End Sub

'******************************************************
'****  END FLIPPER CORRECTIONS
'******************************************************





'******************************************************
' 	ZDMP:  RUBBER  DAMPENERS
'******************************************************
' These are data mined bounce curves,
' dialed in with the in-game elasticity as much as possible to prevent angle / spin issues.
' Requires tracking ballspeed to calculate COR

Dim RubbersD				'frubber
Set RubbersD = New Dampener
RubbersD.name = "Rubbers"
RubbersD.debugOn = False	'shows info in textbox "TBPout"
RubbersD.Print = False	  'debug, reports In debugger (In vel, out cor); cor bounce curve (linear)

'for best results, try to match in-game velocity as closely as possible to the desired curve
'   RubbersD.addpoint 0, 0, 0.935   'point# (keep sequential), ballspeed, CoR (elasticity)
RubbersD.addpoint 0, 0, 1.1		 'point# (keep sequential), ballspeed, CoR (elasticity)
RubbersD.addpoint 1, 3.77, 0.97
RubbersD.addpoint 2, 5.76, 0.967	'dont take this as gospel. if you can data mine rubber elasticitiy, please help!
RubbersD.addpoint 3, 15.84, 0.874
RubbersD.addpoint 4, 56, 0.64	   'there's clamping so interpolate up to 56 at least

Dim SleevesD	'this is just rubber but cut down to 85%...
Set SleevesD = New Dampener
SleevesD.name = "Sleeves"
SleevesD.debugOn = False	'shows info in textbox "TBPout"
SleevesD.Print = False	  'debug, reports In debugger (In vel, out cor)
SleevesD.CopyCoef RubbersD, 0.85

'######################### Add new FlippersD Profile
'######################### Adjust these values to increase or lessen the elasticity

Dim FlippersD
Set FlippersD = New Dampener
FlippersD.name = "Flippers"
FlippersD.debugOn = False
FlippersD.Print = False
FlippersD.addpoint 0, 0, 1.1
FlippersD.addpoint 1, 3.77, 0.99
FlippersD.addpoint 2, 6, 0.99

Class Dampener
	Public Print, debugOn   'tbpOut.text
	Public name, Threshold  'Minimum threshold. Useful for Flippers, which don't have a hit threshold.
	Public ModIn, ModOut
	Private Sub Class_Initialize
		ReDim ModIn(0)
		ReDim Modout(0)
	End Sub
	
	Public Sub AddPoint(aIdx, aX, aY)
		ShuffleArrays ModIn, ModOut, 1
		ModIn(aIDX) = aX
		ModOut(aIDX) = aY
		ShuffleArrays ModIn, ModOut, 0
		If GameTime > 100 Then Report
	End Sub
	
	Public Sub Dampen(aBall)
		If threshold Then
			If BallSpeed(aBall) < threshold Then Exit Sub
		End If
		Dim RealCOR, DesiredCOR, str, coef
		If aBall.id > UBound(cor.ballvel) Then cor.Update   ' RGB Override : bille creee depuis le dernier suivi (relais, banc)
		DesiredCor = LinearEnvelope(cor.ballvel(aBall.id), ModIn, ModOut )
		RealCOR = BallSpeed(aBall) / (cor.ballvel(aBall.id) + 0.0001)
		coef = desiredcor / realcor
		If debugOn Then str = name & " In vel:" & Round(cor.ballvel(aBall.id),2 ) & vbNewLine & "desired cor: " & Round(desiredcor,4) & vbNewLine & _
		"actual cor: " & Round(realCOR,4) & vbNewLine & "ballspeed coef: " & Round(coef, 3) & vbNewLine
		If Print Then Debug.print Round(cor.ballvel(aBall.id),2) & ", " & Round(desiredcor,3)
		
		aBall.velx = aBall.velx * coef
		aBall.vely = aBall.vely * coef
		aBall.velz = aBall.velz * coef
		If debugOn Then TBPout.text = str
	End Sub
	
	Public Sub Dampenf(aBall, parm) 'Rubberizer is handle here
		Dim RealCOR, DesiredCOR, str, coef
		If aBall.id > UBound(cor.ballvel) Then cor.Update   ' RGB Override : bille creee depuis le dernier suivi (relais, banc)
		DesiredCor = LinearEnvelope(cor.ballvel(aBall.id), ModIn, ModOut )
		RealCOR = BallSpeed(aBall) / (cor.ballvel(aBall.id) + 0.0001)
		coef = desiredcor / realcor
		If Abs(aball.velx) < 2 And aball.vely < 0 And aball.vely >  - 3.75 Then
			aBall.velx = aBall.velx * coef
			aBall.vely = aBall.vely * coef
			aBall.velz = aBall.velz * coef
		End If
	End Sub
	
	Public Sub CopyCoef(aObj, aCoef) 'alternative addpoints, copy with coef
		Dim x
		For x = 0 To UBound(aObj.ModIn)
			addpoint x, aObj.ModIn(x), aObj.ModOut(x) * aCoef
		Next
	End Sub
	
	Public Sub Report() 'debug, reports all coords in tbPL.text
		If Not debugOn Then Exit Sub
		Dim a1, a2
		a1 = ModIn
		a2 = ModOut
		Dim str, x
		For x = 0 To UBound(a1)
			str = str & x & ": " & Round(a1(x),4) & ", " & Round(a2(x),4) & vbNewLine
		Next
		TBPout.text = str
	End Sub
End Class

'******************************************************
'  TRACK ALL BALL VELOCITIES
'  FOR RUBBER DAMPENER AND DROP TARGETS
'******************************************************

Dim cor
Set cor = New CoRTracker

Class CoRTracker
	Public ballvel, ballvelx, ballvely
	
	Private Sub Class_Initialize
		ReDim ballvel(0)
		ReDim ballvelx(0)
		ReDim ballvely(0)
	End Sub
	
	Public Sub Update()	'tracks in-ball-velocity
		Dim str, b, AllBalls, highestID
		allBalls = GetBalls
		
		For Each b In allballs
			If b.id >= HighestID Then highestID = b.id
		Next
		
		If UBound(ballvel) < highestID Then ReDim ballvel(highestID)	'set bounds
		If UBound(ballvelx) < highestID Then ReDim ballvelx(highestID)	'set bounds
		If UBound(ballvely) < highestID Then ReDim ballvely(highestID)	'set bounds
		
		For Each b In allballs
			ballvel(b.id) = BallSpeed(b)
			ballvelx(b.id) = b.velx
			ballvely(b.id) = b.vely
		Next
	End Sub
End Class

' Note, cor.update must be called in a 10 ms timer. The example table uses the GameTimer for this purpose, but sometimes a dedicated timer call RDampen is used.
'
'Sub RDampen_Timer
'	Cor.Update
'End Sub

'******************************************************
'****  END PHYSICS DAMPENERS
'******************************************************



'******************************************************
'	ZBRL:  BALL ROLLING AND DROP SOUNDS
'******************************************************

' Be sure to call RollingUpdate in a timer with a 10ms interval see the GameTimer_Timer() sub

ReDim rolling(tnob)
InitRolling

Dim DropCount
ReDim DropCount(tnob)

Sub InitRolling
	Dim i
	For i = 0 To tnob
		rolling(i) = False
	Next
End Sub

Sub RollingUpdate()
	Dim gBOT : gBOT = GetBalls
	Dim b
	'   Dim BOT
	'   BOT = GetBalls
	
	' stop the sound of deleted balls
	For b = UBound(gBOT) + 1 To tnob - 1
		rolling(b) = False
		StopSound("BallRoll_" & b)
	Next
	
	' exit the sub if no balls on the table
	If UBound(gBOT) =  - 1 Then Exit Sub
	
	' play the rolling sound for each ball
	For b = 0 To UBound(gBOT)
		If b >= tnob Then Exit For      ' RGB Override : au-dela de tnob billes, pas de son de roulement
		If BallVel(gBOT(b)) > 1 And gBOT(b).z < 30 Then
			rolling(b) = True
			PlaySound ("BallRoll_" & b), - 1, VolPlayfieldRoll(gBOT(b)) * BallRollVolume * VolumeDial, AudioPan(gBOT(b)), 0, PitchPlayfieldRoll(gBOT(b)), 1, 0, AudioFade(gBOT(b))
		Else
			If rolling(b) = True Then
				StopSound("BallRoll_" & b)
				rolling(b) = False
			End If
		End If
		
		' Ball Drop Sounds
		If gBOT(b).VelZ <  - 1 And gBOT(b).z < 55 And gBOT(b).z > 27 Then 'height adjust for ball drop sounds
			If DropCount(b) >= 5 Then
				DropCount(b) = 0
				If gBOT(b).velz >  - 7 Then
					RandomSoundBallBouncePlayfieldSoft gBOT(b)
				Else
					RandomSoundBallBouncePlayfieldHard gBOT(b)
				End If
			End If
		End If
		
		If DropCount(b) < 5 Then
			DropCount(b) = DropCount(b) + 1
		End If
	Next
End Sub

'******************************************************
'****  END BALL ROLLING AND DROP SOUNDS
'******************************************************




'******************************************************
' 	ZRRL: RAMP ROLLING SFX
'******************************************************

'Ball tracking ramp SFX 1.0
'   Reqirements:
'		  * Import A Sound File for each ball on the table for plastic ramps.  Call It RampLoop<Ball_Number> ex: RampLoop1, RampLoop2, ...
'		  * Import a Sound File for each ball on the table for wire ramps. Call it WireLoop<Ball_Number> ex: WireLoop1, WireLoop2, ...
'		  * Create a Timer called RampRoll, that is enabled, with a interval of 100
'		  * Set RampBAlls and RampType variable to Total Number of Balls
'	Usage:
'		  * Setup hit events and call WireRampOn True or WireRampOn False (True = Plastic ramp, False = Wire Ramp)
'		  * To stop tracking ball
'				 * call WireRampOff
'				 * Otherwise, the ball will auto remove if it's below 30 vp units
'

Dim RampMinLoops
RampMinLoops = 4

' RampBalls
' Setup:  Set the array length of x in RampBalls(x,2) Total Number of Balls on table + 1:  if tnob = 5, then RampBalls(6,2)
Dim RampBalls(17,2)
'x,0 = ball x,1 = ID, 2 = Protection against ending early (minimum amount of updates)

'0,0 is boolean on/off, 0,1 unused for now
RampBalls(0,0) = False

' RampType
' Setup: Set this array to the number Total number of balls that can be tracked at one time + 1.  5 ball multiball then set value to 6
' Description: Array type indexed on BallId and a values used to deterimine what type of ramp the ball is on: False = Wire Ramp, True = Plastic Ramp
Dim RampType(17)

Sub WireRampOn(input)
	Waddball ActiveBall, input
	RampRollUpdate
End Sub

Sub WireRampOff()
	WRemoveBall ActiveBall.ID
End Sub

' WaddBall (Active Ball, Boolean)
Sub Waddball(input, RampInput) 'This subroutine is called from WireRampOn to Add Balls to the RampBalls Array
	' This will loop through the RampBalls array checking each element of the array x, position 1
	' To see if the the ball was already added to the array.
	' If the ball is found then exit the subroutine
	Dim x
	For x = 1 To UBound(RampBalls)	'Check, don't add balls twice
		If RampBalls(x, 1) = input.id Then
			If Not IsEmpty(RampBalls(x,1) ) Then Exit Sub	'Frustating issue with BallId 0. Empty variable = 0
		End If
	Next
	
	' This will itterate through the RampBalls Array.
	' The first time it comes to a element in the array where the Ball Id (Slot 1) is empty.  It will add the current ball to the array
	' The RampBalls assigns the ActiveBall to element x,0 and ball id of ActiveBall to 0,1
	' The RampType(BallId) is set to RampInput
	' RampBalls in 0,0 is set to True, this will enable the timer and the timer is also turned on
	For x = 1 To UBound(RampBalls)
		If IsEmpty(RampBalls(x, 1)) Then
			Set RampBalls(x, 0) = input
			RampBalls(x, 1) = input.ID
			RampType(x) = RampInput
			RampBalls(x, 2) = 0
			'exit For
			RampBalls(0,0) = True
			RampRoll.Enabled = 1	 'Turn on timer
			'RampRoll.Interval = RampRoll.Interval 'reset timer
			Exit Sub
		End If
		If x = UBound(RampBalls) Then	 'debug
			Debug.print "WireRampOn error, ball queue Is full: " & vbNewLine & _
			RampBalls(0, 0) & vbNewLine & _
			TypeName(RampBalls(1, 0)) & " ID:" & RampBalls(1, 1) & "type:" & RampType(1) & vbNewLine & _
			TypeName(RampBalls(2, 0)) & " ID:" & RampBalls(2, 1) & "type:" & RampType(2) & vbNewLine & _
			TypeName(RampBalls(3, 0)) & " ID:" & RampBalls(3, 1) & "type:" & RampType(3) & vbNewLine & _
			TypeName(RampBalls(4, 0)) & " ID:" & RampBalls(4, 1) & "type:" & RampType(4) & vbNewLine & _
			TypeName(RampBalls(5, 0)) & " ID:" & RampBalls(5, 1) & "type:" & RampType(5) & vbNewLine & _
			" "
		End If
	Next
End Sub

' WRemoveBall (BallId)
Sub WRemoveBall(ID) 'This subroutine is called from the RampRollUpdate subroutine and is used to remove and stop the ball rolling sounds
	'   Debug.Print "In WRemoveBall() + Remove ball from loop array"
	Dim ballcount
	ballcount = 0
	Dim x
	For x = 1 To UBound(RampBalls)
		If ID = RampBalls(x, 1) Then 'remove ball
			Set RampBalls(x, 0) = Nothing
			RampBalls(x, 1) = Empty
			RampType(x) = Empty
			StopSound("RampLoop" & x)
			StopSound("wireloop" & x)
		End If
		'if RampBalls(x,1) = Not IsEmpty(Rampballs(x,1) then ballcount = ballcount + 1
		If Not IsEmpty(Rampballs(x,1)) Then ballcount = ballcount + 1
	Next
	If BallCount = 0 Then RampBalls(0,0) = False	'if no balls in queue, disable timer update
End Sub

' RGB Override : vrai si l'objet bille existe encore (une bille detruite leve une erreur)
Function BilleValide(b)
	Dim v
	On Error Resume Next
	v = b.VelX
	BilleValide = (Err.Number = 0)
	Err.Clear
	On Error Goto 0
End Function

Sub RampRoll_Timer()
	RampRollUpdate
End Sub

Sub RampRollUpdate()	'Timer update
	Dim x
	For x = 1 To UBound(RampBalls)
		If Not IsEmpty(RampBalls(x,1)) Then	' RGB Override : bille detruite (relais, drain) -> retiree du suivi
			If Not BilleValide(RampBalls(x,0)) Then WRemoveBall RampBalls(x,1)
		End If
		If Not IsEmpty(RampBalls(x,1) ) Then
			If BallVel(RampBalls(x,0) ) > 1 Then ' if ball is moving, play rolling sound
				If RampType(x) Then
					PlaySound("RampLoop" & x), - 1, VolPlayfieldRoll(RampBalls(x,0)) * RampRollVolume * VolumeDial, AudioPan(RampBalls(x,0)), 0, BallPitchV(RampBalls(x,0)), 1, 0, AudioFade(RampBalls(x,0))
					StopSound("wireloop" & x)
				Else
					StopSound("RampLoop" & x)
					PlaySound("wireloop" & x), - 1, VolPlayfieldRoll(RampBalls(x,0)) * RampRollVolume * VolumeDial, AudioPan(RampBalls(x,0)), 0, BallPitch(RampBalls(x,0)), 1, 0, AudioFade(RampBalls(x,0))
				End If
				RampBalls(x, 2) = RampBalls(x, 2) + 1
			Else
				StopSound("RampLoop" & x)
				StopSound("wireloop" & x)
			End If
			If RampBalls(x,0).Z < 30 And RampBalls(x, 2) > RampMinLoops Then	'if ball is on the PF, remove  it
				StopSound("RampLoop" & x)
				StopSound("wireloop" & x)
				Wremoveball RampBalls(x,1)
			End If
		Else
			StopSound("RampLoop" & x)
			StopSound("wireloop" & x)
		End If
	Next
	If Not RampBalls(0,0) Then RampRoll.enabled = 0
End Sub

' This can be used to debug the Ramp Roll time.  You need to enable the tbWR timer on the TextBox
Function BallPitch(ball) ' Calculates the pitch of the sound based on the ball speed
	BallPitch = pSlope(BallVel(ball), 1, - 1000, 60, 10000)
End Function

Function BallPitchV(ball) ' Calculates the pitch of the sound based on the ball speed Variation
	BallPitchV = pSlope(BallVel(ball), 1, - 4000, 60, 7000)
End Function

Sub RandomSoundRampStop(obj)
	Select Case Int(rnd*3)
		Case 0: PlaySoundAtVol "wireramp_stop1", obj, 0.2*VolumeDial:PlaySoundAtLevelActiveBall ("Rubber_Strong_1"), Vol(ActiveBall) * RubberStrongSoundFactor * 0.6
		Case 1: PlaySoundAtVol "wireramp_stop2", obj, 0.2*VolumeDial:PlaySoundAtLevelActiveBall ("Rubber_Strong_2"), Vol(ActiveBall) * RubberStrongSoundFactor * 0.6
		Case 2: PlaySoundAtVol "wireramp_stop3", obj, 0.2*VolumeDial:PlaySoundAtLevelActiveBall ("Rubber_1_Hard"), Vol(ActiveBall) * RubberStrongSoundFactor * 0.6
	End Select
End Sub

'******************************************************
'**** END RAMP ROLLING SFX
'******************************************************





'******************************************************
' 	ZFLE:  FLEEP MECHANICAL SOUNDS
'******************************************************

' This part in the script is an entire block that is dedicated to the physics sound system.
' Various scripts and sounds that may be pretty generic and could suit other WPC systems, but the most are tailored specifically for the TOM table

' Many of the sounds in this package can be added by creating collections and adding the appropriate objects to those collections.
' Create the following new collections:
'	 Metals (all metal objects, metal walls, metal posts, metal wire guides)
'	 Apron (the apron walls and plunger wall)
'	 Walls (all wood or plastic walls)
'	 Rollovers (wire rollover triggers, star triggers, or button triggers)
'	 Targets (standup or drop targets, these are hit sounds only ... you will want to add separate dropping sounds for drop targets)
'	 Gates (plate gates)
'	 GatesWire (wire gates)
'	 Rubbers (all rubbers including posts, sleeves, pegs, and bands)
' When creating the collections, make sure "Fire events for this collection" is checked.
' You'll also need to make sure "Has Hit Event" is checked for each object placed in these collections (not necessary for gates and triggers).
' Once the collections and objects are added, the save, close, and restart VPX.
'
' Many places in the script need to be modified to include the correct sound effect subroutine calls. The tutorial videos linked below demonstrate
' how to make these updates. But in summary the following needs to be updated:
'	- Nudging, plunger, coin-in, start button sounds will be added to the keydown and keyup subs.
'	- Flipper sounds in the flipper solenoid subs. Flipper collision sounds in the flipper collide subs.
'	- Bumpers, slingshots, drain, ball release, knocker, spinner, and saucers in their respective subs
'	- Ball rolling sounds sub
'
' Tutorial videos by Apophis
' Audio : Adding Fleep Part 1					https://youtu.be/rG35JVHxtx4?si=zdN9W4cZWEyXbOz_
' Audio : Adding Fleep Part 2					https://youtu.be/dk110pWMxGo?si=2iGMImXXZ0SFKVCh
' Audio : Adding Fleep Part 3					https://youtu.be/ESXWGJZY_EI?si=6D20E2nUM-xAw7xy


'///////////////////////////////  SOUNDS PARAMETERS  //////////////////////////////
Dim GlobalSoundLevel, CoinSoundLevel, PlungerReleaseSoundLevel, PlungerPullSoundLevel, NudgeLeftSoundLevel
Dim NudgeRightSoundLevel, NudgeCenterSoundLevel, StartButtonSoundLevel, RollingSoundFactor

CoinSoundLevel = 1					  'volume level; range [0, 1]
NudgeLeftSoundLevel = 1				 'volume level; range [0, 1]
NudgeRightSoundLevel = 1				'volume level; range [0, 1]
NudgeCenterSoundLevel = 1			   'volume level; range [0, 1]
StartButtonSoundLevel = 0.1			 'volume level; range [0, 1]
PlungerReleaseSoundLevel = 0.8 '1 wjr   'volume level; range [0, 1]
PlungerPullSoundLevel = 1			   'volume level; range [0, 1]
RollingSoundFactor = 1.1 / 5

'///////////////////////-----Solenoids, Kickers and Flash Relays-----///////////////////////
Dim FlipperUpAttackMinimumSoundLevel, FlipperUpAttackMaximumSoundLevel, FlipperUpAttackLeftSoundLevel, FlipperUpAttackRightSoundLevel
Dim FlipperUpSoundLevel, FlipperDownSoundLevel, FlipperLeftHitParm, FlipperRightHitParm
Dim SlingshotSoundLevel, BumperSoundFactor, KnockerSoundLevel

FlipperUpAttackMinimumSoundLevel = 0.010		'volume level; range [0, 1]
FlipperUpAttackMaximumSoundLevel = 0.635		'volume level; range [0, 1]
FlipperUpSoundLevel = 1.0					   'volume level; range [0, 1]
FlipperDownSoundLevel = 0.45					'volume level; range [0, 1]
FlipperLeftHitParm = FlipperUpSoundLevel		'sound helper; not configurable
FlipperRightHitParm = FlipperUpSoundLevel	   'sound helper; not configurable
SlingshotSoundLevel = 0.95					  'volume level; range [0, 1]
BumperSoundFactor = 4.25						'volume multiplier; must not be zero
KnockerSoundLevel = 1						   'volume level; range [0, 1]

'///////////////////////-----Ball Drops, Bumps and Collisions-----///////////////////////
Dim RubberStrongSoundFactor, RubberWeakSoundFactor, RubberFlipperSoundFactor,BallWithBallCollisionSoundFactor
Dim BallBouncePlayfieldSoftFactor, BallBouncePlayfieldHardFactor, PlasticRampDropToPlayfieldSoundLevel, WireRampDropToPlayfieldSoundLevel, DelayedBallDropOnPlayfieldSoundLevel
Dim WallImpactSoundFactor, MetalImpactSoundFactor, SubwaySoundLevel, SubwayEntrySoundLevel, ScoopEntrySoundLevel
Dim SaucerLockSoundLevel, SaucerKickSoundLevel

BallWithBallCollisionSoundFactor = 3.2		  'volume multiplier; must not be zero
RubberStrongSoundFactor = 0.055 / 5			 'volume multiplier; must not be zero
RubberWeakSoundFactor = 0.075 / 5			   'volume multiplier; must not be zero
RubberFlipperSoundFactor = 0.075 / 5			'volume multiplier; must not be zero
BallBouncePlayfieldSoftFactor = 0.025		   'volume multiplier; must not be zero
BallBouncePlayfieldHardFactor = 0.025		   'volume multiplier; must not be zero
DelayedBallDropOnPlayfieldSoundLevel = 0.8	  'volume level; range [0, 1]
WallImpactSoundFactor = 0.075				   'volume multiplier; must not be zero
MetalImpactSoundFactor = 0.075 / 3
SaucerLockSoundLevel = 0.8
SaucerKickSoundLevel = 0.8

'///////////////////////-----Gates, Spinners, Rollovers and Targets-----///////////////////////

Dim GateSoundLevel, TargetSoundFactor, SpinnerSoundLevel, RolloverSoundLevel, DTSoundLevel

GateSoundLevel = 0.5 / 5			'volume level; range [0, 1]
TargetSoundFactor = 0.0025 * 10	 'volume multiplier; must not be zero
DTSoundLevel = 0.25				 'volume multiplier; must not be zero
RolloverSoundLevel = 0.25		   'volume level; range [0, 1]
SpinnerSoundLevel = 0.5			 'volume level; range [0, 1]

'///////////////////////-----Ball Release, Guides and Drain-----///////////////////////
Dim DrainSoundLevel, BallReleaseSoundLevel, BottomArchBallGuideSoundFactor, FlipperBallGuideSoundFactor

DrainSoundLevel = 0.8				   'volume level; range [0, 1]
BallReleaseSoundLevel = 1			   'volume level; range [0, 1]
BottomArchBallGuideSoundFactor = 0.2	'volume multiplier; must not be zero
FlipperBallGuideSoundFactor = 0.015	 'volume multiplier; must not be zero

'///////////////////////-----Loops and Lanes-----///////////////////////
Dim ArchSoundFactor
ArchSoundFactor = 0.025 / 5			 'volume multiplier; must not be zero

'/////////////////////////////  SOUND PLAYBACK FUNCTIONS  ////////////////////////////
'/////////////////////////////  POSITIONAL SOUND PLAYBACK METHODS  ////////////////////////////
' Positional sound playback methods will play a sound, depending on the X,Y position of the table element or depending on ActiveBall object position
' These are similar subroutines that are less complicated to use (e.g. simply use standard parameters for the PlaySound call)
' For surround setup - positional sound playback functions will fade between front and rear surround channels and pan between left and right channels
' For stereo setup - positional sound playback functions will only pan between left and right channels
' For mono setup - positional sound playback functions will not pan between left and right channels and will not fade between front and rear channels

' PlaySound full syntax - PlaySound(string, int loopcount, float volume, float pan, float randompitch, int pitch, bool useexisting, bool restart, float front_rear_fade)
' Note - These functions will not work (currently) for walls/slingshots as these do not feature a simple, single X,Y position
Sub PlaySoundAtLevelStatic(playsoundparams, aVol, tableobj)
	PlaySound playsoundparams, 0, min(aVol,1) * VolumeDial, AudioPan(tableobj), 0, 0, 0, 0, AudioFade(tableobj)
End Sub

Sub PlaySoundAtLevelExistingStatic(playsoundparams, aVol, tableobj)
	PlaySound playsoundparams, 0, min(aVol,1) * VolumeDial, AudioPan(tableobj), 0, 0, 1, 0, AudioFade(tableobj)
End Sub

Sub PlaySoundAtLevelStaticLoop(playsoundparams, aVol, tableobj)
	PlaySound playsoundparams, - 1, min(aVol,1) * VolumeDial, AudioPan(tableobj), 0, 0, 0, 0, AudioFade(tableobj)
End Sub

Sub PlaySoundAtLevelStaticRandomPitch(playsoundparams, aVol, randomPitch, tableobj)
	PlaySound playsoundparams, 0, min(aVol,1) * VolumeDial, AudioPan(tableobj), randomPitch, 0, 0, 0, AudioFade(tableobj)
End Sub

Sub PlaySoundAtLevelActiveBall(playsoundparams, aVol)
	PlaySound playsoundparams, 0, min(aVol,1) * VolumeDial, AudioPan(ActiveBall), 0, 0, 0, 0, AudioFade(ActiveBall)
End Sub

Sub PlaySoundAtLevelExistingActiveBall(playsoundparams, aVol)
	PlaySound playsoundparams, 0, min(aVol,1) * VolumeDial, AudioPan(ActiveBall), 0, 0, 1, 0, AudioFade(ActiveBall)
End Sub

Sub PlaySoundAtLeveTimerActiveBall(playsoundparams, aVol, ballvariable)
	PlaySound playsoundparams, 0, min(aVol,1) * VolumeDial, AudioPan(ballvariable), 0, 0, 0, 0, AudioFade(ballvariable)
End Sub

Sub PlaySoundAtLevelTimerExistingActiveBall(playsoundparams, aVol, ballvariable)
	PlaySound playsoundparams, 0, min(aVol,1) * VolumeDial, AudioPan(ballvariable), 0, 0, 1, 0, AudioFade(ballvariable)
End Sub

Sub PlaySoundAtLevelRoll(playsoundparams, aVol, pitch)
	PlaySound playsoundparams, - 1, min(aVol,1) * VolumeDial, AudioPan(tableobj), randomPitch, 0, 0, 0, AudioFade(tableobj)
End Sub

' Previous Positional Sound Subs

Sub PlaySoundAt(soundname, tableobj)
	PlaySound soundname, 1, 1 * VolumeDial, AudioPan(tableobj), 0,0,0, 1, AudioFade(tableobj)
End Sub

Sub PlaySoundAtVol(soundname, tableobj, aVol)
	PlaySound soundname, 1, min(aVol,1) * VolumeDial, AudioPan(tableobj), 0,0,0, 1, AudioFade(tableobj)
End Sub

Sub PlaySoundAtBall(soundname)
	PlaySoundAt soundname, ActiveBall
End Sub

Sub PlaySoundAtBallVol (Soundname, aVol)
	PlaySound soundname, 1,min(aVol,1) * VolumeDial, AudioPan(ActiveBall), 0,0,0, 1, AudioFade(ActiveBall)
End Sub

Sub PlaySoundAtBallVolM (Soundname, aVol)
	PlaySound soundname, 1,min(aVol,1) * VolumeDial, AudioPan(ActiveBall), 0,0,0, 0, AudioFade(ActiveBall)
End Sub

Sub PlaySoundAtVolLoops(sound, tableobj, Vol, Loops)
	PlaySound sound, Loops, Vol * VolumeDial, AudioPan(tableobj), 0,0,0, 1, AudioFade(tableobj)
End Sub

'******************************************************
'  Fleep  Supporting Ball & Sound Functions
'******************************************************

Function AudioFade(tableobj) ' Fades between front and back of the table (for surround systems or 2x2 speakers, etc), depending on the Y position on the table. "table1" is the name of the table
	Dim tmp
	tmp = tableobj.y * 2 / tableheight - 1
	
	If tmp > 7000 Then
		tmp = 7000
	ElseIf tmp <  - 7000 Then
		tmp =  - 7000
	End If
	
	If tmp > 0 Then
		AudioFade = CSng(tmp ^ 10)
	Else
		AudioFade = CSng( - (( - tmp) ^ 10) )
	End If
End Function

Function AudioPan(tableobj) ' Calculates the pan for a tableobj based on the X position on the table. "table1" is the name of the table
	Dim tmp
	tmp = tableobj.x * 2 / tablewidth - 1
	
	If tmp > 7000 Then
		tmp = 7000
	ElseIf tmp <  - 7000 Then
		tmp =  - 7000
	End If
	
	If tmp > 0 Then
		AudioPan = CSng(tmp ^ 10)
	Else
		AudioPan = CSng( - (( - tmp) ^ 10) )
	End If
End Function

Function Vol(ball) ' Calculates the volume of the sound based on the ball speed
	Vol = CSng(BallVel(ball) ^ 2)
End Function

Function Volz(ball) ' Calculates the volume of the sound based on the ball speed
	Volz = CSng((ball.velz) ^ 2)
End Function

Function Pitch(ball) ' Calculates the pitch of the sound based on the ball speed
	Pitch = BallVel(ball) * 20
End Function

Function BallVel(ball) 'Calculates the ball speed
	BallVel = Int(Sqr((ball.VelX ^ 2) + (ball.VelY ^ 2) ) )
End Function

Function VolPlayfieldRoll(ball) ' Calculates the roll volume of the sound based on the ball speed
	VolPlayfieldRoll = RollingSoundFactor * 0.0005 * CSng(BallVel(ball) ^ 3)
End Function

Function PitchPlayfieldRoll(ball) ' Calculates the roll pitch of the sound based on the ball speed
	PitchPlayfieldRoll = BallVel(ball) ^ 2 * 15
End Function

Function RndInt(min, max) ' Sets a random number integer between min and max
	RndInt = Int(Rnd() * (max - min + 1) + min)
End Function

Function RndNum(min, max) ' Sets a random number between min and max
	RndNum = Rnd() * (max - min) + min
End Function

'/////////////////////////////  GENERAL SOUND SUBROUTINES  ////////////////////////////

Sub SoundStartButton()
	PlaySound ("Start_Button"), 0, StartButtonSoundLevel, 0, 0.25
End Sub

Sub SoundNudgeLeft()
	PlaySound ("Nudge_" & Int(Rnd * 2) + 1), 0, NudgeLeftSoundLevel * VolumeDial, - 0.1, 0.25
End Sub

Sub SoundNudgeRight()
	PlaySound ("Nudge_" & Int(Rnd * 2) + 1), 0, NudgeRightSoundLevel * VolumeDial, 0.1, 0.25
End Sub

Sub SoundNudgeCenter()
	PlaySound ("Nudge_" & Int(Rnd * 2) + 1), 0, NudgeCenterSoundLevel * VolumeDial, 0, 0.25
End Sub

Sub SoundPlungerPull()
	PlaySoundAtLevelStatic ("Plunger_Pull_1"), PlungerPullSoundLevel, Plunger
End Sub

Sub SoundPlungerReleaseBall()
	PlaySoundAtLevelStatic ("Plunger_Release_Ball"), PlungerReleaseSoundLevel, Plunger
End Sub

Sub SoundPlungerReleaseNoBall()
	PlaySoundAtLevelStatic ("Plunger_Release_No_Ball"), PlungerReleaseSoundLevel, Plunger
End Sub

'/////////////////////////////  KNOCKER SOLENOID  ////////////////////////////

Sub KnockerSolenoid()
	PlaySoundAtLevelStatic SoundFX("Knocker_1",DOFKnocker), KnockerSoundLevel, KnockerPosition
End Sub

'/////////////////////////////  DRAIN SOUNDS  ////////////////////////////

Sub RandomSoundDrain(drainswitch)
	PlaySoundAtLevelStatic ("Drain_" & Int(Rnd * 11) + 1), DrainSoundLevel, drainswitch
End Sub

'/////////////////////////////  TROUGH BALL RELEASE SOLENOID SOUNDS  ////////////////////////////

Sub RandomSoundBallRelease(drainswitch)
	PlaySoundAtLevelStatic SoundFX("BallRelease" & Int(Rnd * 7) + 1,DOFContactors), BallReleaseSoundLevel, drainswitch
End Sub

'/////////////////////////////  SLINGSHOT SOLENOID SOUNDS  ////////////////////////////

Sub RandomSoundSlingshotLeft(sling)
	PlaySoundAtLevelStatic SoundFX("Sling_L" & Int(Rnd * 10) + 1,DOFContactors), SlingshotSoundLevel, Sling
End Sub

Sub RandomSoundSlingshotRight(sling)
	PlaySoundAtLevelStatic SoundFX("Sling_R" & Int(Rnd * 8) + 1,DOFContactors), SlingshotSoundLevel, Sling
End Sub

'/////////////////////////////  BUMPER SOLENOID SOUNDS  ////////////////////////////

Sub RandomSoundBumperTop(Bump)
	PlaySoundAtLevelStatic SoundFX("Bumpers_Top_" & Int(Rnd * 5) + 1,DOFContactors), Vol(ActiveBall) * BumperSoundFactor, Bump
End Sub

Sub RandomSoundBumperMiddle(Bump)
	PlaySoundAtLevelStatic SoundFX("Bumpers_Middle_" & Int(Rnd * 5) + 1,DOFContactors), Vol(ActiveBall) * BumperSoundFactor, Bump
End Sub

Sub RandomSoundBumperBottom(Bump)
	PlaySoundAtLevelStatic SoundFX("Bumpers_Bottom_" & Int(Rnd * 5) + 1,DOFContactors), Vol(ActiveBall) * BumperSoundFactor, Bump
End Sub

'/////////////////////////////  SPINNER SOUNDS  ////////////////////////////

Sub SoundSpinner(spinnerswitch)
	PlaySoundAtLevelStatic ("Spinner"), SpinnerSoundLevel, spinnerswitch
End Sub

'/////////////////////////////  FLIPPER BATS SOUND SUBROUTINES  ////////////////////////////
'/////////////////////////////  FLIPPER BATS SOLENOID ATTACK SOUND  ////////////////////////////

Sub SoundFlipperUpAttackLeft(flipper)
	FlipperUpAttackLeftSoundLevel = RndNum(FlipperUpAttackMinimumSoundLevel, FlipperUpAttackMaximumSoundLevel)
	PlaySoundAtLevelStatic SoundFX("Flipper_Attack-L01",DOFFlippers), FlipperUpAttackLeftSoundLevel, flipper
End Sub

Sub SoundFlipperUpAttackRight(flipper)
	FlipperUpAttackRightSoundLevel = RndNum(FlipperUpAttackMinimumSoundLevel, FlipperUpAttackMaximumSoundLevel)
	PlaySoundAtLevelStatic SoundFX("Flipper_Attack-R01",DOFFlippers), FlipperUpAttackLeftSoundLevel, flipper
End Sub

'/////////////////////////////  FLIPPER BATS SOLENOID CORE SOUND  ////////////////////////////

Sub RandomSoundFlipperUpLeft(flipper)
	PlaySoundAtLevelStatic SoundFX("Flipper_L0" & Int(Rnd * 9) + 1,DOFFlippers), FlipperLeftHitParm, Flipper
End Sub

Sub RandomSoundFlipperUpRight(flipper)
	PlaySoundAtLevelStatic SoundFX("Flipper_R0" & Int(Rnd * 9) + 1,DOFFlippers), FlipperRightHitParm, Flipper
End Sub

Sub RandomSoundReflipUpLeft(flipper)
	PlaySoundAtLevelStatic SoundFX("Flipper_ReFlip_L0" & Int(Rnd * 3) + 1,DOFFlippers), (RndNum(0.8, 1)) * FlipperUpSoundLevel, Flipper
End Sub

Sub RandomSoundReflipUpRight(flipper)
	PlaySoundAtLevelStatic SoundFX("Flipper_ReFlip_R0" & Int(Rnd * 3) + 1,DOFFlippers), (RndNum(0.8, 1)) * FlipperUpSoundLevel, Flipper
End Sub

Sub RandomSoundFlipperDownLeft(flipper)
	PlaySoundAtLevelStatic SoundFX("Flipper_Left_Down_" & Int(Rnd * 7) + 1,DOFFlippers), FlipperDownSoundLevel, Flipper
End Sub

Sub RandomSoundFlipperDownRight(flipper)
	PlaySoundAtLevelStatic SoundFX("Flipper_Right_Down_" & Int(Rnd * 8) + 1,DOFFlippers), FlipperDownSoundLevel, Flipper
End Sub

'/////////////////////////////  FLIPPER BATS BALL COLLIDE SOUND  ////////////////////////////

Sub LeftFlipperCollide(parm)
	FlipperLeftHitParm = parm / 10
	If FlipperLeftHitParm > 1 Then
		FlipperLeftHitParm = 1
	End If
	FlipperLeftHitParm = FlipperUpSoundLevel * FlipperLeftHitParm
	RandomSoundRubberFlipper(parm)
End Sub

Sub RightFlipperCollide(parm)
	FlipperRightHitParm = parm / 10
	If FlipperRightHitParm > 1 Then
		FlipperRightHitParm = 1
	End If
	FlipperRightHitParm = FlipperUpSoundLevel * FlipperRightHitParm
	RandomSoundRubberFlipper(parm)
End Sub

Sub RandomSoundRubberFlipper(parm)
	PlaySoundAtLevelActiveBall ("Flipper_Rubber_" & Int(Rnd * 7) + 1), parm * RubberFlipperSoundFactor
End Sub

'/////////////////////////////  ROLLOVER SOUNDS  ////////////////////////////

Sub RandomSoundRollover()
	PlaySoundAtLevelActiveBall ("Rollover_" & Int(Rnd * 4) + 1), RolloverSoundLevel
End Sub

Sub Rollovers_Hit(idx)
	RandomSoundRollover
End Sub

'/////////////////////////////  VARIOUS PLAYFIELD SOUND SUBROUTINES  ////////////////////////////
'/////////////////////////////  RUBBERS AND POSTS  ////////////////////////////
'/////////////////////////////  RUBBERS - EVENTS  ////////////////////////////

Sub Rubbers_Hit(idx)
	Dim finalspeed
	finalspeed = Sqr(ActiveBall.velx * ActiveBall.velx + ActiveBall.vely * ActiveBall.vely)
	If finalspeed > 5 Then
		RandomSoundRubberStrong 1
	End If
	If finalspeed <= 5 Then
		RandomSoundRubberWeak()
	End If
End Sub

'/////////////////////////////  RUBBERS AND POSTS - STRONG IMPACTS  ////////////////////////////

Sub RandomSoundRubberStrong(voladj)
	Select Case Int(Rnd * 10) + 1
		Case 1
			PlaySoundAtLevelActiveBall ("Rubber_Strong_1"), Vol(ActiveBall) * RubberStrongSoundFactor * voladj
		Case 2
			PlaySoundAtLevelActiveBall ("Rubber_Strong_2"), Vol(ActiveBall) * RubberStrongSoundFactor * voladj
		Case 3
			PlaySoundAtLevelActiveBall ("Rubber_Strong_3"), Vol(ActiveBall) * RubberStrongSoundFactor * voladj
		Case 4
			PlaySoundAtLevelActiveBall ("Rubber_Strong_4"), Vol(ActiveBall) * RubberStrongSoundFactor * voladj
		Case 5
			PlaySoundAtLevelActiveBall ("Rubber_Strong_5"), Vol(ActiveBall) * RubberStrongSoundFactor * voladj
		Case 6
			PlaySoundAtLevelActiveBall ("Rubber_Strong_6"), Vol(ActiveBall) * RubberStrongSoundFactor * voladj
		Case 7
			PlaySoundAtLevelActiveBall ("Rubber_Strong_7"), Vol(ActiveBall) * RubberStrongSoundFactor * voladj
		Case 8
			PlaySoundAtLevelActiveBall ("Rubber_Strong_8"), Vol(ActiveBall) * RubberStrongSoundFactor * voladj
		Case 9
			PlaySoundAtLevelActiveBall ("Rubber_Strong_9"), Vol(ActiveBall) * RubberStrongSoundFactor * voladj
		Case 10
			PlaySoundAtLevelActiveBall ("Rubber_1_Hard"), Vol(ActiveBall) * RubberStrongSoundFactor * 0.6 * voladj
	End Select
End Sub

'/////////////////////////////  RUBBERS AND POSTS - WEAK IMPACTS  ////////////////////////////

Sub RandomSoundRubberWeak()
	PlaySoundAtLevelActiveBall ("Rubber_" & Int(Rnd * 9) + 1), Vol(ActiveBall) * RubberWeakSoundFactor
End Sub

'/////////////////////////////  WALL IMPACTS  ////////////////////////////

Sub Walls_Hit(idx)
	RandomSoundWall()
End Sub

Sub RandomSoundWall()
	Dim finalspeed
	finalspeed = Sqr(ActiveBall.velx * ActiveBall.velx + ActiveBall.vely * ActiveBall.vely)
	If finalspeed > 16 Then
		Select Case Int(Rnd * 5) + 1
			Case 1
				PlaySoundAtLevelExistingActiveBall ("Wall_Hit_1"), Vol(ActiveBall) * WallImpactSoundFactor
			Case 2
				PlaySoundAtLevelExistingActiveBall ("Wall_Hit_2"), Vol(ActiveBall) * WallImpactSoundFactor
			Case 3
				PlaySoundAtLevelExistingActiveBall ("Wall_Hit_5"), Vol(ActiveBall) * WallImpactSoundFactor
			Case 4
				PlaySoundAtLevelExistingActiveBall ("Wall_Hit_7"), Vol(ActiveBall) * WallImpactSoundFactor
			Case 5
				PlaySoundAtLevelExistingActiveBall ("Wall_Hit_9"), Vol(ActiveBall) * WallImpactSoundFactor
		End Select
	End If
	If finalspeed >= 6 And finalspeed <= 16 Then
		Select Case Int(Rnd * 4) + 1
			Case 1
				PlaySoundAtLevelExistingActiveBall ("Wall_Hit_3"), Vol(ActiveBall) * WallImpactSoundFactor
			Case 2
				PlaySoundAtLevelExistingActiveBall ("Wall_Hit_4"), Vol(ActiveBall) * WallImpactSoundFactor
			Case 3
				PlaySoundAtLevelExistingActiveBall ("Wall_Hit_6"), Vol(ActiveBall) * WallImpactSoundFactor
			Case 4
				PlaySoundAtLevelExistingActiveBall ("Wall_Hit_8"), Vol(ActiveBall) * WallImpactSoundFactor
		End Select
	End If
	If finalspeed < 6 Then
		Select Case Int(Rnd * 3) + 1
			Case 1
				PlaySoundAtLevelExistingActiveBall ("Wall_Hit_4"), Vol(ActiveBall) * WallImpactSoundFactor
			Case 2
				PlaySoundAtLevelExistingActiveBall ("Wall_Hit_6"), Vol(ActiveBall) * WallImpactSoundFactor
			Case 3
				PlaySoundAtLevelExistingActiveBall ("Wall_Hit_8"), Vol(ActiveBall) * WallImpactSoundFactor
		End Select
	End If
End Sub

'/////////////////////////////  METAL TOUCH SOUNDS  ////////////////////////////

Sub RandomSoundMetal()
	PlaySoundAtLevelActiveBall ("Metal_Touch_" & Int(Rnd * 13) + 1), Vol(ActiveBall) * MetalImpactSoundFactor
End Sub

'/////////////////////////////  METAL - EVENTS  ////////////////////////////

Sub Metals_Hit (idx)
	RandomSoundMetal
End Sub

Sub ShooterDiverter_collide(idx)
	RandomSoundMetal
End Sub

'/////////////////////////////  BOTTOM ARCH BALL GUIDE  ////////////////////////////
'/////////////////////////////  BOTTOM ARCH BALL GUIDE - SOFT BOUNCES  ////////////////////////////

Sub RandomSoundBottomArchBallGuide()
	Dim finalspeed
	finalspeed = Sqr(ActiveBall.velx * ActiveBall.velx + ActiveBall.vely * ActiveBall.vely)
	If finalspeed > 16 Then
		PlaySoundAtLevelActiveBall ("Apron_Bounce_" & Int(Rnd * 2) + 1), Vol(ActiveBall) * BottomArchBallGuideSoundFactor
	End If
	If finalspeed >= 6 And finalspeed <= 16 Then
		Select Case Int(Rnd * 2) + 1
			Case 1
				PlaySoundAtLevelActiveBall ("Apron_Bounce_1"), Vol(ActiveBall) * BottomArchBallGuideSoundFactor
			Case 2
				PlaySoundAtLevelActiveBall ("Apron_Bounce_Soft_1"), Vol(ActiveBall) * BottomArchBallGuideSoundFactor
		End Select
	End If
	If finalspeed < 6 Then
		Select Case Int(Rnd * 2) + 1
			Case 1
				PlaySoundAtLevelActiveBall ("Apron_Bounce_Soft_1"), Vol(ActiveBall) * BottomArchBallGuideSoundFactor
			Case 2
				PlaySoundAtLevelActiveBall ("Apron_Medium_3"), Vol(ActiveBall) * BottomArchBallGuideSoundFactor
		End Select
	End If
End Sub

'/////////////////////////////  BOTTOM ARCH BALL GUIDE - HARD HITS  ////////////////////////////

Sub RandomSoundBottomArchBallGuideHardHit()
	PlaySoundAtLevelActiveBall ("Apron_Hard_Hit_" & Int(Rnd * 3) + 1), BottomArchBallGuideSoundFactor * 0.25
End Sub

Sub Apron_Hit (idx)
	If ActiveBall.id > UBound(cor.ballvelx) Then cor.Update
	If Abs(cor.ballvelx(ActiveBall.id) < 4) And cor.ballvely(ActiveBall.id) > 7 Then
		RandomSoundBottomArchBallGuideHardHit()
	Else
		RandomSoundBottomArchBallGuide
	End If
End Sub

'/////////////////////////////  FLIPPER BALL GUIDE  ////////////////////////////

Sub RandomSoundFlipperBallGuide()
	Dim finalspeed
	finalspeed = Sqr(ActiveBall.velx * ActiveBall.velx + ActiveBall.vely * ActiveBall.vely)
	If finalspeed > 16 Then
		Select Case Int(Rnd * 2) + 1
			Case 1
				PlaySoundAtLevelActiveBall ("Apron_Hard_1"),  Vol(ActiveBall) * FlipperBallGuideSoundFactor
			Case 2
				PlaySoundAtLevelActiveBall ("Apron_Hard_2"),  Vol(ActiveBall) * 0.8 * FlipperBallGuideSoundFactor
		End Select
	End If
	If finalspeed >= 6 And finalspeed <= 16 Then
		PlaySoundAtLevelActiveBall ("Apron_Medium_" & Int(Rnd * 3) + 1),  Vol(ActiveBall) * FlipperBallGuideSoundFactor
	End If
	If finalspeed < 6 Then
		PlaySoundAtLevelActiveBall ("Apron_Soft_" & Int(Rnd * 7) + 1),  Vol(ActiveBall) * FlipperBallGuideSoundFactor
	End If
End Sub

'/////////////////////////////  TARGET HIT SOUNDS  ////////////////////////////

Sub RandomSoundTargetHitStrong()
	PlaySoundAtLevelActiveBall SoundFX("Target_Hit_" & Int(Rnd * 4) + 5,DOFTargets), Vol(ActiveBall) * 0.45 * TargetSoundFactor
End Sub

Sub RandomSoundTargetHitWeak()
	Dim v : v = Vol(ActiveBall) * TargetSoundFactor
	If v < 0.12 Then v = 0.12        ' v0.97 : meme un contact doux sur une manette s'entend
	PlaySoundAtLevelActiveBall SoundFX("Target_Hit_" & Int(Rnd * 4) + 1,DOFTargets), v
End Sub

Sub PlayTargetSound()
	Dim finalspeed
	finalspeed = Sqr(ActiveBall.velx * ActiveBall.velx + ActiveBall.vely * ActiveBall.vely)
	If finalspeed > 10 Then
		RandomSoundTargetHitStrong()
		RandomSoundBallBouncePlayfieldSoft ActiveBall
	Else
		RandomSoundTargetHitWeak()
	End If
End Sub

Sub Targets_Hit (idx)
	PlayTargetSound
End Sub

'/////////////////////////////  BALL BOUNCE SOUNDS  ////////////////////////////

Sub RandomSoundBallBouncePlayfieldSoft(aBall)
	Select Case Int(Rnd * 9) + 1
		Case 1
			PlaySoundAtLevelStatic ("Ball_Bounce_Playfield_Soft_1"), volz(aBall) * BallBouncePlayfieldSoftFactor, aBall
		Case 2
			PlaySoundAtLevelStatic ("Ball_Bounce_Playfield_Soft_2"), volz(aBall) * BallBouncePlayfieldSoftFactor * 0.5, aBall
		Case 3
			PlaySoundAtLevelStatic ("Ball_Bounce_Playfield_Soft_3"), volz(aBall) * BallBouncePlayfieldSoftFactor * 0.8, aBall
		Case 4
			PlaySoundAtLevelStatic ("Ball_Bounce_Playfield_Soft_4"), volz(aBall) * BallBouncePlayfieldSoftFactor * 0.5, aBall
		Case 5
			PlaySoundAtLevelStatic ("Ball_Bounce_Playfield_Soft_5"), volz(aBall) * BallBouncePlayfieldSoftFactor, aBall
		Case 6
			PlaySoundAtLevelStatic ("Ball_Bounce_Playfield_Hard_1"), volz(aBall) * BallBouncePlayfieldSoftFactor * 0.2, aBall
		Case 7
			PlaySoundAtLevelStatic ("Ball_Bounce_Playfield_Hard_2"), volz(aBall) * BallBouncePlayfieldSoftFactor * 0.2, aBall
		Case 8
			PlaySoundAtLevelStatic ("Ball_Bounce_Playfield_Hard_5"), volz(aBall) * BallBouncePlayfieldSoftFactor * 0.2, aBall
		Case 9
			PlaySoundAtLevelStatic ("Ball_Bounce_Playfield_Hard_7"), volz(aBall) * BallBouncePlayfieldSoftFactor * 0.3, aBall
	End Select
End Sub

Sub RandomSoundBallBouncePlayfieldHard(aBall)
	PlaySoundAtLevelStatic ("Ball_Bounce_Playfield_Hard_" & Int(Rnd * 7) + 1), volz(aBall) * BallBouncePlayfieldHardFactor, aBall
End Sub

'/////////////////////////////  DELAYED DROP - TO PLAYFIELD - SOUND  ////////////////////////////

Sub RandomSoundDelayedBallDropOnPlayfield(aBall)
	Select Case Int(Rnd * 5) + 1
		Case 1
			PlaySoundAtLevelStatic ("Ball_Drop_Playfield_1_Delayed"), DelayedBallDropOnPlayfieldSoundLevel, aBall
		Case 2
			PlaySoundAtLevelStatic ("Ball_Drop_Playfield_2_Delayed"), DelayedBallDropOnPlayfieldSoundLevel, aBall
		Case 3
			PlaySoundAtLevelStatic ("Ball_Drop_Playfield_3_Delayed"), DelayedBallDropOnPlayfieldSoundLevel, aBall
		Case 4
			PlaySoundAtLevelStatic ("Ball_Drop_Playfield_4_Delayed"), DelayedBallDropOnPlayfieldSoundLevel, aBall
		Case 5
			PlaySoundAtLevelStatic ("Ball_Drop_Playfield_5_Delayed"), DelayedBallDropOnPlayfieldSoundLevel, aBall
	End Select
End Sub

'/////////////////////////////  BALL GATES AND BRACKET GATES SOUNDS  ////////////////////////////

Sub SoundPlayfieldGate()
	PlaySoundAtLevelStatic ("Gate_FastTrigger_" & Int(Rnd * 2) + 1), GateSoundLevel, ActiveBall
End Sub

Sub SoundHeavyGate()
	PlaySoundAtLevelStatic ("Gate_2"), GateSoundLevel, ActiveBall
End Sub

Sub Gates_hit(idx)
	SoundHeavyGate
End Sub

Sub GatesWire_hit(idx)
	SoundPlayfieldGate
End Sub

'/////////////////////////////  LEFT LANE ENTRANCE - SOUNDS  ////////////////////////////

Sub RandomSoundLeftArch()
	PlaySoundAtLevelActiveBall ("Arch_L" & Int(Rnd * 4) + 1), Vol(ActiveBall) * ArchSoundFactor
End Sub

Sub RandomSoundRightArch()
	PlaySoundAtLevelActiveBall ("Arch_R" & Int(Rnd * 4) + 1), Vol(ActiveBall) * ArchSoundFactor
End Sub

Sub Arch1_hit()
	If ActiveBall.velx > 1 Then SoundPlayfieldGate
	StopSound "Arch_L1"
	StopSound "Arch_L2"
	StopSound "Arch_L3"
	StopSound "Arch_L4"
End Sub

Sub Arch1_unhit()
	If ActiveBall.velx <  - 8 Then
		RandomSoundRightArch
	End If
End Sub

Sub Arch2_hit()
	If ActiveBall.velx < 1 Then SoundPlayfieldGate
	StopSound "Arch_R1"
	StopSound "Arch_R2"
	StopSound "Arch_R3"
	StopSound "Arch_R4"
End Sub

Sub Arch2_unhit()
	If ActiveBall.velx > 10 Then
		RandomSoundLeftArch
	End If
End Sub

'/////////////////////////////  SAUCERS (KICKER HOLES)  ////////////////////////////

Sub SoundSaucerLock()
	PlaySoundAtLevelStatic ("Saucer_Enter_" & Int(Rnd * 2) + 1), SaucerLockSoundLevel, ActiveBall
End Sub

Sub SoundSaucerKick(scenario, saucer)
	Select Case scenario
		Case 0
			PlaySoundAtLevelStatic SoundFX("Saucer_Empty", DOFContactors), SaucerKickSoundLevel, saucer
		Case 1
			PlaySoundAtLevelStatic SoundFX("Saucer_Kick", DOFContactors), SaucerKickSoundLevel, saucer
	End Select
End Sub

'/////////////////////////////  BALL COLLISION SOUND  ////////////////////////////

Sub OnBallBallCollision(ball1, ball2, velocity)

	FlipperCradleCollision ball1, ball2, velocity

	Dim snd
	Select Case Int(Rnd * 7) + 1
		Case 1
			snd = "Ball_Collide_1"
		Case 2
			snd = "Ball_Collide_2"
		Case 3
			snd = "Ball_Collide_3"
		Case 4
			snd = "Ball_Collide_4"
		Case 5
			snd = "Ball_Collide_5"
		Case 6
			snd = "Ball_Collide_6"
		Case 7
			snd = "Ball_Collide_7"
	End Select
	
	PlaySound (snd), 0, CSng(velocity) ^ 2 / 200 * BallWithBallCollisionSoundFactor * VolumeDial, AudioPan(ball1), 0, Pitch(ball1), 0, 0, AudioFade(ball1)
End Sub


'///////////////////////////  DROP TARGET HIT SOUNDS  ///////////////////////////

Sub RandomSoundDropTargetReset(obj)
	PlaySoundAtLevelStatic SoundFX("Drop_Target_Reset_" & Int(Rnd * 6) + 1,DOFContactors), 1, obj
End Sub

Sub SoundDropTargetDrop(obj)
	PlaySoundAtLevelStatic ("Drop_Target_Down_" & Int(Rnd * 6) + 1), 200, obj
End Sub

'/////////////////////////////  GI AND FLASHER RELAYS  ////////////////////////////

Const RelayFlashSoundLevel = 0.315  'volume level; range [0, 1];
Const RelayGISoundLevel = 1.05	  'volume level; range [0, 1];

Sub Sound_GI_Relay(toggle, obj)
	Select Case toggle
		Case 1
			PlaySoundAtLevelStatic ("Relay_GI_On"), 0.025 * RelayGISoundLevel, obj
		Case 0
			PlaySoundAtLevelStatic ("Relay_GI_Off"), 0.025 * RelayGISoundLevel, obj
	End Select
End Sub

Sub Sound_Flash_Relay(toggle, obj)
	Select Case toggle
		Case 1
			PlaySoundAtLevelStatic ("Relay_Flash_On"), 0.025 * RelayFlashSoundLevel, obj
		Case 0
			PlaySoundAtLevelStatic ("Relay_Flash_Off"), 0.025 * RelayFlashSoundLevel, obj
	End Select
End Sub

'/////////////////////////////////////////////////////////////////
'					End Mechanical Sounds
'/////////////////////////////////////////////////////////////////

'******************************************************
'****  FLEEP MECHANICAL SOUNDS
'******************************************************




' === genere par construire_table.py (v0.97) : vague d'attente, du bas vers le haut ===
Dim VAObj, VAY, VAType, VAFlecheY
Sub InitVagueAttente()
    VAObj = Array(FlecheL1, PlungerHalo, PlungerLueur, FlecheL2, FlecheL3, InG11, InD11, InG10, InD10, InG9, InD9, KickF1, _
        KickFD1, InG8, InD8, InG7, InD7, KickF2, KickFD2, InG6, InD6, KickF3, KickFD3, FlashSlingG, _
        FlashSlingD, RondInG, RondOutG, RondInD, RondOutD, FlecheL4, AlienLum, InG5, InD5, EcranPCG, EcranPCD, InG4, _
        InD4, gi8, InG3, InD3, FlecheL5, InG2, InD2, gi1, gi2, InG1, InD1, FlecheL6, _
        GameOverLum, HaloCart, FlecheL7, FlecheL8, gi6, gi7, FlecheL9, ArcU8, ArcB6, FlecheL10, ArcU7, ArcB5, _
        ArcU6, FlecheL11, ArcB4, ArcU5, ArcB3, FlecheL12, ArcU4, HaloSortiesRails, ArcB2, ArcB1, ArcU3, lCarteG5, _
        lCarteD5, lCarteG4, lCarteD4, ArcU2, lCarteG3, lCarteD3, gi4, ArcU1, lCarteG2, lCarteD2, lCarteG1, lCarteD1, _
        gi3, lBumpG, lBumpR, lBumpB, LogoHalo, SelCouloirR, SelCouloirG, SelCouloirB, lLaneR, lLaneSelR, lLaneG, lLaneSelG, _
        lLaneB, lLaneSelB, gi5)
    VAY = Array(2094, 2040, 2039, 1998, 1902, 1790, 1790, 1769, 1769, 1749, 1749, 1730, _
        1730, 1729, 1729, 1708, 1708, 1706, 1706, 1683, 1683, 1682, 1682, 1655, _
        1655, 1640, 1640, 1640, 1640, 1614, 1604, 1593, 1593, 1569, 1569, 1563, _
        1563, 1560, 1533, 1533, 1518, 1503, 1503, 1480, 1480, 1473, 1473, 1422, _
        1417, 1390, 1326, 1230, 1180, 1180, 1134, 1064, 1064, 1038, 1027, 997, _
        957, 942, 927, 887, 857, 846, 817, 797, 787, 756, 747, 714, _
        714, 688, 688, 677, 662, 662, 660, 646, 636, 636, 610, 610, _
        560, 525, 410, 410, 366, 241, 241, 241, 238, 238, 238, 238, _
        238, 238, 110)
    VAType = Array(1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, _
        1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, _
        1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, _
        1, 0, 1, 1, 1, 1, 1, 0, 0, 1, 1, 1, _
        1, 1, 1, 1, 0, 0, 1, 1, 1, 1, 1, 1, _
        1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 0, _
        0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, _
        0, 0, 0, 0, 1, 1, 1, 1, 0, 0, 0, 0, _
        0, 0, 0)
    VAFlecheY = Array(Array(1557, 1532, 1507, 1481, 1456, 1431, 1406, 1381, 1356, 1331, 1306, 1281, 1256, 1230, 1205, 1180, 1155, 1137), Array(1467, 1442, 1417, 1392, 1367, 1341, 1316, 1290, 1265, 1239, 1213, 1187, 1161, 1135, 1114), Array(1557, 1532, 1507, 1481, 1456, 1431, 1406, 1381, 1356, 1331, 1306, 1281, 1256, 1230, 1205, 1180, 1155, 1137))
End Sub
