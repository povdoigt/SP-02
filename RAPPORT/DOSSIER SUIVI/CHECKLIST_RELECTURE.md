# Checklist de relecture du rapport SP-02

Relecture complète du 7 novembre 2026, faite sur une compilation intégrale (tous les `\input` décommentés : 229 pages,
annexes comprises). Les numéros de ligne correspondent à l'état des sources à cette date : ils dérivent au fil des
corrections, chercher le texte cité en cas de doute.

Chaque point porte une étiquette :

- **[méca]** : correction mécanique, sans changement de fond (label, légende, faute, renvoi). Peut être fait directement.
- **[rédac]** : demande de la rédaction ou une décision de contenu. À discuter avant d'écrire.
- **[vérif]** : chiffre ou fait à confirmer par la personne qui connaît le sujet.

Les chemins sont relatifs à ce fichier (`RAPPORT/DOSSIER SUIVI/`).

---

## 1. Priorité 1 : assumer que le rapport est post-campagne

Plusieurs chapitres sont encore écrits comme le dossier de définition d'avant campagne (futur, « RCE3 », « sera
validé »).

- [ ] **[rédac]** Réécrire l'introduction :
  - « document de définition » ([Introduction:5](sections/Introduction.tex#L5)) ;
  - « synthétise l'état d'avancement » ([Introduction:34](sections/Introduction.tex#L34)) ;
  - le plan en 5 points est obsolète : il manque le profil de vol, le logiciel, la campagne et le retour d'expérience,
    et il annonce une « matrice de validation » qui n'existe pas ([Introduction:36-44](sections/Introduction.tex#L36)).
- [ ] **[rédac]** Passer au passé ce qui a été fait et dire ce qui a été validé au contrôle :
  - [ ] ch1 retour d'expérience : « seront reprises », « utilisera » ;
  - [ ] ch3 : « validation finale présentée lors de la RCE-3 » ([AMDEC:26](sections/ch3_analyse_surete_fonc/subsec3_AMDEC.tex#L26)),
        « améliorations prévues », conclusion ([Bilan:62](sections/ch3_analyse_surete_fonc/subsec4_Bilan_action_corr.tex#L62)) ;
  - [ ] ch4 : « Ces validations seront détaillées et confirmées lors des contrôles » ([généralités:33](sections/ch4_meca/subsec1_generalite.tex#L33)),
        « Les ailerons seront ensuite collés » ([1er étage:55](sections/ch4_meca/subsec3_premier_etage.tex#L55)),
        « seront usinées au Skylab » ([1er étage:253](sections/ch4_meca/subsec3_premier_etage.tex#L253)),
        « une batterie de tests (filmés) sera réalisée » ([1er étage:386](sections/ch4_meca/subsec3_premier_etage.tex#L386)),
        « Le collage des renforts se fera » ([2e étage:249](sections/ch4_meca/subsec5_second_etage.tex#L249)),
        « Nous prévoyons… devra être validée » ([rampe:4-16](sections/ch4_meca/subsec6_rampe.tex#L4)).
- [ ] **[rédac]** Pour chaque règle MEC/REC du CDC citée au ch4, dire si elle a été validée au contrôle C'Space, et
      comment (le ch7 dit que la flèche est passée « du premier coup » : le ch4 devrait le dire aussi).
- [ ] **[rédac]** ch3 : ASF2 exige une conclusion justifiant l'adéquation (ou non) aux règles MAF, INF, SECR, SPYTC,
      ORDRE, ATT, FTP et SEP. La conclusion actuelle ne le fait pas règle par règle.
- [ ] **[rédac]** ch3 : indiquer quelles actions correctives ont réellement été mises en œuvre.

## 2. Priorité 2 : le vol, les résultats et le retour d'expérience

Le vol et ses enseignements représentent 11 pages sur 146. C'est la partie que le lecteur cherche dans un rapport
post-campagne.

- [ ] **[rédac]** ch7 : écrire une partie « Le vol ». Le fichier [subsec3_vol.tex](sections/ch7_campagne_lancement/subsec4_vol.tex)
      existe mais il est vide et n'est pas inclus. Contenu attendu :
  - la chronologie reconstituée à partir des vidéos et de l'audio ;
  - l'état final de chaque étage ;
  - le scénario du ch2 (SCE0, SCE1.x ou SCE2) qui s'est produit.
- [ ] **[rédac]** ch8 : « Analyse visuelle » est vide ([résultats:3](sections/ch8_resultats_experiences/subsec1_analyse_visuelle/subsubsec1_rafale_decollage.tex#L3)).
- [ ] **[rédac]** ch8 : « Analyse audio » se résume à une figure sans texte ([résultats:7](sections/ch8_resultats_experiences/subsec2_analyse_audio/main.tex#L1)).
- [ ] **[rédac]** ch7 : clarifier « parachute entendu, puis bruit de redescente, donc POC balistique » : quel étage
      était sous parachute, lequel est retombé en balistique ?
- [ ] **[rédac]** Boucler la logique du rapport : scénarios du ch2, puis AMDEC du ch3, puis vol du ch7, puis retour
      d'expérience du ch8. Le code expérience écrit la veille et jamais testé correspond exactement à MDF10 et MDF11,
      identifiés dans l'AMDEC.
- [ ] **[rédac]** ch8 : réécrire à partir des enseignements réels (télémesure abandonnée, code non testé, caméras,
      compatibilité rampe tardive, peinture blanche…). Le contenu actuel est générique et en partie faux (voir §3).
- [ ] **[rédac]** ch8 : la section Programmation est vide ([subsubsec3_prog.tex](sections/ch9_retour_experience/subsec1_technique/subsubsec3_prog.tex)).
- [ ] **[rédac]** ch8 : supprimer « ... à ajouter » ([organisation:14](sections/ch9_retour_experience/subsec2_gestion_projet/subsubsec3_organisation.tex#L14))
      ou rédiger les problèmes rencontrés.
- [ ] **[rédac]** Le message aux futurs membres est écrit deux fois : dans le bilan du ch7
      ([chronologie:206-214](sections/ch7_campagne_lancement/subsec2_chronologie.tex#L206)) et dans les mots de fin.
      En garder un seul.
- [x] **[méca]** [subsec2_divergence.tex](sections/ch7_campagne_lancement/subsec3_divergence.tex) contient seulement le
      titre « Déroulé de la semaine », en double, et n'est pas inclus. Le supprimer ou l'utiliser. (10 nov. : inclus comme page blanche, titre « Divergences », à rédiger)

## 3. Incohérences entre chapitres

- [x] **[méca]** Moteur du 2e étage : le ch1 annonce un G150 Pro24-6G ([déf. projet:94](sections/ch1_generalites/subsec3_def_projet.tex#L94),
      [:151](sections/ch1_generalites/subsec3_def_projet.tex#L151)), la mise en rampe aussi ([rampe:9](sections/ch4_meca/subsec6_rampe.tex#L9)),
      mais c'est le F85 Pro24-3G qui a volé (ch2). (10 nov. : F85 Pro24-3G partout, changement expliqué au ch1 dans « Choix des propulseurs »)
- [x] **[vérif]** Angle entre ailerons des deux étages : 75° au ch2 ([dimensionnement:46](sections/ch2_profil_vol/subsec2_dimensionnement.tex#L46)),
      70° au ch4 ([rampe:16](sections/ch4_meca/subsec6_rampe.tex#L16)). (10 nov. : décalage de 15° confirmé ; reste l'angle de passage de 70° de la partie rampe) (11 nov. : 75° aussi dans la partie rampe)
- [x] **[vérif]** Vitesse maximale : 176 m/s dans les calculs du ch4, 171 m/s au ch2 (configuration 1). (10 nov. : on garde 176 m/s)
- [ ] **[vérif]** Masses :
  - étage 1 + étage 2 = 4800 + 3010 = 7810 g, mais l'ensemble est annoncé à 7900 g ([déf. projet:133](sections/ch1_generalites/subsec3_def_projet.tex#L133)) ;
  - le tableau des parachutes du ch4 donne 7850 g. (10 nov. : à vérifier par Alexis)
- [ ] **[rédac]** Budget : ≈ 3000 € estimés au ch1 ([financement:13](sections/ch1_generalites/subsec5_financement_partenaires.tex#L13)),
      ~2700 € réels au ch8 ([budget:2](sections/ch9_retour_experience/subsec2_gestion_projet/subsubsec2_budget.tex#L2)).
      Dire que l'un est l'estimation et l'autre le réel.
- [ ] **[rédac]** Équipe :
  - le ch1 n'énumère que 9 des 17 membres ([équipe:13](sections/ch1_generalites/subsec2_pres_equipe.tex#L13)) ;
  - le ch8 dit « 6 actifs avec 4 à 100 % » ([membres:2](sections/ch9_retour_experience/subsec2_gestion_projet/subsubsec1_membre.tex#L2)).
- [x] **[méca]** ch5 : « campagne C'space de 2027 » ([présentation:68](sections/ch5_elec/subsec1_presentation.tex#L68)). (10 nov. : corrigé en 2026)
- [ ] **[rédac]** ch5 : Apex déclencherait les caméras « de manière autonome en fonction de la logique de vol »
      ([présentation:74](sections/ch5_elec/subsec1_presentation.tex#L74)). Cela contredit le rôle de pur observateur
      d'Apex et la commande des caméras depuis le sol décrite plus loin.
- [ ] **[rédac]** ch8 : « carte mère centrale STM32 gérant acquisition, actionneurs et télémesure »
      ([élec:6](sections/ch9_retour_experience/subsec1_technique/subsubsec2_elec.tex#L6)) est faux. L'architecture
      réelle répartit ces fonctions entre le séquenceur et Apex.
- [x] **[vérif]** ch8 : « simulations Patran sur le changement de diamètre » ([méca:23](sections/ch9_retour_experience/subsec1_technique/subsubsec1_meca.tex#L23)).
      L'annexe FEM porte sur le système de séparation. (10 nov. : on ne change pas)
- [x] **[vérif]** ch8, tableau des matériaux :
  - la fibre de verre serait « à utiliser pour les pièces non critiques » ([matériel:8](sections/ch9_retour_experience/subsec2_gestion_projet/subsubsec4_matos.tex#L8)),
    alors que les tubes porteurs sont en fibre de verre ;
  - l'Araldite 2011 est recommandée ([:14](sections/ch9_retour_experience/subsec2_gestion_projet/subsubsec4_matos.tex#L14)),
    alors que le ch4 utilise EL2 et AT30 ;
  - « modules certifiés spatial (TE Connectivity) » ([:64](sections/ch9_retour_experience/subsec2_gestion_projet/subsubsec4_matos.tex#L64))
    sonne générique. (10 nov. : on ne change pas)

## 4. Placeholders et sections vides

- [ ] **[méca]** `[METTRE PHOTO SEPARATION]` ([jack:157](sections/ch5_elec/subsec2_jack_et_inter_etage.tex#L157)) et
      `[METTRE PHOTO CIRCUIT ROUTAGE]` ([:161](sections/ch5_elec/subsec2_jack_et_inter_etage.tex#L161)) : la page 90 est presque blanche. (10 nov. : emplacements gardés, photos à venir)
- [ ] **[méca]** `[METTRE PHOTO SEQUENCEUR]` ([séquenceurs:164](sections/ch5_elec/subsec3_sequenceurs.tex#L164)). (10 nov. : emplacement gardé, photo à venir)
- [ ] **[méca]** ch2 configuration 4 :
  - « blabla » à remplacer ([dimensionnement:460](sections/ch2_profil_vol/subsec2_dimensionnement.tex#L460)) ;
  - la vue OpenRocket réutilise celle du K570 ([:463](sections/ch2_profil_vol/subsec2_dimensionnement.tex#L463)). (10 nov. : laissé ouvert)
- [x] **[méca]** Ligne `[...]` dans le tableau des règles MEC ([généralités:27](sections/ch4_meca/subsec1_generalite.tex#L27)) :
      la compléter, ou la remplacer par une note « extrait ». (10 nov. : laissé tel quel)
- [x] **[rédac]** ch6 Apex : parties 2 à 5 à rédiger (fait, commit c86972e).

## 5. Calculs et chiffres à vérifier

- [x] **[vérif]** Compression : 2 × 83 × 10 = **1660 N** et non 1600 N, soit 169 kg et non 163 kg
      ([généralités:116-118](sections/ch4_meca/subsec1_generalite.tex#L116)). (10 nov. : corrigé, 1660 N et 169,22 kg)
- [x] **[vérif]** IPR du MDF2 = 27,78 ([bilan:8](sections/ch3_analyse_surete_fonc/subsec4_Bilan_action_corr.tex#L8)) :
      aucune combinaison entière de G × F × √D ne donne cette valeur (16√3 = 27,71). (10 nov. : texte corrigé, MDF2 = 20,78 ; l'image du tableau reste à refaire : MDF2 20,78 et MDF3 11,31 ; MDF11 inchangé)
- [x] **[vérif]** Matrice AMDEC (image p. 42) : ses seuils (12 / 15 / 17 / 20 / 32) et ses 5 niveaux ne correspondent
      pas aux 4 seuils du texte (12 / 20 / 32). Sa grille qualitative 4×4 ne correspond pas non plus aux échelles de 1 à 5. (11 nov. : on garde tel quel)
- [ ] **[vérif]** Chronogrammes du ch2 :
  - [x] « jusqu'à environ 3,5 s ; la courte extension hachurée jusqu'à 3,5 s » : la même valeur deux fois ([chrono:111](sections/ch2_profil_vol/subsec3_chronologie.tex#L111)) ; (corrigé : 3,7 s)
  - [x] SCE2 : « les étages se comportent déjà comme deux corps distincts » dans le scénario sans séparation ([chrono:122](sections/ch2_profil_vol/subsec3_chronologie.tex#L122)) ; (11 nov. : phrase retirée)
  - [x] SCE1.2 : FT_attitude s'ouvre à 3,9 s « dès la séparation constatée », alors que la séparation est constatée à 4,1 s ([chrono:165](sections/ch2_profil_vol/subsec3_chronologie.tex#L165)) ; (corrigé : ouverture à la séparation constatée, au plus tôt à 3,9 s)
  - [x] SCE0 : la combustion démarre à 4,9 s, avant l'ordre d'allumage à ≈ 5,0 s, et dure 0,8 s alors que le texte dit « environ une seconde » ([chrono:236](sections/ch2_profil_vol/subsec3_chronologie.tex#L236)) ; (11 nov. : combustion de 5,0 à 5,8 s, « moins d'une seconde »)
  - [x] phrase incompréhensible sur le premier étage ([chrono:289](sections/ch2_profil_vol/subsec3_chronologie.tex#L289)). (11 nov. : reformulée, comparaison avec le second étage non allumé de SCE_1)
  - [ ] Nom des aérofreins sur les figures : « airbreakes » sur les chronogrammes de SCE_0 et SCE_1, « af » sur celui de SCE_2 ; à harmoniser en anglais, nom à choisir (11 nov.). Sur le même passage : « Sequenceur » (étage 1) contre « Sequencer » (étage 2).
- [x] **[vérif]** ch2 « Divergences » : chaque cellule d'erreur contient deux pourcentages sans préciser lequel
      correspond à Stabtraj et lequel à OpenRocket. (10 nov. : on laisse tel quel)
- [ ] **[vérif]** ch4, parachute du 1er étage : F = 2 × 9,7 × 1,5 × 3,055 ([1er étage:601](sections/ch4_meca/subsec3_premier_etage.tex#L601)).
      Expliquer d'où viennent 9,7 m/s² et 3,055 kg (quelle masse ?).
- [ ] **[vérif]** ch4, parachute du 2e étage : 47 kg pour une corde de 50 kg, soit 6 % de marge, déclarée
      « validée » ([2e étage:699](sections/ch4_meca/subsec5_second_etage.tex#L699)). Que signifie « mesure expérimentale x5 » ?
- [ ] **[vérif]** Unités :
  - longueur des suspentes « 0,80 cm » ([1er étage:615](sections/ch4_meca/subsec3_premier_etage.tex#L615), [2e étage:692](sections/ch4_meca/subsec5_second_etage.tex#L692)) ;
  - grammage « 13 g/cm² » ([2e étage:631](sections/ch4_meca/subsec5_second_etage.tex#L631)) ;
  - grammage « 163 g/cm² » ([matériaux:46](sections/ch4_meca/subsec2_choix_materiaux.tex#L46)), à comparer au « 163,g/m² » de la ligne [:23](sections/ch4_meca/subsec2_choix_materiaux.tex#L23).
- [ ] **[vérif]** 11 couches de fibre pour 291 g/m² de stratifié final ([matériaux:76](sections/ch4_meca/subsec2_choix_materiaux.tex#L76)) : les ordres de grandeur ne collent pas.
- [x] **[rédac]** « démoulage en 0,19 s » ([matériaux:87](sections/ch4_meca/subsec2_choix_materiaux.tex#L87)) :
      précision fantaisiste, à reformuler. (10 nov. : formulation gardée volontairement)

## 6. Hygiène LaTeX

### Références non définies (compilation complète)

- [x] **[méca]** `fig:collage_aileronsSP01_1` ([1er étage:41](sections/ch4_meca/subsec3_premier_etage.tex#L41)).
- [x] **[méca]** `fig:sequences_vol` ([séquenceur:575](sections/ch6_logiciel/subsec2_sequenceur.tex#L575)).
- [x] **[méca]** `sec:sce2` ([chrono:157](sections/ch2_profil_vol/subsec3_chronologie.tex#L157)) et `sec:sce1-2`
      ([chrono:199](sections/ch2_profil_vol/subsec3_chronologie.tex#L199)) : ajouter ces labels sous les titres des scénarios.
- [x] **[méca]** `subsec:AMDEC` ([modes de défaillance:11](sections/ch3_analyse_surete_fonc/subsec2_modes_defaillances.tex#L11)) :
      le label est écrit `subsec:amdec` ([AMDEC:2](sections/ch3_analyse_surete_fonc/subsec3_AMDEC.tex#L2)), et la casse compte.

### Labels définis plusieurs fois

Un label en double fait pointer les renvois vers la mauvaise figure. Les cas les plus gênants :

- [x] **[méca]** `sec:annexe_cfd` est utilisé pour l'annexe CFD **et** pour l'annexe FEM ([annexe:118](sections/annexe.tex#L118),
      [annexe:128](sections/annexe.tex#L128)). Le renvoi « étude aérofreins en annexe » ([1er étage:370](sections/ch4_meca/subsec3_premier_etage.tex#L370))
      peut donc pointer vers la FEM.
- [x] **[méca]** `subsec:defpara` : toute la section « Définition du système d'ouverture/parachute » existe en double
      ([généralités:155](sections/ch4_meca/subsec1_generalite.tex#L155), [1er étage:375](sections/ch4_meca/subsec3_premier_etage.tex#L375)).
      Fusionner les deux. (contenu inchangé à la demande ; labels renommés en subsec:defpara_cdc et subsec:def_para1)
- [x] **[méca]** `fig:sp02_s1_ork` et `fig:sp02_s2_ork` : la même vue CATIA annotée apparaît au ch1 et au ch4. En garder
      une seule et renvoyer vers elle. (figure gardée aux deux endroits ; labels du ch1 renommés en fig:sp02_s1_def et fig:sp02_s2_def)
- [x] **[méca]** `tab:gabarits_vol` ×3 ([dimensionnement:668](sections/ch2_profil_vol/subsec2_dimensionnement.tex#L668), [:690](sections/ch2_profil_vol/subsec2_dimensionnement.tex#L690), [:709](sections/ch2_profil_vol/subsec2_dimensionnement.tex#L709)).
- [x] **[méca]** Les autres doublons, tous à renommer :

| Label | Emplacements |
|---|---|
| `fig:para_etage1_SP02` (×6) | 1er étage 415, 472, 678 ; 2e étage 484, 517, 582 |
| `fig:para_etage1-1/-2/-3` (×4 chacun) | 1er étage 400-412, 457-469 ; 2e étage 469-481, 502-514 |
| `fig:mise_sous_vide` (×3) | 1er étage 501 ; 2e étage 216, 639 |
| `fig:maintien3`, `fig:maintien4` | 1er étage 88, 94, 100, 143, 149 |
| `fig:collage2_aileronsSP01` | 1er étage 63, 117 |
| `fig:CAO_moule_cage1` | 1er étage 447 ; 2e étage 614 |
| `fig:usinage_loquets` | 1er étage 566 ; 2e étage 683 |
| `fig:collage_ailerons` | 2e étage 105, 244 (même figure TikZ dessinée deux fois) |
| `fig:couche_fibre` | 2e étage 125, 164 (deux figures différentes) |
| `fig:renfort_ailerons_beta1..4` | 2e étage 272-293, 314-335 |
| `fig:ailerons_etage2_SP02` | 2e étage 298, 363 ; **ch7 chronologie 182** |
| `fig:ailerons_etage2_SP02-1` | 2e étage 340, 391 |
| `fig:coiffe4` | 2e étage 763, 789 |
| `fig:timeline_sce1` | ch2 chrono 154, 196 |
| `fig:controle_j2.2` (×3) | ch7 chronologie 65, 89, 112 |
| `fig:apex_front` | ch1 retour d'expérience 92 ; ch5 Apex 88 |

- [x] **[méca]** Labels hérités d'un copier-coller : `fig:placeholder` ([généralités:69](sections/ch4_meca/subsec1_generalite.tex#L69)),
      `fig:stress_loquet` sur la figure du composite ([matériaux:54](sections/ch4_meca/subsec2_choix_materiaux.tex#L54)),
      `fig:para_etage2` sur la mise en rampe ([rampe:22](sections/ch4_meca/subsec6_rampe.tex#L22)).

### Légendes et titres erronés (copier-coller)

- [x] **[méca]** Les photos du **lancement** sont légendées « Placement et application des renforts de fibre sur le
      second étage » ([chronologie:181](sections/ch7_campagne_lancement/subsec2_chronologie.tex#L181)).
- [x] **[méca]** Mercredi réutilise exactement la figure du lundi (mêmes photos, même légende)
      ([chronologie:111](sections/ch7_campagne_lancement/subsec2_chronologie.tex#L111)). (fait : figure retirée)
- [x] **[méca]** Le mécanisme d'ouverture du 1er étage est légendé « Bloc électronique du premier étage »
      ([1er étage:414](sections/ch4_meca/subsec3_premier_etage.tex#L414)).
- [x] **[méca]** Des photos de fabrication de la cage sont légendées « …sur CATIA »
      ([1er étage:471](sections/ch4_meca/subsec3_premier_etage.tex#L471), [:526](sections/ch4_meca/subsec3_premier_etage.tex#L526)).
- [x] **[méca]** Le bloc allumage est légendé « Bloc parachute du second étage » ([2e étage:483](sections/ch4_meca/subsec5_second_etage.tex#L483)).
- [x] **[méca]** Le bloc électronique du 2e étage est légendé « Bloc parachute du second étage », avec une
      sous-légende « Position ouverte » ([2e étage:513-516](sections/ch4_meca/subsec5_second_etage.tex#L513)).
- [x] **[méca]** « Moule de la cage parachute du premier étage » dans la partie 2e étage ([2e étage:613](sections/ch4_meca/subsec5_second_etage.tex#L613)).
- [x] **[méca]** Titre « Choix des cordes du parachute du premier étage » dans la partie 2e étage ([2e étage:689](sections/ch4_meca/subsec5_second_etage.tex#L689)).
- [x] **[méca]** Les sous-légendes des photos de mise sous vide (lignes 430-443) répètent celles des lignes 403-416 du
      2e étage.
- [x] **[méca]** Trois tableaux différents (fusée complète, étage 1, étage 2) partagent la légende « Résumé des gabarits
      de vol… dans différentes configurations » ([dimensionnement:647-709](sections/ch2_profil_vol/subsec2_dimensionnement.tex#L647)).
- [x] **[méca]** La figure « Extrait de l'analyse AMDEC » ([AMDEC:89](sections/ch3_analyse_surete_fonc/subsec3_AMDEC.tex#L89))
      montre en fait la matrice de criticité.
- [x] **[méca]** Images sans légende : mise sous vide ([1er étage:501](sections/ch4_meca/subsec3_premier_etage.tex#L501),
      [2e étage:216](sections/ch4_meca/subsec5_second_etage.tex#L216), [:639](sections/ch4_meca/subsec5_second_etage.tex#L639)).
- [x] **[méca]** Doublon de titre dans les mots de fin : `\section*{Mots de fin}` suivi de `\subsection{Mots de fin}`
      ([mots_de_fin:3](sections/mots_de_fin.tex#L3)).

## 7. Visuels

- [ ] **[méca]** Le Gantt est illisible à 0,55 de largeur de texte ([planification:30](sections/ch1_generalites/subsec6_planification.tex#L30)).
      Le passer en page paysage, ou en annexe avec une version simplifiée dans le corps.
- [ ] **[rédac]** L'AMDEC est en captures d'écran Word ([AMDEC:65](sections/ch3_analyse_surete_fonc/subsec3_AMDEC.tex#L65),
      [:89](sections/ch3_analyse_surete_fonc/subsec3_AMDEC.tex#L89)), donc ni lisible ni cherchable. La refaire en
      tableau LaTeX, au moins pour les 6 MDF prioritaires.
- [ ] **[rédac]** Le budget est un camembert 3D, avec une part à 0 % et aucun montant ([budget:6](sections/ch9_retour_experience/subsec2_gestion_projet/subsubsec2_budget.tex#L6)).
      Le remplacer par un histogramme ou un tableau en euros.
- [ ] **[rédac]** Beaucoup de légendes se limitent à « Vue isométrique » ou « Vue de profil ». Une légende devrait
      dire ce qu'il faut regarder.
- [x] **[méca]** La figure Fusion 360 utilise `\caption*` dans les sous-figures : harmoniser avec les autres figures.
- [x] **[vérif]** Le PDF complet pèse **132 Mo**. Compresser les photos (JPEG à 150–200 dpi pour l'impression) avant
      diffusion. (Fait le 9 novembre : 48 Mo, commit d542cc0.)
- [ ] **[vérif]** Les schémas électriques en annexe embarquent une police `simhei` (export EasyEDA) que certains
      lecteurs ne trouvent pas : vérifier leur rendu dans un autre lecteur PDF.

## 8. Structure et équilibre

Pages par chapitre (compilation complète) : ch1 7, ch2 20, ch3 10, **ch4 40**, ch5 29, ch6 28, ch7 7, ch8 4.

- [ ] **[rédac]** ch4 : la partie théorique sur les stratifiés (« Avantages d'un stratifié », « Précision sur
      l'orientation des fibres », [2e étage:116-170](sections/ch4_meca/subsec5_second_etage.tex#L116)) relève du
      manuel. La réduire ou la passer en annexe, comme pour la bibliothèque LED.
- [ ] **[rédac]** ch4 : les listes de consommables de mise sous vide sont répétées trois fois. Les donner une fois
      et y renvoyer.
- [ ] **[rédac]** Harmoniser la voix : « nous » dans les ch2, ch4 et ch8, tournure impersonnelle dans les ch3, ch5
      et ch6.
- [ ] **[rédac]** Harmoniser le registre, qui glisse parfois vers le familier : « avec brio » ([chronologie:209](sections/ch7_campagne_lancement/subsec2_chronologie.tex#L209)),
      « l'agent démoulant utilisé est deux préservatifs » ([1er étage:76](sections/ch4_meca/subsec3_premier_etage.tex#L76)),
      « la glace carbonique est efficace » (2e étage:305), prénoms seuls au ch7.
- [x] **[méca]** Harmoniser les noms de scénarios : SCE2, `SCE 2` et `SCE\_2` coexistent au ch2. (10 nov. : \texttt{SCE\_X} partout)
- [x] **[méca]** Harmoniser la terminologie : rétreint, rétrain, rérain et rétrein
      ([1er étage:75](sections/ch4_meca/subsec3_premier_etage.tex#L75), rampe:7). Le terme correct est
      **rétreint**. (10 nov. : fait)

## 9. Fautes de frappe et d'accord

Une passe de correcteur (LTeX ou Grammalecte dans VS Code) en attrapera la plupart. Relevé non exhaustif :

- [x] **Introduction** : pnematiques (l.14) ; « projet de Fusex principale » → principal (l.32).
- [x] **ch1** : « les plus accessible », « performances suffisante » (déf. projet ~151).
- [x] **ch2 phases** : sénarios (l.1) ; « éléments marqué… optionelles » (l.16) ; foncionnement, délpoiement (l.171) ;
      gabarie (l.174) ; « Deux des évenement du vol influe… le profile » ; légende « Différent scénarios » ; légende
      « …de vol depuis SP-02 » (l.13).
- [x] **ch2 dimensionnement** : directemnt (l.46) ; trapezoïdal ; « surfaces de portances » ; « configurations
      présenté » ; « nous a demander » (l.107) ; configutation ; « n'a pas évoluée ».
- [x] **ch2 chronologie** : l'interval (l.51) ; airbreakes (l.121, vérifier aussi la figure) ; « Un c \oe ur » (l.236, 11 nov. : c\oe ur) ;
      titre « Pousée du 2e étage » ; « chaine d'allumage réel ».
- [x] **ch3** : « une étape essentiel » ; « l'intégration des sécurité ».
- [x] **ch4 généralités et matériaux** : biétage, pourcetage, coefficent, sépération, « à appliqués », alierons,
      équivant, rduisant, choississons, « Aux vues des », « divers pièces », sytème, « La première règle la plus
      critique » (l.41).
- [x] **ch4 1er étage** : possitionné, utilsé, différencielle, prpore, optenir, bièles, intéreur, surtoût, cuillière,
      pû, superpostion, éxcédants, princpial, princpale, « Vu éclatée ».
- [x] **ch4 2e étage** : consite, « surface extérieur », éxagérée, unidirectionelles, bieen, « pome à vide »,
      gaffeur, éxédent, maintient, extention, « Définition du la coiffe » (l.740), « À 0mm » dans le tableau de flèche (l.68).
- [x] **ch5** : « elle se dpot » ([IHF:6](sections/ch5_elec/subsec4_ihf.tex#L6)).
- [x] **ch8** : accélromètres (élec:8) ; « jaunes de contrainte » → jauges (méca:29) ; microconôcoleurs (matériel:50) ;
      possiblités (matériel:62) ; « dûs ».
