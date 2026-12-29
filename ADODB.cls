VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ADODB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'
' https://github.com/VBA-Outils/ADODB
'
' Gestion des fichiers via ADODB
'
' @license MIT (http://www.opensource.org/licenses/mit-license.php)
'' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '
'
' Copyright (c) 2026, Vincent ROSSET
' All rights reserved.
'
' Redistribution and use in source and binary forms, with or without
' modification, are permitted provided that the following conditions are met:
'     * Redistributions of source code must retain the above copyright
'       notice, this list of conditions and the following disclaimer.
'     * Redistributions in binary form must reproduce the above copyright
'       notice, this list of conditions and the following disclaimer in the
'       documentation and/or other materials provided with the distribution.
'     * Neither the name of the <organization> nor the
'       names of its contributors may be used to endorse or promote products
'       derived from this software without specific prior written permission.
'
' THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS" AND
' ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED
' WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE
' DISCLAIMED. IN NO EVENT SHALL <COPYRIGHT HOLDER> BE LIABLE FOR ANY
' DIRECT, INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES
' (INCLUDING, BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES;
' LOSS OF USE, DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND
' ON ANY THEORY OF LIABILITY, WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT
' (INCLUDING NEGligneCE OR OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF THIS
' SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.
' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '

' +---------+------------+-----------------------------------------------------------------------------------------------+
' | Version | Date       | Description                                                                                   |
' +----------------------+-----------------------------------------------------------------------------------------------+
' |  1.00   | 02/12/2026 | Création de la version 1.00                                                                   |
' |  1.04   | 27/12/2026 | Audit : Gestion des erreurs dans EnregistrerSous, et sauvegarde de la position                |
' +---------+------------+-----------------------------------------------------------------------------------------------+
'
' +----------------------------------------------------------------------------------------------------------------------+
' | Module de classe : AdoDB                                                                                             |
' | Descritpion      : Encapsulage des fonctionnalités AdoDB.Stream dans une classe VBA afin de gérer des fichiers texte |
' |                    et binaire.                                                                                       |
' |                    La classe permet de faire abstraction de ADODB en proposant des domaines de valeurs pour chaque   |
' |                    propriété.                                                                                        |
' |                    Les contrôles réalisés pour chaque propriété et méthode sécurise les appels à AdoDB en signalant  |
' |                    les erreurs en amont.                                                                             |
' | Limites connues  : La gestion des fichiers de plus de 4 Go n'est pas gérée correctement par AdoDB. Lors de la lecture|
' |                    de gros fichiers, une perte de données est généralement constatée. Cela se manifeste par des      |
' |                    enregistrements qui sont ignorés et par conséquent absents lors de la lecture de tous les         |
' |                    enregistrements d'un fichier texte.                                                               |
' +----------------------------------------------------------------------------------------------------------------------+
'
'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | TypeFichier                    | StreamTypeEnum     | Type du fichier (texte ou binaire)                             |
' | Encodage                       | CharsetEnum        | Encodage du fichier                                            |
' | EncodageTxt                    | String             | Encodage libre (UTF-8, ASCII…)                                 |
' | SeparateurLigne                | LineSeparatorsEnum | Séparateur de lignes d'un fichier texte                        |
' | ModeAcces                      | ConnectModeEnum    | Accès au fichier (lecture, écriture, MAJ)                      |
' | NomFichier                     | String             | Chemin complet du fichier                                      |
' | TitreBoiteDeDialogue           | String             | Titre des boîtes de dialogue                                   |
' | LibelleFiltre                  | String             | Libellé du filtre                                              |
' | ExtensionFiltre                | String             | Filtre des extensions de fichier utilisé dans une boîte        |
' |                                |                    | de dialogue                                                    |
' | NomInitialFichier              | String             | Nom proposé dans Enregistrer sous                              |
' | Repertoire                     | String             | Répertoire sélectionné                                         |
' | Fichier                        | ADODB.Stream       | Permet d’utiliser un Stream externe                            |
' | NbreEnregLus                   | Long               | Nombre d’enregistrements lus                                   |
' | NbreEnregEcrits                | Long               | Nombre d’enregistrements écrits                                |
' | NbreOctectsLus                 | Long               | Octets lus                                                     |
' | NbreOctectsEcrits              | Long               | Octets écrits                                                  |
' +--------------------------------+--------------------+--+-------------------------------------------------------------+
' | FileDialogSaveAsFilter         | SaveAsFilterIndexEnum | Filtre Excel pour enregistrer sous                          |
' | FileDialogOpenFilter           | OpenFilterIndexEnum   | Filtre Excel (xlsx, csv, txt…)                              |
' +--------------------------------+-----------------------+-------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Ouvrir                         | Ouvre un fichier via ADODB.Stream                                                   |
' | Lire                           | Lit n caractères                                                                    |
' | LireEnregistrement             | Lit jusqu’au prochain séparateur                                                    |
' | LireFichier                    | Lit tout le fichier                                                                 |
' | FinFichier                     | Indique si la fin est atteinte                                                      |
' | Position                       | Déplace le pointeur                                                                 |
' | Ecrire                         | Écrit des données                                                                   |
' | EcrireEnregistrement           | Écrit un enregistrement texte                                                       |
' | EnregistrerSous                | Sauvegarde le flux dans un fichier                                                  |
' | Fermer                         | Ferme le flux                                                                       |
' | SelectionnerFichier            | Ouvre une boîte de dialogue                                                         |
' | SelectionnerRepertoire         | Sélectionne un dossier                                                              |
' | EstFichierVolumineux           | Vérifie > 4 Go                                                                      |
' | FichierExiste                  | Vérifie l’existence d'un fichier                                                    |
' | RepertoireExiste               | Vérifie l’existence d'un répertoire                                                 |
' | LongueurFichier                | Retourne la taille d'un fichier                                                     |
' | Extension                      | Retourner l'extension du fichier (en minuscules)                                    |
' +--------------------------------+-------------------------------------------------------------------------------------+
'
' Code erreur :
' +--------+-------------------------------------------------------------------------------------------------------------+
' | Code   | Description                                                                                                 |
' +--------+-------------------------------------------------------------------------------------------------------------+
' | -100   | L'encodage ne doit pas être défini pour les fichiers binaires.                                              |
' | -101   | Le séparateur de lignes ne doit pas être défini pour les fichiers binaires.                                 |
' | -102   | Le type de fichier & TypeFichier & est invalide.                                                            |
' | -103   | L'encodage n'est pas renseigné.                                                                             |
' | -104   | L'encodage ne doit pas être défini pour les fichiers binaires.                                              |
' | -105   | L'encodage n'existe pas dans l'enum CharsetEnum.                                                            |
' | -106   | L'encodage n'est pas renseigné.                                                                             |
' | -107   | L'encodage ne doit pas être défini pour les fichiers binaires.                                              |
' | -108   | Le séparateur ne doit pas être défini pour les fichiers binaires.                                           |
' | -109   | Le séparateur & SeparateurLigne & est invalide.                                                             |
' | -110   | Le type d'accès & ModeAcces & est invalide.                                                                 |
' | -111   | Le nom du fichier doit être renseigné.                                                                      |
' | -112   | Le titre de la boîte de dialogue doit être renseigné.                                                       |
' | -113   | Le libellé du filtre doit être renseigné.                                                                   |
' | -114   | Les extensions doivent être renseignées.                                                                    |
' | -115   | Le nom initial du fichier n'est pas renseigné.                                                              |
' | -116   | Le répertoire n'est pas renseigné.                                                                          |
' | -117   | Le filtre & FileDialogSaveAsFilter & est invalide.                                                          |
' | -118   | Le filtre & FileDialogOpenFilter & est invalide.                                                            |
' | -119   | Le type de fichier n'est pas défini.                                                                        |
' | -120   | L'encodage n'est pas défini.                                                                                |
' | -121   | Le type d'accès n'est pas défini.                                                                           |
' | -122   | Le nom du fichier n'est pas défini.                                                                         |
' | -123   | Le fichier & pNomFichier & n'existe pas.                                                                    |
' | -124   | Le fichier n'a pas été ouvert.                                                                              |
' | -125   | Le nombre de caractères à lire n'est pas valide.                                                            |
' | -126   | La lecture partielle d'un fichier binaire n'est pas possible.                                               |
' | -127   | Le fichier n'a pas été ouvert.                                                                              |
' | -128   | Le séparateur de ligne n'est pas défini.                                                                    |
' | -129   | La lecture d'un enregistrement d'un fichier binaire n'est pas possible.                                     |
' | -130   | Le fichier n'a pas été ouvert.                                                                              |
' | -133   | L'écriture d'un enregistrement dans un fichier binaire n'est pas possible.                                  |
' | -134   | Le fichier n'a pas été ouvert.                                                                              |
' | -135   | L'écriture de données binaires dans fichier texte n'est pas possible.                                       |
' | -136   | Le fichier n'a pas été ouvert.                                                                              |
' | -137   | Le nom du fichier n'est pas défini.                                                                         |
' | -138   | Le type de fichier n'est pas défini.                                                                        |
' | -139   | Le fichier n'a pas été ouvert.                                                                              |
' | -140   | Le nom du fichier n'est pas défini.                                                                         |
' | -141   | Le nom du fichier n'est pas défini.                                                                         |
' | -142   | Le nom du fichier n'est pas défini.                                                                         |
' | -143   | Le nom du répertoire n'est pas défini.                                                                      |
' | -144   | Dépassement de capacité d'une chaine de caractères VBA                                                      |
' +--------+-------------------------------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

Const NON_DEFINI = 0

'-------------------------------------------------------------------------------------------------------------------------
' Enum du statut du flux AdoDB
'-------------------------------------------------------------------------------------------------------------------------
Private Enum FileStatusEnum
    UNDEFINED_FILE_STATUS = 0
    OPENED_FILE = 1
    CLOSED_FILE = 2
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Propriétés des fichiers
'-------------------------------------------------------------------------------------------------------------------------

' Encodage du fichier texte
Private pEncodageAdodb As String
Private pEncodageNum As CharsetEnum
' Séparateur de lignes (fichier texte uniquement)
Private pSeparateurLigne As LineSeparatorsEnum
' Type de fichier : Texte ou Binaire
Private pTypeFichier As StreamTypeEnum
' Nom physique du fichier (le répertoire peut être inclus dans le nom)
Private pNomFichier As String
' Objet ADODB.stream
Private pFichierADODB As Object
' Type d'accès au fichier : lecture, écriture
Private pModeAcces As ConnectModeEnum

'-------------------------------------------------------------------------------------------------------------------------
' Gestion des boîtes de dialogue
'-------------------------------------------------------------------------------------------------------------------------

' Titre de la boite de dialogue (fichiers)
Private pTitreBoiteDialogue As String
' Libellé du filtre sur les fichiers à appliquer
Private pLibelleFiltre As String
' Extensions appliquées dans le filtre
Private pExtensionFiltre As String
' Nom du fichier initial proposé dans la boite de dialogue Enregistrer sous
Private pNomInitialFichier As String
' Répertoire sélectionné via la boite de dialogue
Private pRepertoire As String
' Filtre pour la boîte de dialogue d'enregistrement sous
Private pFileDialogSaveAsFilter As SaveAsFilterIndexEnum
' Filtre pour la boîte de dialogue de sélection d'un fichier
Private pFileDialogOpenFilter As OpenFilterIndexEnum

'-------------------------------------------------------------------------------------------------------------------------
' Gestion des fichiers
'-------------------------------------------------------------------------------------------------------------------------

' Statut du fichier
Private pStatutFichier As FileStatusEnum
' Compteurs d'enregistrements
Private pNbreEnregLus As Long
Private pNbreEnregEcrits As Long
' Compteurs en octets
Private pNbreOctectsEcrits As Long

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Fichier
' Rôle      : Pointer sur un objet AdoDB externe à la classe
' Paramètre : FichierAdoDB
' Erreurs   :
'-------------------------------------------------------------------------------------------------------------------------
Property Set fichier(FichierAdodb As Object)

    Set pFichierADODB = FichierAdodb

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : TypeFichier
' Rôle      : Définit le type de fichier (texte ou binaire).
' Paramètre : TypeFichier (StreamTypeEnum)
' Erreurs   : -100 encodage défini pour un fichier binaire
'             -101 séparateur défini pour un fichier binaire
'             -102 type de fichier invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let TypeFichier(TypeFichier As StreamTypeEnum)

    Select Case TypeFichier
        Case AD_STREAM_TYPE_BINARY
            Select Case True
                Case pEncodageAdodb <> ""
                    ' L'encodage n'est pas nécessaire pour lire un fichier binaire
                    Err.Raise -100, "AdoDB.TypeFichier", "L'encodage ne doit pas être défini pour les fichiers binaires."
                Case pSeparateurLigne <> NON_DEFINI
                    ' Le séparateur de lignes n'est pas nécessaire pour lire un fichier binaire
                    Err.Raise -101, "AdoDB.TypeFichier", "Le séparateur de lignes ne doit pas être défini pour les fichiers binaires."
                Case Else
                    pTypeFichier = TypeFichier
            End Select
        Case AD_STREAM_TYPE_TEXT
            pTypeFichier = TypeFichier
        Case Else
            Err.Raise -102, "AdoDB.TypeFichier", "Le type de fichier " & TypeFichier & " est invalide."
    End Select

End Property

Property Get TypeFichier() As StreamTypeEnum
    TypeFichier = pTypeFichier
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Encodage
' Rôle      : Définit l'encodage du fichier texte via CharsetEnum.
' Paramètre : EncodageNum (CharsetEnum)
' Erreurs   : -103 encodage non renseigné
'             -104 encodage défini pour un fichier binaire
'             -105 encodage absent de l'enum CharsetEnum
'-------------------------------------------------------------------------------------------------------------------------
Property Let Encodage(EncodageNum As CharsetEnum)

    Select Case True
        ' L'encodage doit être renseigné
        Case EncodageNum = NON_DEFINI
            Err.Raise -103, "AdoDB.Encodage", "L'encodage n'est pas renseigné."
        Case pTypeFichier = AD_STREAM_TYPE_BINARY
            ' L'encodage n'est pas nécessaire pour lire un fichier binaire
            Err.Raise -104, "AdoDB.Encodage", "L'encodage ne doit pas être défini pour les fichiers binaires."
            ' Vérifie que l'encodage existe dans l'enum
        Case Else
            pEncodageNum = EncodageNum
            pEncodageAdodb = ConvertirCharsetAdodb(EncodageNum)
            If pEncodageAdodb = "" Then
                Err.Raise -105, "AdoDB.Encodage", "L'encodage n'existe pas dans l'enum CharsetEnum."
            End If
    End Select
    
End Property

Property Get Encodage() As CharsetEnum
    
    Encodage = pEncodageNum
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : EncodageTxt
' Rôle      : Définit l'encodage libre (UTF-8, ASCII…).
'             Aucun contrôle n'est réalisé, l'encodage est transmis tel quel à AdoDB qui va retourner une erreur s'il n'est pas valide.
' Paramètre : Encodage (String)
' Erreurs   : -106 encodage vide
'             -107 encodage défini pour un fichier binaire
'-------------------------------------------------------------------------------------------------------------------------
Property Let EncodageTxt(Encodage As String)

    Select Case True
        ' L'encodage doit être renseigné
        Case Trim$(Encodage) = ""
            Err.Raise -106, "AdoDB.EncodageTxt", "L'encodage n'est pas renseigné."
        ' L'encodage n'est pas nécessaire pour lire un fichier binaire
        Case pTypeFichier = AD_STREAM_TYPE_BINARY
            Err.Raise -107, "AdoDB.EncodageTxt", "L'encodage ne doit pas être défini pour les fichiers binaires."
        ' Aucun contrôle de l'encodage, la saisie est libre.
        Case Else
            pEncodageAdodb = Encodage
            pEncodageNum = AD_CHARSET_AUTRE
    End Select
    
End Property

Property Get EncodageTxt() As String
    EncodageTxt = pEncodageAdodb
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : SeparateurLigne
' Rôle      : Définit le séparateur de lignes pour les fichiers texte.
' Paramètre : SeparateurLigne (LineSeparatorsEnum)
' Erreurs   : -108 séparateur défini pour un fichier binaire
'             -109 séparateur invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let SeparateurLigne(SeparateurLigne As LineSeparatorsEnum)

    ' Vérifier la valeur du séparateur de ligne
    If SeparateurLigne = AD_LINE_SEPARATOR_CR Or SeparateurLigne = AD_LINE_SEPARATOR_CR_LF Or SeparateurLigne = AD_LINE_SEPARATOR_LF Then
        If pTypeFichier = AD_STREAM_TYPE_BINARY Then
            ' Le séparateur ne sert à rien pour les fichiers binaires
            Err.Raise -108, "AdoDB.SeparateurLigne", "Le séparateur ne doit pas être défini pour les fichiers binaires."
        Else
            pSeparateurLigne = SeparateurLigne
        End If
    Else
        Err.Raise -109, "AdoDB.SeparateurLigne", "Le séparateur " & SeparateurLigne & " est invalide."
    End If
    
End Property

Property Get SeparateurLigne() As LineSeparatorsEnum
    SeparateurLigne = pSeparateurLigne
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : ModeAcces
' Rôle      : Définit le mode d'accès au fichier (lecture/écriture).
' Paramètre : ModeAcces (ConnectModeEnum)
' Erreurs   : -110 mode invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let ModeAcces(ModeAcces As ConnectModeEnum)

    If ModeAcces = AD_CONNECT_MODE_WRITE Or ModeAcces = AD_CONNECT_MODE_READ Or ModeAcces = AD_CONNECT_MODE_READ_WRITE Then
        pModeAcces = ModeAcces
    Else
        Err.Raise -110, "AdoDB.ModeAcces", "Le type d'accès " & ModeAcces & " est invalide."
    End If
    
End Property

Property Get ModeAcces() As ConnectModeEnum
    ModeAcces = pModeAcces
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomFichier
' Rôle      : Définit le chemin complet du fichier à traiter.
' Paramètre : NomFichier (String)
' Erreurs   : -111 nom vide
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomFichier(NomFichier As String)

    If Trim$(NomFichier) = "" Then
        Err.Raise -111, "AdoDB.Nomfichier", "Le nom du fichier doit être renseigné."
    Else
        ' Convertir les noms de fichier sous forme d'URL au format Lecteur:\Répertoire\NomFichier.extension
        pNomFichier = ConvertirUrlSharePoint(NomFichier)
    End If
    
End Property

Property Get NomFichier() As String
    NomFichier = pNomFichier
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : TitreBoiteDeDialogue
' Rôle      : Titre de la boîte de dialogue qui permet de sélectionner un fichier / répertoire
' Paramètre : Titre (string)
' Erreurs   : -112 Titre non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let TitreBoiteDeDialogue(Titre As String)

    If Trim$(Titre) = "" Then
        Err.Raise -112, "AdoDB.TitreBoiteDeDialogue", "Le titre de la boîte de dialogue doit être renseigné."
    Else
        pTitreBoiteDialogue = Titre
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : LibelleFiltre
' Rôle      : Libellé du filtre à appliquer afin de sélectionner les fichiers
' Paramètre : LibelleFiltre (string)
' Erreurs   : -113 Libellé non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let LibelleFiltre(LibelleFiltre As String)

    If Trim$(LibelleFiltre) = "" Then
        Err.Raise -113, "AdoDB.LibelleFiltre", "Le libellé du filtre doit être renseigné."
    Else
        pLibelleFiltre = LibelleFiltre
    End If
    
End Property

Property Get LibelleFiltre() As String
    LibelleFiltre = pLibelleFiltre
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : ExtensionFiltre
' Rôle      : Filtre des extensions séparées par une virgule, eg. *.csv,*.txt
' Paramètre : ExtensionFiltre (String)
' Erreurs   : -114 Extension non renseignée
'-------------------------------------------------------------------------------------------------------------------------
Property Let ExtensionFiltre(ExtensionFiltre As String)

    If Trim$(ExtensionFiltre) = "" Then
        Err.Raise -114, "AdoDB.ExtensionFiltre", "Les extensions doivent être renseignées."
    Else
        pExtensionFiltre = ExtensionFiltre
    End If
    
End Property

Property Get ExtensionFiltre() As String
    ExtensionFiltre = pExtensionFiltre
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NomInitialFichier
' Rôle      : Nom du fichier prérenseigné dans la boite de dialogue pour enregistrer sous
' Paramètre : NomInitialFichier (String)
' Erreurs   : -115 Nom initial non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let NomInitialFichier(NomInitialFichier As String)

    If Trim$(NomInitialFichier) = "" Then
        Err.Raise -115, "AdoDB.NomInitialFichier", "Le nom initial du fichier n'est pas renseigné."
    Else
        pNomInitialFichier = NomInitialFichier
    End If

End Property

Property Get NomInitialFichier() As String
    NomInitialFichier = pNomInitialFichier
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : Repertoire
' Rôle      : Définit un répertoire ou récupère celui sélectionné dans la boite de dialogue
' Paramètre : Repertoire (string)
' Erreurs   : -116 Répertoire non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Property Let Repertoire(Repertoire As String)
    
    If Trim$(Repertoire) = "" Then
        Err.Raise -116, "AdoDB.Repertoire", "Le répertoire n'est pas renseigné."
    Else
        pRepertoire = Repertoire
    End If
    
End Property

Property Get Repertoire() As String
    Repertoire = pRepertoire
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : FileDialogSaveAsFilter
' Rôle      : Filtre à appliquer lors de la sélection des fichiers à enregistrer sous
' Paramètre : IndexFiltre (SaveAsFilterIndexEnum)
' Erreurs   : -117 Index invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let FileDialogSaveAsFilter(FileDialogSaveAsFilter As SaveAsFilterIndexEnum)

    If FileDialogSaveAsFilter < 0 Or FileDialogSaveAsFilter > 29 Then
        Err.Raise -117, "AdoDB.Filtre", "Le filtre " & FileDialogSaveAsFilter & " est invalide."
    Else
        pFileDialogSaveAsFilter = FileDialogSaveAsFilter
    End If
    
End Property

Property Get FileDialogSaveAsFilter() As SaveAsFilterIndexEnum
    FileDialogSaveAsFilter = pFileDialogSaveAsFilter
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : FileDialogOpenFilter
' Rôle      : Filtre à appliquer lors de la sélection des fichiers à enregistrer sous
' Paramètre : IndexFiltre (OpenFilterIndexEnum)
' Erreurs   : -118 Index invalide
'-------------------------------------------------------------------------------------------------------------------------
Property Let FileDialogOpenFilter(FileDialogOpenFilter As OpenFilterIndexEnum)

    If FileDialogOpenFilter < 0 Or FileDialogOpenFilter > 29 Then
        Err.Raise -118, "AdoDB.Filtre", "Le filtre " & FileDialogOpenFilter & " est invalide."
    Else
        pFileDialogOpenFilter = FileDialogOpenFilter
    End If
    
End Property

Property Get FileDialogOpenFilter() As OpenFilterIndexEnum
    FileDialogOpenFilter = pFileDialogOpenFilter
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NbreEnregLus
' Rôle      : Retourne le nombre d'enregistrements lus (si fichier texte)
' Paramètre : N/A
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Property Get NbreEnregLus() As Long
    NbreEnregLus = pNbreEnregLus
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NbreEnregEcrits
' Rôle      : Retourne le nombre d'enregistrements écrits (si fichier texte)
' Paramètre : N/A
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Property Get NbreEnregEcrits() As Long
    NbreEnregEcrits = pNbreEnregEcrits
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NbreOctectsLus
' Rôle      : Retourne le nombre d'octets lus (si fichier texte)
' Paramètre : N/A
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Property Get NbreOctectsLus() As Long
    NbreOctectsLus = pFichierADODB.Position
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : NbreOctectsEcrits
' Rôle      : Retourne le nombre d'octets écrits (si fichier texte)
' Paramètre : N/A
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Property Get NbreOctectsEcrits() As Long
    NbreOctectsEcrits = pNbreOctectsEcrits
End Property

'------------------------------------------------------------------------------
' Méthode   : Ouvrir
' Rôle      : Ouvre un fichier via ADODB.Stream selon les propriétés définies.
' Paramètre : N/A
' Propriétés obligatoires :
'   - TypeFichier
'   - Encodage (si texte)
'   - SeparateurLigne (si lecture par ligne)
'   - ModeAcces
'   - NomFichier (si lecture)
' Erreurs   : -119 type de fichier non défini
'             -120 encodage non défini
'             -121 mode d'accès non défini
'             -122 nom de fichier non défini
'             -123 fichier inexistant
'------------------------------------------------------------------------------
Public Sub Ouvrir()
    
    Select Case True
        ' Vérifier le type de fichier
        Case pTypeFichier = NON_DEFINI
            Err.Raise -119, "AdoDB.Ouvrir", "Le type de fichier n'est pas défini."
        ' Vérifier que l'encodage est renseigné si le fichier est de type Texte
        Case pTypeFichier = AD_STREAM_TYPE_TEXT And pEncodageAdodb = ""
            Err.Raise -120, "AdoDB.Ouvrir", "L'encodage n'est pas défini."
        ' Vérifier que le type d'accès est renseigné
        Case pModeAcces = NON_DEFINI
            Err.Raise -121, "AdoDB.Ouvrir", "Le type d'accès n'est pas défini."
        Case pModeAcces = AD_CONNECT_MODE_READ Or pModeAcces = AD_CONNECT_MODE_READ_WRITE
            ' Si le nom de fichier n'est pas renseigné
            If Trim$(pNomFichier) = "" Then
                Err.Raise -122, "AdoDB.Ouvrir", "Le nom du fichier n'est pas défini."
            End If
            ' Vérifier que le fichier existe si l'accès est en lecture
            If Not FichierExiste Then
                Err.Raise -123, "AdoDB.Ouvrir", "Le fichier " & pNomFichier & " n'existe pas."
            End If
    End Select
    
    With pFichierADODB
        ' Type de fichier : binaire ou texte
        .Type = pTypeFichier
        ' Si fichier texte, préciser l'encodage et le séparateur
        If pTypeFichier = AD_STREAM_TYPE_TEXT Then
            .CharSet = pEncodageAdodb
            If pSeparateurLigne <> NON_DEFINI Then
                .LineSeparator = pSeparateurLigne
            End If
        End If
        .Open
        ' Si ouverture en lecture alors on charge le fichier
        If pModeAcces = AD_CONNECT_MODE_READ Or pModeAcces = AD_CONNECT_MODE_READ_WRITE Then
            .LoadFromFile (pNomFichier)
        End If
    End With
    ' Fichier ouvert sans erreur
    pStatutFichier = OPENED_FILE
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Lire
' Rôle      : Lit les n caractères suivants du fichier
' Propriétés obligatoires :
'   - TypeFichier
' Paramètre : NbreCarALire (long)
' Résultat  : n caractères lus
' Erreurs   : -124 fichier non ouvert
'             -125 nombre de caractères invalide
'             -126 lecture partielle impossible en binaire
'-------------------------------------------------------------------------------------------------------------------------
Public Function Lire(NbreCarALire As Long) As String
    
    Select Case True
        ' Accès impossible à un fichier non ouvert
        Case pStatutFichier <> OPENED_FILE
            Err.Raise -124, "AdoDB.Lire", "Le fichier n'a pas été ouvert."
        ' Le nombre de caractères à lire doit être > 0
        Case NbreCarALire <= 0
            Err.Raise -125, "AdoDB.Lire", "Le nombre de caractères à lire n'est pas valide."
        ' Seule la lecture complète d'un fichier binaire est possible
        Case pTypeFichier = AD_STREAM_TYPE_BINARY
            Err.Raise -126, "AdoDB.Lire", "La lecture partielle d'un fichier binaire n'est pas possible."
        Case Else
            ' Lire les n caractères suivants
            Lire = pFichierADODB.ReadText(NbreCarALire)
    End Select
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : LireEnregistrement
' Rôle      : Lit un enregistrement jusqu'au prochain séparateur.
' Propriétés obligatoires :
'   - SeparateurLigne
'   - TypeFichier
' Erreurs   : -127 fichier non ouvert
'             -128 séparateur non défini
'             -129 lecture impossible en binaire
'-------------------------------------------------------------------------------------------------------------------------
Public Function LireEnregistrement() As String
    
    Select Case True
        ' Accès impossible à un fichier non ouvert
        Case pStatutFichier <> OPENED_FILE
            Err.Raise -127, "AdoDB.LireEnregistrement", "Le fichier n'a pas été ouvert."
        ' Vérifie que le séparateur a bien été défini pour la lecture par ligne
        Case pSeparateurLigne = NON_DEFINI
            Err.Raise -128, "AdoDB.LireEnregistrement", "Le séparateur de ligne n'est pas défini."
        ' Lecture du prochain enregistrement
        Case pTypeFichier = AD_STREAM_TYPE_TEXT
            LireEnregistrement = pFichierADODB.ReadText(AD_STREAM_READ_LINE)
            pNbreEnregLus = pNbreEnregLus + 1
        ' Les fichiers binaires ne comportent pas de séparateur, par conséquent, il n'est pas possible de lire un enregistrement
        Case pTypeFichier = AD_STREAM_TYPE_BINARY
            Err.Raise -129, "AdoDB.LireEnregistrement", "La lecture d'un enregistrement d'un fichier binaire n'est pas possible."
    End Select
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : FinFichier
' Rôle      : fin du fichier atteinte
' Paramètre : N/A
' Résultat  : Vrai si la fin du fichier est atteinte sinon Faux
' Erreurs   : -130 Fichier non ouvert
'-------------------------------------------------------------------------------------------------------------------------
Property Get FinFichier() As Boolean
    
    ' Accès impossible à un fichier non ouvert
    If pStatutFichier <> OPENED_FILE Then
        Err.Raise -130, "AdoDB.FinFichier", "Le fichier n'a pas été ouvert."
    End If
    
    FinFichier = pFichierADODB.EOS

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Position
' Rôle      : Repositionne sur le n-ième caractère
' Paramètre : Position (long)
' Résultat  : La prochaine lecture / écriture sera réalisée à la position inidiquée
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Position(Position As Long)

    pFichierADODB.Position = Position
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : LireFichier
' Rôle      : Lit l'intégralité du fichier (texte ou binaire).
' Propriétés obligatoires :
'   - TypeFichier
' Paramètre : N/A
' Erreurs   : -130 fichier non ouvert
'-------------------------------------------------------------------------------------------------------------------------
Public Function LireFichier() As Variant
    
    Select Case True
        ' Accès impossible à un fichier non ouvert
        Case pStatutFichier <> OPENED_FILE
            Err.Raise -130, "AdoDB.LireFichier", "Le fichier n'a pas été ouvert."
        Case LongueurFichier > 2147483648#
            Err.Raise -144, "AdoDB.LireFichier", "Dépassement de capacité d'une chaine de caractères VBA "
        ' Lire entièrement un fichier binaire
        Case pTypeFichier = AD_STREAM_TYPE_BINARY
            LireFichier = pFichierADODB.Read(AD_STREAM_READ_ALL)
        ' Lire entièrement un fichier texte
        Case pTypeFichier = AD_STREAM_TYPE_TEXT
            LireFichier = pFichierADODB.ReadText(AD_STREAM_READ_ALL)
    End Select

End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : EcrireEnregistrement
' Rôle      : Ecriture d'un enregistrement (fichier texte) dans le flux AdoDB.Stream
' Paramètre : Enregistrement (string)
' Propriétés obligatoires :
'   - TypeFichier
' Résultat  : Ecriture du flux AdoDB.Stream
' Erreurs   : -130 Fichier non ouvert
'             -133 Fichier binaire invalide
'-------------------------------------------------------------------------------------------------------------------------
Public Sub EcrireEnregistrement(Enregistrement As String)
    
    Select Case True
        ' Accès impossible à un fichier non ouvert
        Case pStatutFichier <> OPENED_FILE
            Err.Raise -130, "AdoDB.EcrireEnregistrement", "Le fichier n'a pas été ouvert."
        ' Ecriture de l'enregistrement dans le fichier texte. Les séparateurs CR/LF doivent être présents dans l'enregistrement.
        Case pTypeFichier = AD_STREAM_TYPE_TEXT
            pFichierADODB.WriteText Enregistrement
            pNbreEnregEcrits = pNbreEnregEcrits + 1
            pNbreOctectsEcrits = pNbreOctectsEcrits + Len(Enregistrement)
        ' Il n'est pas possible d'écrire un enregistrement dans un fichier binaire.
        Case pTypeFichier = AD_STREAM_TYPE_BINARY
            Err.Raise -133, "AdoDB.EcrireEnregistrement", "L'écriture d'un enregistrement dans un fichier binaire n'est pas possible."
    End Select
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Ecrire
' Rôle      : Ecriture de données (fichier binaire) dans le flux AdoDB.Stream
' Paramètre : Donnees (variant)
' Propriétés obligatoires :
'   - TypeFichier
' Résultat  : Ecriture du flux AdoDB.Stream
' Erreurs   : -134 fichier non ouvert
'             -135 Fichier texte invalide
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Ecrire(Donnees As Variant)
    
    Select Case True
        ' Accès impossible à un fichier non ouvert
        Case pStatutFichier <> OPENED_FILE
            Err.Raise -134, "AdoDB.Ecrire", "Le fichier n'a pas été ouvert."
        ' Ecrire le fichier binaire (en une seule fois)
        Case pTypeFichier = AD_STREAM_TYPE_BINARY
            pFichierADODB.Write Donnees
            pNbreOctectsEcrits = pNbreOctectsEcrits + Len(Donnees)
        ' Il n'est pas possible d'écrire des données brutes dans un fichier texte.
        Case pTypeFichier = AD_STREAM_TYPE_TEXT
            Err.Raise -135, "AdoDB.Ecrire", "L'écriture de données binaires dans fichier texte n'est pas possible."
    End Select
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : EnregistrerSous
' Rôle      : Enregistrer le flux AdoDB.stream dans un fichier physique avec écrasement
' Paramètre : N/A
' Propriétés obligatoires :
'   - NomFichier
'   - TypeFichier
'   - Encodage
' Résultat  : Fichier physique écrit
' Erreurs   : -136 fichier non ouvert
'             -137 Nom de fichier non renseigné
'             -138 type de fichier non défini
'-------------------------------------------------------------------------------------------------------------------------
Public Sub EnregistrerSous()

    Dim oFichierUtf8 As Object
    Dim lErreur As Long
    Dim sDescription As String
    Dim sSource As String
    Dim lPositionInitiale As Long

    On Error GoTo GestionErreur
    
    Select Case True
        Case pStatutFichier <> OPENED_FILE
            ' Accès impossible à un fichier non ouvert
            Err.Raise -136, "AdoDB.EnregistrerSous", "Le fichier n'a pas été ouvert."
        Case Trim$(pNomFichier) = ""
            Err.Raise -137, "AdoDB.EnregistrerSous", "Le nom du fichier n'est pas défini."
        Case pTypeFichier = NON_DEFINI
            Err.Raise -138, "AdoDB.EnregistrerSous", "Le type de fichier n'est pas défini."
        Case Else
            If pEncodageNum = AD_CHARSET_UTF_8 Then
                ' Création d'un flux pour le fichier UTF_8 sans BOM
                Set oFichierUtf8 = CreateObject("ADODB.STREAM")
                With oFichierUtf8
                    .Mode = AD_CONNECT_MODE_READ_WRITE
                    .Type = AD_STREAM_TYPE_BINARY
                    .Open
                End With
                With pFichierADODB
                    lPositionInitiale = pFichierADODB.Position
                    ' Ignorer les caractères du BOM
                    .Position = 3
                    ' Copier le contenu du flux dans le nouveau flux
                    .CopyTo oFichierUtf8
                    pFichierADODB.Position = lPositionInitiale
                End With
                With oFichierUtf8
                    .SaveToFile pNomFichier, AD_SAVE_OPTION_CREATE_OVER_WRITE
                End With
                Set oFichierUtf8 = Nothing
            Else
                pFichierADODB.SaveToFile pNomFichier, AD_SAVE_OPTION_CREATE_OVER_WRITE
            End If
    End Select

Nettoyage:

    ' Si l'objet oFichierUtf8 a été créé
    If Not oFichierUtf8 Is Nothing Then
        On Error Resume Next
        If oFichierUtf8.State = 1 Then
            oFichierUtf8.Close
        End If
        Set oFichierUtf8 = Nothing
        On Error GoTo 0
    End If
    
    If lErreur <> 0 Then
        Err.Raise lErreur, sSource, sDescription
    End If

    Exit Sub

GestionErreur:

    lErreur = Err.Number
    sDescription = Err.Description
    sSource = Err.Source
    Resume Nettoyage
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : fermer
' Rôle      : Fermer le flux AdoDB.Stream
' Paramètre : N/A
' Résultat  : Flux fermé
' Erreurs   : -139 fichier non ouvert
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Fermer()
    
    If pStatutFichier <> OPENED_FILE Then
        ' Accès impossible à un fichier non ouvert
        Err.Raise -139, "AdoDB.Fermer", "Le fichier n'a pas été ouvert."
    Else
        pFichierADODB.Close
        pStatutFichier = CLOSED_FILE
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : SelectionnerFichierEnregistrerSous
' Rôle      : Affiche la boite de dialogue qui permet de sélectionner le fichier afin d'enregistrer sous
' Paramètre : N/A
' Résultat  : renseigne le nom du fichier
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Public Sub SelectionnerFichierEnregistrerSous()

    With Application.FileDialog(msoFileDialogSaveAs)
        .AllowMultiSelect = False
        If pNomInitialFichier <> "" Then
            .InitialFileName = pNomInitialFichier
        End If
        .InitialView = msoFileDialogViewDetails
        .FilterIndex = pFileDialogSaveAsFilter
        ' Titre par défaut de la boîte de dialogue
        If pTitreBoiteDialogue = "" Then
            .Title = "Sélectionner le répertoire et saisir le nom du fichier à enregistrer sous"
        Else
            .Title = pTitreBoiteDialogue
        End If
        If .Show = -1 Then
            pNomFichier = .SelectedItems(1)
        Else
            pNomFichier = ""
        End If
    End With

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : SelectionnerFichier
' Rôle      : Affiche la boite de dialogue qui permet de sélectionner un fichier qui correspond aux filtres
' Paramètre : N/A
' Résultat  : renseigne le nom du fichier
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Public Sub SelectionnerFichier()

    ' Boite de dialogue de sélection d'un fichier
    With Application.FileDialog(msoFileDialogOpen)
        .AllowMultiSelect = False
        If pNomInitialFichier <> "" Then
            .InitialFileName = pNomInitialFichier
        End If
        .InitialView = msoFileDialogViewDetails
        .FilterIndex = pFileDialogOpenFilter
        ' Titre par défaut si non renseigné
        If pTitreBoiteDialogue = "" Then
            .Title = "Sélectionner le répertoire et le fichier"
        Else
            .Title = pTitreBoiteDialogue
        End If
        If .Show = -1 Then
            pNomFichier = .SelectedItems(1)
        Else
            pNomFichier = ""
        End If
    End With
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : SelectionnerRepertoire
' Rôle      : Affiche la boite de dialogue qui permet de sélectionner un répertoire
' Paramètre : N/A
' Résultat  : renseigne le répertoire
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Public Sub SelectionnerRepertoire()

    ' Boite de dialogue de sélection du répertoire
    With Application.FileDialog(msoFileDialogFolderPicker)
        .AllowMultiSelect = False
        If pNomInitialFichier <> "" Then
            .InitialFileName = pNomInitialFichier
        End If
        .InitialView = msoFileDialogViewDetails
        If pTitreBoiteDialogue = "" Then
            .Title = "Sélectionner le répertoire"
        Else
            .Title = pTitreBoiteDialogue
        End If
        ' Si aucun répertoire sélectionné alors fin du traitement
        If .Show = -1 Then
            pRepertoire = .SelectedItems(1)
        Else
            pRepertoire = ""
        End If
    End With

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : EstFichierVolumineux
' Rôle      : Indique si un fichier dépasse 4 Go (peut poser pb avec AdoDB.Stream)
' Propriété obligatoire :
'   - NomFichier
' Résultat  : Vrai si le fichier a une taille > 4 Go sinon Faux
' Erreurs   : -140 nom de fichier non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Public Function EstFichierVolumineux(Optional NomFichier As String) As Boolean
    
    Dim NomFichierLocal As String
    
    Select Case True
        Case Trim$(NomFichier) <> ""
            NomFichierLocal = NomFichier
        Case pNomFichier <> ""
            NomFichierLocal = pNomFichier
        Case Else
            Err.Raise -140, "AdoDB.EstFichierVolumineux", "Le nom du fichier n'est pas défini."
    End Select
    
    If LongueurFichier(NomFichierLocal) > 4400000000# Then
        EstFichierVolumineux = True
    Else
        EstFichierVolumineux = False
    End If

End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   :
' Rôle      : Retourne la longueur d'un fichier (en octets)
' Paramètre : NomFichiser (string)
' Propriétés facultatives :
'   - NomFichier
' Résultat  : taille du fichier
' Erreurs   : -141 nom de fichier non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Public Function LongueurFichier(Optional NomFichier As String) As Double

    Dim NomFichierLocal As String
    Dim oFileSystem As Object, oFichier As Object
    
    Select Case True
        Case Trim$(NomFichier) <> ""
            NomFichierLocal = NomFichier
        Case pNomFichier <> ""
            NomFichierLocal = pNomFichier
        Case Else
            Err.Raise -141, "AdoDB.LongueurFichier", "Le nom du fichier n'est pas défini."
    End Select

    Set oFileSystem = CreateObject("Scripting.FileSystemObject")
    Set oFichier = oFileSystem.GetFile(NomFichierLocal)
    LongueurFichier = oFichier.Size

End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : FichierExiste
' Rôle      : Vérifie si un fichier existe
' Paramètre : NomFichier (string)
' Propriétés facultatives :
'   - NomFichier
' Résultat  : Vrai si le fichier physique existe sinon Faux
' Erreurs   : -142 nom du fichier non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Public Function FichierExiste(Optional NomFichier As String) As Boolean
    
    Dim NomFichierLocal As String
    
    Select Case True
        Case Trim$(NomFichier) <> ""
            NomFichierLocal = NomFichier
        Case pNomFichier <> ""
            NomFichierLocal = pNomFichier
        Case Else
            Err.Raise -142, "AdoDB.FichierExiste", "Le nom du fichier n'est pas défini."
    End Select

    FichierExiste = Dir$(NomFichierLocal, vbNormal) <> ""

End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : RepertoireExiste
' Rôle      : Vérifie si un répertoire existe
' Paramètre : Repertoire (string)
' Propriétés facultatives :
'   - Repertoire
' Résultat  : Vrai si le répertoire existe sinon Faux
' Erreurs   : -143 nom du répertoire non renseigné
'-------------------------------------------------------------------------------------------------------------------------
Public Function RepertoireExiste(Optional Repertoire As String) As Boolean
    
    Dim NomRepertoire As String
    
    Select Case True
        Case Trim$(Repertoire) <> ""
            NomRepertoire = Repertoire
        Case pRepertoire <> ""
            NomRepertoire = pRepertoire
        Case Else
            Err.Raise -143, "AdoDB.RepertoireExiste", "Le nom du répertoire n'est pas défini."
    End Select

    RepertoireExiste = Dir$(NomRepertoire, vbDirectory) <> ""

End Function

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : ConvertirUrlSharePoint
' Rôle      : Convertit un nom de chemin défini par une URL OneDrive ou SharePoint vers un nom de chemin Windows
' Paramètre : Chemin (string)
' Étapes    :
'   1. Convertit les URL de type Sharepoint
'   2. Convertit les URL des espaces de travail partagés
'   3. Convertit les URL de OneDrive personnel
' Résultat  : Chemin du fichier au format Windows
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Private Function ConvertirUrlSharePoint(Chemin As String) As String

    Dim sListeDossiers() As String, iNbDossiers As Integer, lPosDoc As Long, Repertoire As String
    
    ' Si le chemin du fichier commence par http
    If StrComp(Left$(Chemin, 4), "http") = 0 Then
        Chemin = LCase$(Chemin)
        Select Case True
        ' Espace personnel sur SharePoint (i.e. OneDrive Commercial)
        Case Chemin Like "https://*-my.sharepoint.com/personal/*"
            ' Recherche la chaîne "/Documents/documents" afin d'obtenir le début de l'arborescence dans le dossier des documents
            lPosDoc = InStr(1, Chemin, "/Documents/Documents/") + Len("/Documents")
            ' Le répertoire local est récupéré à partir du 2ème /Documents
            Repertoire = Mid$(Chemin, lPosDoc, Len(Chemin) - lPosDoc + 1)
            ConvertirUrlSharePoint = Environ("OneDriveCommercial") & Replace$(Repertoire, "/", "\")
        ' Espace de travail partagé
        Case Chemin Like "https://weshare*"
            sListeDossiers = Split(Chemin, "/")
            ConvertirUrlSharePoint = "\\" & sListeDossiers(2) & "@SSL\DavWWWRoot"
            For iNbDossiers = 3 To UBound(sListeDossiers)
                ConvertirUrlSharePoint = ConvertirUrlSharePoint & "\" & sListeDossiers(iNbDossiers)
            Next iNbDossiers
        Case Chemin Like "https://d.docs.live.net/*"
            ' Recherche la chaîne "/documents" afin d'obtenir le début de l'arborescence dans le dossier des documents
            lPosDoc = InStr(1, Chemin, "/Documents/")
            ' Le répertoire local est récupéré à partir du 2ème /Documents
            Repertoire = Mid$(Chemin, lPosDoc, Len(Chemin) - lPosDoc + 1)
            ConvertirUrlSharePoint = Environ("OneDrive") & Replace$(Repertoire, "/", "\")
        End Select
    Else
        ConvertirUrlSharePoint = Chemin
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Extension
' Rôle      : Retourne l'extension du fichier
' Paramètre : N/A
' Résultat  : Extension du fichier
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Public Function extension() As String
    
    Dim lPosPt As Long
    
    lPosPt = InStrRev(pNomFichier, ".")
    If lPosPt > 0 Then
        extension = LCase$(Right$(pNomFichier, Len(pNomFichier) - lPosPt))
    Else
        extension = ""
    End If
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Class_Initialize
' Rôle      : Création des objets ADODB.Stream et le dictionnaire des encodages.
' Paramètre : N/A
' Étapes    :
'   1. Création d'n objet AdoDB.stream
'   2. Ajout des enum des encodages dans un dictionnaire
'   3. Initialisation des compteurs
' Résultat  : Flux AdoDB.stream créé, liste des encodages prédéfinie
' Erreurs   : N/A
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Initialize()
  
    ' Création d'un objet ADODB
    Set pFichierADODB = CreateObject("ADODB.STREAM")
    
    ' Fichier pas encore ouvert
    pStatutFichier = UNDEFINED_FILE_STATUS
    pNbreEnregLus = 0
    pNbreEnregEcrits = 0
    pNbreOctectsEcrits = 0
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Procédure : Class_Terminate
' Rôle      : Libère proprement les objets internes.
'-------------------------------------------------------------------------------------------------------------------------
Private Sub Class_Terminate()

    Set pFichierADODB = Nothing

End Sub
