Attribute VB_Name = "Adodb_DialogBox"
'
' https://github.com/VBA-Outils/ADODB
'
' Fonctions génériques VBA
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
' +---------+------------+-----------------------------------------------------------------------------------------------+

'-------------------------------------------------------------------------------------------------------------------------
' Affichage des boites de dialogue pour sélectionner / saisir un nuom de fichier
'-------------------------------------------------------------------------------------------------------------------------

' +--------------------------------+-------------------------------------------------------------------------------------+
' | Fonction / Procédure           | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | OuvrirBoiteDialogueFichier     | Afficher une boite de dialogue afin de sélectionner un nom de fichier               |
' +--------------------------------+-------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

'-------------------------------------------------------------------------------------------------------------------------
' Enum de choix du type de boite de dialogue à afficher
'-------------------------------------------------------------------------------------------------------------------------
Public Enum TypeBoiteDialogueEnum
    BOITE_DIALOGUE_SELECTIONNER_FICHIER = 1
    BOITE_DIALOGUE_ENREGISTRER_SOUS = 2
    BOITE_DIALOGUE_APPLICATION_ENREGISTRER_SOUS = 3
    BOITE_DIALOGUE_SELECTIONNER_REPERTOIRE = 4
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : OuvrirBoiteDialogueFichier
' Rôle      : Ouvrir une boite de dialogue Excel afin de sélectionner des fichiers / répertoires
' Paramètre : TypeBoiteDialogue (TypeBoiteDialogueEnum) -> Type de boite de dialogue à afficher
'             NomFichier (String) -> Répertoire et nom du fichier à pré-sélectionner
'             FileDialogSaveAsFilter (SaveAsFilterIndexEnum) -> Numéro du filtre Excel pour enregistrer sous
'             FileFilter (String) -> Filtre à appliquer aux fichiers
' Résultat  : Nom du fichier sélectionné retourné
'-------------------------------------------------------------------------------------------------------------------------
Public Function OuvrirBoiteDialogueFichier(TypeBoiteDialogue As TypeBoiteDialogueEnum, Chemin As String, Optional FileDialogSaveAsFilter As SaveAsFilterIndexEnum, Optional FileDialogOpenFilter As OpenFilterIndexEnum, Optional FileFilter As String) As String

    Dim FichierAdodb As ADODB, Fichier As Variant
    
    Select Case TypeBoiteDialogue
        ' Boite de dialogue de sélection d'un nom de fichier avec un filtre Excel sur le type de fichier
        Case BOITE_DIALOGUE_SELECTIONNER_FICHIER
            Set FichierAdodb = New ADODB
            With FichierAdodb
                .NomInitialFichier = Chemin
                .FileDialogOpenFilter = FileDialogOpenFilter
                .TitreBoiteDeDialogue = "Sélectionner le nom du fichier"
                .SelectionnerFichier
                OuvrirBoiteDialogueFichier = .NomFichier
            End With
            Set FichierAdodb = Nothing
            ' Boite de dialogue de saisie d'un nom de fichier avec un filtre Excel sur le type de fichier
        Case BOITE_DIALOGUE_ENREGISTRER_SOUS
            Set FichierAdodb = New ADODB
            With FichierAdodb
                .NomInitialFichier = Chemin
                .FileDialogSaveAsFilter = FileDialogSaveAsFilter
                .TitreBoiteDeDialogue = "Sélectionner le nom du fichier"
                .SelectionnerFichierEnregistrerSous
                OuvrirBoiteDialogueFichier = .NomFichier
            End With
            Set FichierAdodb = Nothing
        ' Boite de dialogue de sélection d'un nom de fichier avec un filtre personnalisé
        Case BOITE_DIALOGUE_APPLICATION_ENREGISTRER_SOUS
            Fichier = Application.GetSaveAsFilename(InitialFileName:=Chemin, _
                      FileFilter:=FileFilter, FilterIndex:=1, Title:="Sélectionner le nom du fichier")
            If Fichier <> False Then
                OuvrirBoiteDialogueFichier = Fichier
            End If
        ' Boite de dialogue de sélection d'un répertoire
        Case BOITE_DIALOGUE_SELECTIONNER_REPERTOIRE
            Set FichierAdodb = New ADODB
            With FichierAdodb
                .NomInitialFichier = Chemin
                .TitreBoiteDeDialogue = "Sélectionner le répertoire"
                .SelectionnerRepertoire
                OuvrirBoiteDialogueFichier = .Repertoire
            End With
            Set FichierAdodb = Nothing
    End Select

End Function
