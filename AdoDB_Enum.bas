Attribute VB_Name = "AdoDB_Enum"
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
' AdoDB_Enum : Enum pour gérer des flux ADODB
'-------------------------------------------------------------------------------------------------------------------------

Option Explicit
Option Compare Text

'-------------------------------------------------------------------------------------------------------------------------
' Enum du séparateur de lignes
'-------------------------------------------------------------------------------------------------------------------------
Public Enum LineSeparatorsEnum
    AD_LINE_SEPARATOR_CR_LF = -1                  ' Par défaut, Retour Chariot et Ligne Suivante (adCrLf)
    AD_LINE_SEPARATOR_LF = 10                     ' Ligne Suivante (adLf)
    AD_LINE_SEPARATOR_CR = 13                     ' Retour Chariot (adCr)
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum des encodages utilisés pour les fichiers
'-------------------------------------------------------------------------------------------------------------------------
Public Enum CharsetEnum
    AD_CHARSET_LATIN_1 = 1
    AD_CHARSET_LATIN_2 = 2
    AD_CHARSET_LATIN_4 = 3
    AD_CHARSET_CYRILLIQUE = 4
    AD_CHARSET_GREC = 5
    AD_CHARSET_LATIN_5 = 6
    AD_CHARSET_COREEN = 7
    AD_CHARSET_UTF_7 = 8
    AD_CHARSET_UTF_8 = 9
    AD_CHARSET_UTF_8_BOM = 10
    AD_CHARSET_CP_1250 = 11
    AD_CHARSET_CP_1251 = 12
    AD_CHARSET_CP_1252 = 13
    AD_CHARSET_ARABE = 15
    AD_CHARSET_AUTRE = 16
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum du type de fichier
'-------------------------------------------------------------------------------------------------------------------------
Public Enum StreamTypeEnum
    AD_STREAM_TYPE_BINARY = 1             ' Fichier Binaire (adTypeBinary)
    AD_STREAM_TYPE_TEXT = 2               ' Fichier Texte (adTypetext)
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum du mode d'accès au fichier
'-------------------------------------------------------------------------------------------------------------------------
Public Enum ConnectModeEnum
    AD_CONNECT_MODE_READ = 1               ' Ouverture en lecture du fichier (adModeRead)
    AD_CONNECT_MODE_WRITE = 2              ' Ouverture en écriture du fichier (adModeWrite)
    AD_CONNECT_MODE_READ_WRITE = 3         ' Ouverture en lecture / écriture du fichier (adModeReadWrite)
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum des filtres proposés lors de l'enregistrement sous dans Excel
'-------------------------------------------------------------------------------------------------------------------------
Public Enum SaveAsFilterIndexEnum
    AD_SAVE_OPTION_AS_FILTER_XLSX = 1            ' Classeur Excel
    AD_SAVE_OPTION_AS_FILTER_XLSM = 2            ' Classeur Excel prenant en charge les macros
    AD_SAVE_OPTION_AS_FILTER_XLSB = 3            ' Classeur Excel binaire
    AD_SAVE_OPTION_AS_FILTER_XLS = 4             ' Classeur Excel 97-2003
    AD_SAVE_OPTION_AS_FILTER_COMA = 5            ' CSV UTF-8 (délimité par des virgules)
    AD_SAVE_OPTION_AS_FILTER_XML = 6             ' Données XML
    AD_SAVE_OPTION_AS_FILTER_XLTX = 9            ' Modèle Excel
    AD_SAVE_OPTION_AS_FILTER_XLTM = 10           ' Modèle Excel prenant en charge les macros
    AD_SAVE_OPTION_AS_FILTER_CSV_TAB = 12        ' CSV (séparateur : tabulation)
    AD_SAVE_OPTION_AS_FILTER_TXT_UNICODE = 13    ' Texte unicode
    AD_SAVE_OPTION_AS_FILTER_CSV_SEMICOLON = 16  ' CSV (séparateur : point-virgule)
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum des filtres proposés lors de l'ouverture d'un fichier dans Excel
'-------------------------------------------------------------------------------------------------------------------------
Public Enum OpenFilterIndexEnum
    AD_OPEN_FILTER_ALL = 1                ' Tous les fichiers (*.*)
    AD_OPEN_FILTER_ALL_XLS = 2            ' Tous les fichiers Excel (*.xl*, *.htm*, *.mht*)
    AD_OPEN_FILTER_XLS = 3                ' Fichiers Excel (*.xl*)
    AD_OPEN_FILTER_WEB = 4                ' Pages Web (*.htm*, *.mhtm*)
    AD_OPEN_FILTER_XML = 5                ' Données XML
    AD_OPEN_FILTER_TXT = 6                ' Fichiers texte (*.prn, *.txt, *.csv)
    AD_OPEN_FILTER_BDD = 7                ' Sources de données (*.odc,*..udl,*.acc*, ...)
    AD_OPEN_FILTER_ACCESS = 8             ' Base de données Access (*.acc*,...)
    AD_OPEN_FILTER_REQUETES = 9           ' Fichiers de requêtes (*.iqy,*.dqy,...)
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum de la méthode de lecture d'un fichier
'-------------------------------------------------------------------------------------------------------------------------
Public Enum StreamReadEnum
    AD_STREAM_READ_ALL = -1               ' Lit l'intégralité du fichier. C’est la seule valeur valide s'il s'agit d'un fichier binaire. (adReadAll)
    AD_STREAM_READ_LINE = -2              ' Lit l'enregistrement suivant (jusqu'au prochain séparateur de lignes ou la fin de fichier). (adReadLine)
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Enum de l'enregistrement d'un fichier avec écrasement ou non
'-------------------------------------------------------------------------------------------------------------------------
Public Enum SaveOptionsEnum
    AD_SAVE_OPTION_CREATE_NOT_EXIST = 1   ' adSaveCreateNotExist
    AD_SAVE_OPTION_CREATE_OVER_WRITE = 2  ' adSaveCreateOverWrite
End Enum

'-------------------------------------------------------------------------------------------------------------------------
' Fonction  : Convertir l'encodage de l'enum vers une chaîne ou inversement
'-------------------------------------------------------------------------------------------------------------------------
Public Function ConvertirCharsetAdodb(CharSet As Variant) As Variant

    Const AD_ENCODAGE_LIB_LATIN_1 = "iso-8859-1"
    Const AD_ENCODAGE_LIB_LATIN_2 = "iso-8859-2"
    Const AD_ENCODAGE_LIB_LATIN_4 = "iso-8859-4"
    Const AD_ENCODAGE_LIB_CYRILLIQUE = "iso-8859-5"
    Const AD_ENCODAGE_LIB_GREC = "iso-8859-7"
    Const AD_ENCODAGE_LIB_LATIN_5 = "iso-8859-9"
    Const AD_ENCODAGE_LIB_COREEN = "ks_c_5601-1987"
    Const AD_ENCODAGE_LIB_UTF_7 = "utf-7"
    Const AD_ENCODAGE_LIB_UTF_8 = "utf-8"
    Const AD_ENCODAGE_LIB_CP_1250 = "Windows-1250"
    Const AD_ENCODAGE_LIB_CP_1251 = "Windows-1251"
    Const AD_ENCODAGE_LIB_CP_1252 = "windows-1252"
    Const AD_ENCODAGE_LIB_ARABE = "iso-8859-6"
    Const AD_ENCODAGE_LIB_AUTRE = "Autre"

    If VBA.VarType(CharSet) = vbString Then
        Select Case CharSet
            Case AD_ENCODAGE_LIB_LATIN_1
                ConvertirCharsetAdodb = AD_CHARSET_LATIN_1
            Case AD_ENCODAGE_LIB_LATIN_2
                ConvertirCharsetAdodb = AD_CHARSET_LATIN_2
            Case AD_ENCODAGE_LIB_LATIN_4
                ConvertirCharsetAdodb = AD_CHARSET_LATIN_4
            Case AD_ENCODAGE_LIB_CYRILLIQUE
                ConvertirCharsetAdodb = AD_CHARSET_CYRILLIQUE
            Case AD_ENCODAGE_LIB_GREC
                ConvertirCharsetAdodb = AD_CHARSET_GREC
            Case AD_ENCODAGE_LIB_LATIN_5
                ConvertirCharsetAdodb = AD_CHARSET_LATIN_5
            Case AD_ENCODAGE_LIB_COREEN
                ConvertirCharsetAdodb = AD_CHARSET_COREEN
            Case AD_ENCODAGE_LIB_UTF_7
                ConvertirCharsetAdodb = AD_CHARSET_UTF_7
            Case AD_ENCODAGE_LIB_UTF_8
                ConvertirCharsetAdodb = AD_CHARSET_UTF_8
            Case AD_ENCODAGE_LIB_CP_1250
                ConvertirCharsetAdodb = AD_CHARSET_CP_1250
            Case AD_ENCODAGE_LIB_CP_1251
                ConvertirCharsetAdodb = AD_CHARSET_CP_1251
            Case AD_ENCODAGE_LIB_CP_1252
                ConvertirCharsetAdodb = AD_CHARSET_CP_1252
            Case AD_ENCODAGE_LIB_ARABE
                ConvertirCharsetAdodb = AD_CHARSET_ARABE
            Case AD_ENCODAGE_LIB_AUTRE
                ConvertirCharsetAdodb = AD_CHARSET_AUTRE
            Case Else
                ConvertirCharsetAdodb = 0
        End Select
    Else
        Select Case CharSet
            Case AD_CHARSET_LATIN_1
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_LATIN_1
            Case AD_CHARSET_LATIN_2
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_LATIN_2
            Case AD_CHARSET_LATIN_4
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_LATIN_4
            Case AD_CHARSET_CYRILLIQUE
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_CYRILLIQUE
            Case AD_CHARSET_GREC
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_GREC
            Case AD_CHARSET_LATIN_5
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_LATIN_5
            Case AD_CHARSET_COREEN
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_COREEN
            Case AD_CHARSET_UTF_7
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_UTF_7
            Case AD_CHARSET_UTF_8
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_UTF_8
            Case AD_CHARSET_UTF_8_BOM
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_UTF_8
            Case AD_CHARSET_CP_1250
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_CP_1250
            Case AD_CHARSET_CP_1251
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_CP_1251
            Case AD_CHARSET_CP_1252
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_CP_1252
            Case AD_CHARSET_ARABE
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_ARABE
            Case AD_CHARSET_AUTRE
                ConvertirCharsetAdodb = AD_ENCODAGE_LIB_AUTRE
            Case Else
                ConvertirCharsetAdodb = ""
        End Select
    End If
    
End Function
