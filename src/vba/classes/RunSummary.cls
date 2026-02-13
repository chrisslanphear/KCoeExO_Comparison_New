VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RunSummary"
Option Explicit

Public RunId As String
Public RunTimestamp As Date
Public InternalTableName As String
Public InternalFileName As String
Public InternalFileTimestamp As Date
Public ExternalSourceId As String
Public ExternalFileName As String
Public InternalCount As Long
Public ExternalCount As Long
Public MatchedCount As Long
Public AmbiguousCount As Long
Public NoMatchCount As Long
Public DurationSeconds As Double
Public Mode As String
Public ReviewRequired As Boolean
Public ReviewFlagCount As Long
Public ReviewFlagSummary As String
