VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MatchResult"
Option Explicit

Public RunId As String
Public InternalSourceId As String
Public InternalRecordId As String
Public InternalStableRowKey As String
Public ExternalSourceId As String
Public ExternalRecordId As String
Public ExternalStableRowKey As String
Public MatchReason As String
Public MatchScore As Double
Public KeysUsed As String
Public Notes As String
Public IsPrimaryMatch As Boolean
