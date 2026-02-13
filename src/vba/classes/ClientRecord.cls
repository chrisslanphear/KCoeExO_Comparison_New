VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ClientRecord"
Option Explicit

Public SourceId As String
Public SourceType As String
Public RecordId As String
Public StableRowKey As String
Public ClientNameRaw As String
Public ClientNameNorm As String
Public Address1Raw As String
Public Address1Norm As String
Public CityRaw As String
Public CityNorm As String
Public StateRaw As String
Public StateNorm As String
Public ZipRaw As String
Public Zip5 As String
Public ServiceType As String
Public SourceSystem As String
Public NameKey As String
Public AddrKey As String
Public CombinedKey As String
Public TaxIdMasked As String
Public TaxIdLast4 As String
