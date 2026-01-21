Attribute VB_Name = "Variables"
Option Explicit

'Public pa_LA(3, 12) As String '7-7-08
Public pa_LA(50, 13) As String
'Public pa_OI(10, 10) As String '7-7-08
Public pa_OI(50, 10) As String
Public pRights(3, 1) As String
Public pn_Owner As String
Public oCon_Svr As ADODB.Connection
Public oCon_Svrb As ADODB.Connection
Public pOwnerLkp As Long
Public pUser As String
Public pMask As String
Public pFnd As String

