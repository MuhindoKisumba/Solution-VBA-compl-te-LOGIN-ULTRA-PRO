Option Explicit

' =========================
' VARIABLES GLOBALES
' =========================
Public conn As Object
Public currentUserID As Long
Public currentUserNom As String
Public currentUserRole As String
Public isAuthenticated As Boolean
Public loginAttempts As Integer
Public lastAttemptTime As Date

Const MAX_ATTEMPTS As Integer = 3
Const LOCK_TIME_MINUTES As Integer = 5
Const SESSION_TIMEOUT_MINUTES As Integer = 30

' =========================
' CONNEXION DB
' =========================
Sub ConnectDB()

    Set conn = CreateObject("ADODB.Connection")
    
    conn.ConnectionString = "Driver={PostgreSQL Unicode};" & _
                            "Server=localhost;" & _
                            "Port=5432;" & _
                            "Database=logistique;" & _
                            "Uid=postgres;" & _
                            "Pwd=1234;"
    
    conn.Open

End Sub

' =========================
' HASH SHA256 (API WINDOWS)
' =========================
Function SHA256(ByVal text As String) As String

    Dim obj As Object
    Dim bytes() As Byte
    Dim hash() As Byte
    Dim i As Integer
    
    Set obj = CreateObject("System.Security.Cryptography.SHA256Managed")
    
    bytes = StrConv(text, vbFromUnicode)
    hash = obj.ComputeHash_2(bytes)
    
    For i = 0 To UBound(hash)
        SHA256 = SHA256 & LCase(Right("0" & Hex(hash(i)), 2))
    Next i

End Function

' =========================
' PROTECTION SQL (BASIQUE)
' =========================
Function SafeSQL(value As String) As String
    SafeSQL = Replace(value, "'", "''")
End Function

' =========================
' LOGIN ULTRA SECURISE
' =========================
Function LoginUser(email As String, password As String) As Boolean

    Dim rs As Object
    Dim sql As String
    Dim hashedPwd As String
    
    '  Blocage brute force
    If loginAttempts >= MAX_ATTEMPTS Then
        If DateDiff("n", lastAttemptTime, Now) < LOCK_TIME_MINUTES Then
            MsgBox "Compte bloqué temporairement (" & LOCK_TIME_MINUTES & " min)", vbCritical
            Exit Function
        Else
            loginAttempts = 0
        End If
    End If
    
    Set rs = CreateObject("ADODB.Recordset")
    
    hashedPwd = SHA256(password)
    
    sql = "SELECT id, nom, role FROM logistique.utilisateurs WHERE email = '" & SafeSQL(email) & "' AND mot_de_passe = '" & hashedPwd & "'"
    
    rs.Open sql, conn
    
    If Not rs.EOF Then
        
        currentUserID = rs("id")
        currentUserNom = rs("nom")
        currentUserRole = rs("role")
        isAuthenticated = True
        
        loginAttempts = 0
        
        MsgBox "Bienvenue " & currentUserNom & " [" & currentUserRole & "]", vbInformation
        
        Call LogSecurity("LOGIN SUCCESS")
        
        LoginUser = True
        
        Call StartSessionTimer
        
    Else
        
        loginAttempts = loginAttempts + 1
        lastAttemptTime = Now
        
        Call LogSecurity("LOGIN FAILED")
        
        MsgBox "Erreur login (" & loginAttempts & "/" & MAX_ATTEMPTS & ")", vbCritical
        
        LoginUser = False
        
    End If
    
    rs.Close

End Function

' =========================
' LOGOUT
' =========================
Sub LogoutUser()

    If isAuthenticated Then
        Call LogSecurity("LOGOUT")
    End If
    
    currentUserID = 0
    currentUserNom = ""
    currentUserRole = ""
    isAuthenticated = False
    
    MsgBox "Session terminée"

End Sub

' =========================
' CREER UTILISATEUR SECURISE
' =========================
Sub CreateUser(nom As String, email As String, password As String, role As String)

    Dim sql As String
    Dim hashedPwd As String
    
    hashedPwd = SHA256(password)
    
    sql = "INSERT INTO logistique.utilisateurs (nom, email, mot_de_passe, role) VALUES (" & _
          "'" & SafeSQL(nom) & "', '" & SafeSQL(email) & "', '" & hashedPwd & "', '" & SafeSQL(role) & "')"
    
    conn.Execute sql
    
    MsgBox "Utilisateur sécurisé créé !"

End Sub

' =========================
' ROLE BASED ACCESS (RBAC)
' =========================
Function CheckAccess(requiredRole As String) As Boolean

    If Not isAuthenticated Then
        MsgBox "Connexion requise", vbExclamation
        Exit Function
    End If
    
    If currentUserRole <> requiredRole Then
        MsgBox "Accès refusé (" & currentUserRole & ")", vbCritical
        Call LogSecurity("ACCESS DENIED")
        Exit Function
    End If
    
    CheckAccess = True

End Function

' =========================
' SESSION TIMEOUT
' =========================
Sub StartSessionTimer()

    Application.OnTime Now + TimeValue("00:" & SESSION_TIMEOUT_MINUTES & ":00"), "SessionExpired"

End Sub

Sub SessionExpired()

    If isAuthenticated Then
        MsgBox "Session expirée", vbExclamation
        Call LogoutUser
    End If

End Sub

' =========================
' LOGS SECURITE AVANCES
' =========================
Sub LogSecurity(actionName As String)

    Dim sql As String
    
    sql = "INSERT INTO logistique.audit_logs (utilisateur_id, action) VALUES (" & _
          IIf(currentUserID = 0, "NULL", currentUserID) & ", '" & actionName & " | IP:LOCAL | TIME:" & Now & "')"
    
    conn.Execute sql

End Sub

' =========================
' LOGIN INTERFACE
' =========================
Sub SecureLogin()

    Dim email As String
    Dim password As String
    
    Call ConnectDB
    
    email = InputBox("Email :")
    password = InputBox("Mot de passe :")
    
    If LoginUser(email, password) Then
        Sheets("Dashboard").Activate
    End If

End Sub

' =========================
' ACTION SECURISEE EXEMPLE
' =========================
Sub DeleteProduitSecure()

    If Not CheckAccess("admin") Then Exit Sub
    
    conn.Execute "DELETE FROM logistique.produits WHERE id = 1"
    
    Call LogSecurity("DELETE PRODUIT")
    
    MsgBox "Produit supprimé"

End Sub

' =========================
' DETECTION ACTIVITE SUSPECTE
' =========================
Sub DetectSuspiciousActivity()

    If loginAttempts >= MAX_ATTEMPTS Then
        MsgBox " Activité suspecte détectée !", vbCritical
    End If

End Sub

' =========================
' AUTO START
' =========================
Sub AutoStart()

    Call SecureLogin

End Sub
