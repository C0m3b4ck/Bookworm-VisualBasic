Attribute VB_Name = "cryptography_manager"
Public Function MD5Hash(ByVal S As String) As String
    MD5Hash = CryptoMd5Text(S)
End Function
