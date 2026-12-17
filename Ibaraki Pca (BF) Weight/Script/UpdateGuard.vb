Imports System.IO
Imports System.Net
Imports System.Security.Cryptography

''' <summary>
''' Safe update check: compares versions, limits waiting on the network and checks the installer's SHA-256.
''' </summary>
Friend Module UpdateGuard
    ''' <summary>
    ''' Network timeout for the update check, in milliseconds.
    ''' </summary>
    Friend Const UPD_TIMEOUT_MS As Integer = 10000

    ''' <summary>
    ''' A newer version found on the update server.
    ''' </summary>
    Friend NotInheritable Class UpdateInfo
        Friend Property NewVersion As Version
        Friend Property Url As Uri
        Friend Property Sha256 As String
    End Class

    ''' <summary>
    ''' WebClient whose requests give up after UPD_TIMEOUT_MS.
    ''' </summary>
    Friend NotInheritable Class TimedWebClient
        Inherits WebClient

        Protected Overrides Function GetWebRequest(address As Uri) As WebRequest
            Dim req = MyBase.GetWebRequest(address)
            req.Timeout = UPD_TIMEOUT_MS
            Dim http = TryCast(req, HttpWebRequest)
            If http IsNot Nothing Then
                http.ReadWriteTimeout = UPD_TIMEOUT_MS
            End If
            Return req
        End Function
    End Class

    ''' <summary>
    ''' Look for a newer version. Any network or format problem means no update.
    ''' </summary>
    ''' <param name="info">The update, when one is found.</param>
    ''' <returns>True when a newer, well-formed update is available.</returns>
    Friend Function TryGetUpdate(ByRef info As UpdateInfo) As Boolean
        info = Nothing
        Try
            Dim current = ParseVer(My.Resources.app_ver)
            If current Is Nothing Then
                Return False
            End If
            Using wc As New TimedWebClient
                Dim remote = ParseVer(wc.DownloadString(My.Resources.link_ver))
                If remote Is Nothing OrElse remote <= current Then
                    Return False
                End If
                Dim url As Uri = Nothing
                If Not Uri.TryCreate(wc.DownloadString(My.Resources.link_app).Trim(), UriKind.Absolute, url) OrElse Not IsTrustedMsiUrl(url) Then
                    Return False
                End If
                Dim sha = wc.DownloadString(My.Resources.link_ver.Replace("/ver/", "/sha/")).Trim().ToLowerInvariant()
                If Not IsSha256(sha) Then
                    Return False
                End If
                info = New UpdateInfo With {.NewVersion = remote, .Url = url, .Sha256 = sha}
                Return True
            End Using
        Catch ex As Exception
            Return False
        End Try
    End Function

    ''' <summary>
    ''' Check a downloaded file against its expected SHA-256.
    ''' </summary>
    ''' <param name="path">File path.</param>
    ''' <param name="expected">Expected SHA-256, hex.</param>
    ''' <returns>True when the file exists and matches.</returns>
    Friend Function IsFileSha256(path As String, expected As String) As Boolean
        Try
            Using fs = File.OpenRead(path), hasher = SHA256.Create()
                Dim actual = BitConverter.ToString(hasher.ComputeHash(fs)).Replace("-", "")
                Return String.Equals(actual, expected, StringComparison.OrdinalIgnoreCase)
            End Using
        Catch ex As Exception
            Return False
        End Try
    End Function

    ''' <summary>
    ''' Parse a version like 22.11.24; missing parts count as 0.
    ''' </summary>
    Private Function ParseVer(text As String) As Version
        Dim v As Version = Nothing
        If text Is Nothing OrElse Not Version.TryParse(text.Trim(), v) Then
            Return Nothing
        End If
        Return New Version(v.Major, v.Minor, Math.Max(v.Build, 0), Math.Max(v.Revision, 0))
    End Function

    ''' <summary>
    ''' Only installers attached to a Tynab release on GitHub are accepted.
    ''' </summary>
    Private Function IsTrustedMsiUrl(url As Uri) As Boolean
        Dim path = url.AbsolutePath
        Return url.Scheme = Uri.UriSchemeHttps AndAlso
            String.Equals(url.Host, "github.com", StringComparison.OrdinalIgnoreCase) AndAlso
            path.StartsWith("/Tynab/", StringComparison.Ordinal) AndAlso
            path.Contains("/releases/download/") AndAlso
            path.EndsWith(".msi", StringComparison.OrdinalIgnoreCase)
    End Function

    ''' <summary>
    ''' True for 64 hex characters.
    ''' </summary>
    Private Function IsSha256(text As String) As Boolean
        If text.Length <> 64 Then
            Return False
        End If
        For Each c In text
            If Not Uri.IsHexDigit(c) Then
                Return False
            End If
        Next
        Return True
    End Function
End Module
