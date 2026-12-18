# The certificate that signs Frazaro's installer and the uninstaller it
# installs, and what a signed file must show (DI.7).
#
# installer\sign_installer.ps1 signs by this file and checks by it;
# installer\build_installer.ps1 and tools\release.ps1 check through that
# script. The certificate is this file's to name: when the certificate
# changes, this file changes and no script does.
#
# Today it names the test certificate, which this PC issued to itself.
# Windows does not trust it, and the Microsoft Store's policy 10.2.9 asks
# for one that Windows does. The two kinds that are, each a change to the
# six lines below:
#
#   A certificate bought from a certificate authority, its key on a token
#   or in this account's store:
#       Certificate     = '/sha1 <its thumbprint>'
#       TimestampServer = '<the authority's RFC 3161 address>'
#       Subject         = '<its subject>'
#       Thumbprint      = '<its thumbprint>'
#       Trusted         = $true
#       Timestamped     = $true
#
#   A signing service whose certificates last days (Azure Artifact
#   Signing's do), so that no thumbprint can be kept here and the time
#   stamp is what keeps a signature good after them:
#       Certificate     = '/dlib "<the service's signing DLL>" /dmdf "<its settings file>"'
#       TimestampServer = '<the service's RFC 3161 address>'
#       Subject         = '<its subject>'
#       Thumbprint      = ''
#       Trusted         = $true
#       Timestamped     = $true
#
# A subject is written as the check prints it: sign one file, and the
# refusal says the subject it found beside the one this file expects.
@{
    # What signtool is told, to pick the certificate it signs with.
    Certificate     = '/sha1 CCFC8173043A246A1B7678BA9409B76EFEE1DE77'

    # The RFC 3161 time stamp server signtool asks, or '' for none. With
    # one, a build reaches the network: one request for each file signed.
    TimestampServer = ''

    # What a signed file must show. A subject alone is a name, which any
    # certificate made with that name carries, so one of the next two must
    # hold it to more: the thumbprint of the one certificate, or Windows
    # following the certificate to a root it trusts.
    Subject         = 'CN=Frazaro Dev Signing'
    Thumbprint      = 'CCFC8173043A246A1B7678BA9409B76EFEE1DE77'
    Trusted         = $false
    Timestamped     = $false
}
