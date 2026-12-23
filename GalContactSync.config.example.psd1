@{
    TenantId              = '00000000-0000-0000-0000-000000000000'
    ClientId              = '00000000-0000-0000-0000-000000000000'
    CertificateThumbprint = '0000000000000000000000000000000000000000'
    Organization          = 'contoso.onmicrosoft.com'

    Profiles = @(
        @{
            Name         = 'Company'
            Source       = @{ AddressList = 'All Employees' }        # or @{ GAL = $true } or @{ Filter = "Department -eq 'IT'" }
            Types        = 'UserMailbox', 'MailUser', 'MailContact'
            Exclude      = @('svc-*@contoso.com')
            TargetGroup  = 'galsync-targets@contoso.com'             # direct members
            # TargetMailboxes = @('anna@contoso.com')                # in addition, or instead of the group

            # Below = 'Contacts', Path = ''          -> the built-in Contacts folder itself
            # Below = 'Contacts', Path = 'Company'   -> subfolder of Contacts
            # Below = 'Mailbox',  Path = 'Company'   -> separate contact folder next to Contacts
            # Path may have several levels: 'Company\Germany'
            TargetFolder = @{ Below = 'Contacts'; Path = 'Company' }

            DeleteMissing = $true                                    # $false: contacts that left the source stay in the mailbox
            Fields       = 'Standard'                                # or a list: 'displayName', 'mail', 'mobilePhone'
            Photos       = $false                                    # $true: also copy the profile photos of users
            Category     = 'GAL'                                     # optional, visible in Outlook
        }
    )

    SafetyMinRatio       = 0.9     # do not delete if more than 10 % of the contacts would go
    SafetyFreeDeletes    = 5       # up to this number deletions are always allowed
    MaxParallelMailboxes = 8
    LogPath              = 'C:\ProgramData\GalContactSync\Logs'
}
