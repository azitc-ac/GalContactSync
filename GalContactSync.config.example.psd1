@{
    TenantId              = '00000000-0000-0000-0000-000000000000'
    ClientId              = '00000000-0000-0000-0000-000000000000'
    CertificateThumbprint = '0000000000000000000000000000000000000000'
    Organization          = 'contoso.onmicrosoft.com'

    # A group can be used on both sides: its people receive contacts, or they are the contacts.
    Groups = @(
        @{ Name = 'Everybody'; All = $true; Exclude = @('svc-*@contoso.com') }
        @{ Name = 'Contoso'; Rules = @(@{ Company = 'Contoso' }) }
        @{ Name = 'Tailspin sales'; Rules = @(@{ Company = 'Tailspin*'; Department = 'Sales' }) }     # both must match
        @{ Name = 'Management'; Members = @('anna@contoso.com', 'bert@contoso.com'); MembersOf = @('board@contoso.com') }
    )

    Profiles = @(
        @{
            Name         = 'Company'
            Recipients   = @('Contoso', 'Management')                # who gets the contacts
            Contacts     = @('Everybody')                            # which contacts
            Types        = 'UserMailbox', 'MailUser', 'MailContact'

            # Below = 'Contacts', Path = ''          -> the built-in Contacts folder itself
            # Below = 'Contacts', Path = 'Company'   -> subfolder of Contacts
            # Below = 'Mailbox',  Path = 'Company'   -> separate contact folder next to Contacts
            # Path may have several levels: 'Company\Germany'
            TargetFolder = @{ Below = 'Contacts'; Path = 'Company' }

            DeleteMissing = $true                                    # $false: contacts stay although they left the group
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
