BeforeAll {
    $script:cliPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'outlook-cli.ps1'

    function Get-FakeRecipientCollection {
        $value = [pscustomobject]@{
            Items = [System.Collections.Generic.List[object]]::new()
            CanResolve = $true
            ResolveCount = 0
        }
        Add-Member -InputObject $value -MemberType ScriptMethod -Name Add -Value {
            param($Address)
            $recipient = [pscustomobject]@{ Address = $Address; Type = 0 }
            $this.Items.Add($recipient)
            return $recipient
        }
        Add-Member -InputObject $value -MemberType ScriptMethod -Name ResolveAll -Value {
            $this.ResolveCount++
            return $this.CanResolve
        }
        return $value
    }

    function Get-FakeMail {
        param([string]$Id = 'message-id', [string]$Store = 'store-id')
        $value = [pscustomobject]@{
            Class = 43
            EntryID = $Id
            Parent = [pscustomobject]@{ StoreID = $Store }
            Subject = 'Example subject'
            SenderName = 'Example sender'
            SenderEmailType = 'SMTP'
            SenderEmailAddress = 'sender@example.com'
            Sender = $null
            ReceivedTime = [datetime]'2026-11-01T10:30:00'
            UnRead = $true
            To = 'recipient@example.com'
            CC = ''
            Body = 'Example body'
            Recipients = Get-FakeRecipientCollection
            SendCount = 0
            ThrowOnSend = $false
        }
        Add-Member -InputObject $value -MemberType ScriptMethod -Name Send -Value {
            $this.SendCount++
            if ($this.ThrowOnSend) {
                throw 'COM send failed'
            }
            return 'unexpected COM output'
        }
        return $value
    }

    function Get-FakeItemCollection {
        param([object[]]$Values = @())
        $value = [pscustomobject]@{
            Values = $Values
            Index = 0
            SortField = ''
            Descending = $false
        }
        Add-Member -InputObject $value -MemberType ScriptMethod -Name Sort -Value {
            param($Field, $Descending)
            $this.SortField = $Field
            $this.Descending = $Descending
        }
        Add-Member -InputObject $value -MemberType ScriptMethod -Name GetFirst -Value {
            $this.Index = 0
            if ($this.Values.Count -eq 0) { return $null }
            return $this.Values[0]
        }
        Add-Member -InputObject $value -MemberType ScriptMethod -Name GetNext -Value {
            $this.Index++
            if ($this.Index -ge $this.Values.Count) { return $null }
            return $this.Values[$this.Index]
        }
        return $value
    }

    function Get-FakeOutlook {
        $mail = Get-FakeMail
        $items = Get-FakeItemCollection
        $namespace = [pscustomobject]@{
            Inbox = [pscustomobject]@{ Items = $items }
            ReadItem = $mail
            FolderType = 0
            RequestedEntryId = ''
            RequestedStoreId = ''
        }
        Add-Member -InputObject $namespace -MemberType ScriptMethod -Name GetDefaultFolder -Value {
            param($FolderType)
            $this.FolderType = $FolderType
            return $this.Inbox
        }
        Add-Member -InputObject $namespace -MemberType ScriptMethod -Name GetItemFromID -Value {
            param($EntryId, $StoreId)
            $this.RequestedEntryId = $EntryId
            $this.RequestedStoreId = $StoreId
            return $this.ReadItem
        }
        $value = [pscustomobject]@{
            Namespace = $namespace
            CreatedMail = Get-FakeMail
            NamespaceName = ''
            CreatedType = -1
            CreateCount = 0
        }
        Add-Member -InputObject $value -MemberType ScriptMethod -Name GetNamespace -Value {
            param($Name)
            $this.NamespaceName = $Name
            return $this.Namespace
        }
        Add-Member -InputObject $value -MemberType ScriptMethod -Name CreateItem -Value {
            param($Type)
            $this.CreatedType = $Type
            $this.CreateCount++
            return $this.CreatedMail
        }
        return $value
    }

    function Invoke-FakeCli {
        param([string[]]$CliArguments, [string]$InputJson = '')
        [Console]::InputEncoding = [System.Text.UTF8Encoding]::new($false)
        $originalIn = [Console]::In
        $originalError = [Console]::Error
        $inputReader = [System.IO.StringReader]::new($InputJson)
        $errorWriter = [System.IO.StringWriter]::new()
        $parameters = @{ Command = $CliArguments[0] }
        for ($index = 1; $index -lt $CliArguments.Count; $index++) {
            $name = $CliArguments[$index].TrimStart('-')
            if ($name -eq 'IncludeBody') {
                $parameters[$name] = $true
            } else {
                $index++
                $parameters[$name] = $CliArguments[$index]
            }
        }
        try {
            [Console]::SetIn($inputReader)
            [Console]::SetError($errorWriter)
            $output = & $script:cliPath @parameters
            $exitCode = $LASTEXITCODE
            return [pscustomobject]@{
                Output = @($output) -join "`n"
                Error = $errorWriter.ToString()
                ExitCode = $exitCode
            }
        } finally {
            [Console]::SetIn($originalIn)
            [Console]::SetError($originalError)
            $inputReader.Dispose()
            $errorWriter.Dispose()
        }
    }
}

Describe 'Outlook CLI' {
    BeforeEach {
        $script:outlook = Get-FakeOutlook
        $fakeOutlook = $script:outlook
        $mock = {
            param($ComObject)
            if ($ComObject -cne 'Outlook.Application') { throw 'Unexpected object creation in test.' }
            $fakeOutlook
        }.GetNewClosure()
        Mock New-Object -MockWith $mock
    }

    It 'shows command help without opening Outlook' {
        $result = Invoke-FakeCli -CliArguments @('help')
        $result.ExitCode | Should -Be 0
        $help = ConvertFrom-Json -InputObject $result.Output -AsHashtable
        $help.Keys | Should -Contain 'list'
        $help.Keys | Should -Contain 'get'
        $help.Keys | Should -Contain 'send'
        Should -Invoke New-Object -Times 0 -Exactly
    }

    It 'lists mail only, preserving ids and respecting the limit' {
        $first = Get-FakeMail -Id 'first' -Store 'mailbox'
        $second = Get-FakeMail -Id 'second' -Store 'mailbox'
        $other = [pscustomobject]@{ Class = 53 }
        $script:outlook.Namespace.Inbox.Items = Get-FakeItemCollection -Values @($first, $other, $second)

        $result = Invoke-FakeCli -CliArguments @('list', '-Limit', '2')
        $result.ExitCode | Should -Be 0 -Because $result.Error
        $result.Error | Should -BeNullOrEmpty
        $items = ConvertFrom-Json -InputObject $result.Output -AsHashtable -NoEnumerate
        $items.Count | Should -Be 2
        $items[0]['entry-id'] | Should -Be 'first'
        $items[1]['entry-id'] | Should -Be 'second'
        $items[0]['store-id'] | Should -Be 'mailbox'
        $items[0]['sender-name'] | Should -Be 'Example sender'
        $items[0].Contains('body') | Should -BeFalse
        $script:outlook.Namespace.FolderType | Should -Be 6
        $script:outlook.Namespace.Inbox.Items.SortField | Should -Be '[ReceivedTime]'
        $script:outlook.Namespace.Inbox.Items.Descending | Should -BeTrue
        $first.UnRead | Should -BeTrue
    }

    It '日時範囲の全メールと本文を取得し未読状態を変更しない' {
        $values = [System.Collections.Generic.List[object]]::new()
        $future = Get-FakeMail -Id 'future'
        $future.ReceivedTime = [datetime]'2026-11-01T12:00:00'
        $values.Add($future)
        for ($index = 0; $index -lt 105; $index++) {
            $mail = Get-FakeMail -Id "mail-$index"
            $mail.ReceivedTime = [datetime]'2026-11-01T10:30:00'
            $values.Add($mail)
        }
        $boundary = Get-FakeMail -Id 'boundary'
        $boundary.ReceivedTime = [datetime]'2026-11-01T00:00:00'
        $values.Add($boundary)
        $earlier = Get-FakeMail -Id 'earlier'
        $earlier.ReceivedTime = [datetime]'2026-10-31T23:59:59'
        $values.Add($earlier)
        $script:outlook.Namespace.Inbox.Items = Get-FakeItemCollection -Values $values.ToArray()

        $result = Invoke-FakeCli -CliArguments @('list', '-Since', '2026-11-01T00:00:00+09:00', '-Before', '2026-11-01T12:00:00+09:00', '-IncludeBody')
        $result.ExitCode | Should -Be 0 -Because $result.Error
        $items = ConvertFrom-Json -InputObject $result.Output -AsHashtable -NoEnumerate
        $items.Count | Should -Be 106
        $items[0]['entry-id'] | Should -Be 'mail-0'
        $items[0]['body'] | Should -Be 'Example body'
        $items[0]['sender-address'] | Should -Be 'sender@example.com'
        $items[-1]['entry-id'] | Should -Be 'boundary'
        $values[1].UnRead | Should -BeTrue
    }

    It 'Exchange送信者のSMTPアドレスを取得する' {
        $mail = Get-FakeMail
        $mail.SenderEmailType = 'EX'
        $mail.SenderEmailAddress = '/o=Exchange/cn=sender'
        $mail.Sender = [pscustomobject]@{ Smtp = 'sender@example.com' }
        Add-Member -InputObject $mail.Sender -MemberType ScriptMethod -Name GetExchangeUser -Value {
            [pscustomobject]@{ PrimarySmtpAddress = $this.Smtp }
        }
        $script:outlook.Namespace.Inbox.Items = Get-FakeItemCollection -Values @($mail)
        $result = Invoke-FakeCli -CliArguments @('list', '-IncludeBody')
        $result.ExitCode | Should -Be 0 -Because $result.Error
        $items = ConvertFrom-Json -InputObject $result.Output -AsHashtable -NoEnumerate
        $items[0]['sender-address'] | Should -Be 'sender@example.com'
    }

    It 'Exchange送信者を解決できない場合はアドレスを空にする' {
        $mail = $script:outlook.Namespace.ReadItem
        $mail.SenderEmailType = 'EX'
        $mail.SenderEmailAddress = '/o=Exchange/cn=unknown'
        $mail.Sender = [pscustomobject]@{}
        Add-Member -InputObject $mail.Sender -MemberType ScriptMethod -Name GetExchangeUser -Value { $null }
        $result = Invoke-FakeCli -CliArguments @('get', '-EntryId', 'item-1', '-StoreId', 'store-1')
        $result.ExitCode | Should -Be 0 -Because $result.Error
        $message = ConvertFrom-Json -InputObject $result.Output -AsHashtable
        $message['sender-address'] | Should -Be ''
    }

    It '日時範囲と件数上限を同時に指定できる' {
        $script:outlook.Namespace.Inbox.Items = Get-FakeItemCollection -Values @((Get-FakeMail -Id 'first'), (Get-FakeMail -Id 'second'))
        $result = Invoke-FakeCli -CliArguments @('list', '-Since', '2026-11-01T00:00:00+09:00', '-Limit', '1')
        $result.ExitCode | Should -Be 0 -Because $result.Error
        $items = ConvertFrom-Json -InputObject $result.Output -AsHashtable -NoEnumerate
        $items.Count | Should -Be 1
    }

    It '不正な日時範囲を Outlook の起動前に拒否する' {
        $result = Invoke-FakeCli -CliArguments @('list', '-Since', '2026-11-01T12:00:00+09:00', '-Before', '2026-11-01T12:00:00+09:00')
        $result.ExitCode | Should -Be 1
        $result.Error | Should -Match 'Since は Before より前'
        Should -Invoke New-Object -Times 0 -Exactly
    }

    It 'returns an empty array when the inbox has no mail' {
        $result = Invoke-FakeCli -CliArguments @('list')
        $result.ExitCode | Should -Be 0 -Because $result.Error
        $result.Output | Should -Be '[]'
    }

    It 'returns a single-item array when the limit is one' {
        $first = Get-FakeMail -Id 'first'
        $second = Get-FakeMail -Id 'second'
        $script:outlook.Namespace.Inbox.Items = Get-FakeItemCollection -Values @($first, $second)
        $result = Invoke-FakeCli -CliArguments @('list', '-Limit', '1')
        $result.ExitCode | Should -Be 0 -Because $result.Error
        $items = ConvertFrom-Json -InputObject $result.Output -AsHashtable -NoEnumerate
        $items.Count | Should -Be 1
        $items[0]['entry-id'] | Should -Be 'first'
    }

    It 'reads a mail by item and store id without marking it read' {
        $mail = $script:outlook.Namespace.ReadItem
        $mail.Body = [string]::Concat([char]0x65e5, [char]0x672c, [char]0x8a9e)
        $result = Invoke-FakeCli -CliArguments @('get', '-EntryId', 'item-1', '-StoreId', 'store-1')
        $result.ExitCode | Should -Be 0 -Because $result.Error
        $message = ConvertFrom-Json -InputObject $result.Output -AsHashtable
        $message['body'] | Should -Be $mail.Body
        $message['sender-address'] | Should -Be 'sender@example.com'
        $script:outlook.Namespace.RequestedEntryId | Should -Be 'item-1'
        $script:outlook.Namespace.RequestedStoreId | Should -Be 'store-1'
        $mail.UnRead | Should -BeTrue
    }

    It 'rejects non-mail items' {
        $script:outlook.Namespace.ReadItem = [pscustomobject]@{ Class = 53 }
        $result = Invoke-FakeCli -CliArguments @('get', '-EntryId', 'item-1', '-StoreId', 'store-1')
        $result.ExitCode | Should -Be 1
        $result.Output | Should -BeNullOrEmpty
        $result.Error | Should -Match 'not a mail message'
    }

    It 'requires both item and store ids before opening Outlook' {
        $result = Invoke-FakeCli -CliArguments @('get', '-EntryId', 'item-1')
        $result.ExitCode | Should -Be 1
        $result.Error | Should -Match 'Both -EntryId and -StoreId are required'
        Should -Invoke New-Object -Times 0 -Exactly
    }

    It 'sends UTF-8 input with resolved recipients and does not echo the body' {
        $body = [string]::Concat([char]0x65e5, [char]0x672c, [char]0x8a9e)
        $request = ConvertTo-Json -InputObject @{ to = @('one@example.com', 'two@example.com'); subject = 'Private subject'; body = $body } -Compress
        $result = Invoke-FakeCli -CliArguments @('send') -InputJson $request
        $result.ExitCode | Should -Be 0 -Because $result.Error
        $result.Error | Should -BeNullOrEmpty
        $response = ConvertFrom-Json -InputObject $result.Output -AsHashtable
        $response['status'] | Should -Be 'submitted'
        $result.Output | Should -Not -Match 'Private subject'
        $result.Output | Should -Not -Match $body
        $script:outlook.CreatedType | Should -Be 0
        $script:outlook.CreatedMail.Subject | Should -Be 'Private subject'
        $script:outlook.CreatedMail.Body | Should -Be $body
        $script:outlook.CreatedMail.Recipients.Items.Count | Should -Be 2
        $script:outlook.CreatedMail.Recipients.Items[0].Address | Should -Be 'one@example.com'
        $script:outlook.CreatedMail.Recipients.Items[0].Type | Should -Be 1
        $script:outlook.CreatedMail.Recipients.ResolveCount | Should -Be 1
        $script:outlook.CreatedMail.SendCount | Should -Be 1
    }

    It 'rejects invalid JSON and incomplete requests before opening Outlook' -ForEach @(
        @{ InputJson = ''; Expected = 'Expected a JSON object' }
        @{ InputJson = 'not-json'; Expected = 'Expected a JSON object' }
        @{ InputJson = '[]'; Expected = 'Expected a JSON object' }
        @{ InputJson = '{"to":[],"subject":"subject","body":"body"}'; Expected = 'nonempty array' }
        @{ InputJson = '{"to":"one@example.com","subject":"subject","body":"body"}'; Expected = 'nonempty array' }
        @{ InputJson = '{"to":["one@example.com;two@example.com"],"subject":"subject","body":"body"}'; Expected = 'without separators' }
        @{ InputJson = '{"to":["one@example.com"],"body":"body"}'; Expected = 'Missing field: subject' }
        @{ InputJson = '{"to":["one@example.com"],"subject":3,"body":"body"}'; Expected = 'must be strings' }
        @{ InputJson = '{"to":["one@example.com"],"subject":"subject","body":"body","extra":true}'; Expected = 'Unexpected field' }
    ) {
        $result = Invoke-FakeCli -CliArguments @('send') -InputJson $InputJson
        $result.ExitCode | Should -Be 1
        $result.Output | Should -BeNullOrEmpty
        $result.Error | Should -Match $Expected
        Should -Invoke New-Object -Times 0 -Exactly
    }

    It 'reads and reports UTF-8 input correctly across a native process pipe' {
        $key = [string]::Concat([char]0x65e5, [char]0x672c, [char]0x8a9e)
        $request = ConvertTo-Json -InputObject @{ to = @(); subject = $key; body = $key; $key = $true } -Compress
        $escapedPath = $script:cliPath.Replace("'", "''")
        $command = "function New-Object { throw 'COM access is forbidden in tests.' }; & '$escapedPath' send; exit `$LASTEXITCODE"
        $encodedCommand = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($command))
        $info = [System.Diagnostics.ProcessStartInfo]::new()
        $info.FileName = (& mise which pwsh).Trim()
        $info.UseShellExecute = $false
        $info.CreateNoWindow = $true
        $info.RedirectStandardInput = $true
        $info.RedirectStandardOutput = $true
        $info.RedirectStandardError = $true
        $info.StandardInputEncoding = [System.Text.UTF8Encoding]::new($false)
        $info.StandardOutputEncoding = [System.Text.UTF8Encoding]::new($false)
        $info.StandardErrorEncoding = [System.Text.UTF8Encoding]::new($false)
        foreach ($argument in @('-NoProfile', '-EncodedCommand', $encodedCommand)) {
            [void]$info.ArgumentList.Add($argument)
        }
        $process = [System.Diagnostics.Process]::new()
        $process.StartInfo = $info
        try {
            [void]$process.Start()
            $process.StandardInput.Write($request)
            $process.StandardInput.Close()
            $stdout = $process.StandardOutput.ReadToEndAsync()
            $stderr = $process.StandardError.ReadToEndAsync()
            if (-not $process.WaitForExit(15000)) {
                $process.Kill($true)
                $process.WaitForExit()
                throw 'CLI process timed out.'
            }
            $process.ExitCode | Should -Be 1
            $stdout.Result | Should -BeNullOrEmpty
            $stderr.Result.Trim() | Should -Be "Unexpected field: $key"
        } finally {
            $process.Dispose()
        }
    }

    It 'does not send when Outlook cannot resolve recipients' {
        $script:outlook.CreatedMail.Recipients.CanResolve = $false
        $request = '{"to":["one@example.com"],"subject":"subject","body":"body"}'
        $result = Invoke-FakeCli -CliArguments @('send') -InputJson $request
        $result.ExitCode | Should -Be 1
        $result.Error | Should -Match 'Nothing was sent'
        $script:outlook.CreatedMail.SendCount | Should -Be 0
    }

    It 'reports an uncertain send without retrying when COM fails' {
        $script:outlook.CreatedMail.ThrowOnSend = $true
        $request = '{"to":["one@example.com"],"subject":"subject","body":"body"}'
        $result = Invoke-FakeCli -CliArguments @('send') -InputJson $request
        $result.ExitCode | Should -Be 1
        $result.Error | Should -Match 'delivery status is unknown'
        $result.Output | Should -BeNullOrEmpty
        $script:outlook.CreatedMail.SendCount | Should -Be 1
    }

    It 'rejects parameters that do not apply to the selected command' {
        $result = Invoke-FakeCli -CliArguments @('send', '-Limit', '1')
        $result.ExitCode | Should -Be 1
        $result.Error | Should -Match 'not valid for send'
        Should -Invoke New-Object -Times 0 -Exactly
    }
}
