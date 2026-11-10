[CmdletBinding(PositionalBinding = $false)]
param(
    [Parameter(Mandatory, Position = 0)]
    [ValidateSet('help', 'list', 'get', 'send')]
    [string]$Command,

    [ValidateRange(1, 100)]
    [int]$Limit = 20,

    [datetimeoffset]$Since,

    [datetimeoffset]$Before,

    [switch]$IncludeBody,

    [string]$EntryId,

    [string]$StoreId
)

$ErrorActionPreference = 'Stop'
if ([Console]::InputEncoding.CodePage -ne 65001) {
    [Console]::InputEncoding = [System.Text.UTF8Encoding]::new($false)
}
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

function Convert-MailSummary {
    param([Parameter(Mandatory)]$Item)

    [ordered]@{
        'entry-id'       = [string]$Item.EntryID
        'store-id'       = [string]$Item.Parent.StoreID
        'subject'        = [string]$Item.Subject
        'sender-name'    = [string]$Item.SenderName
        'received-at'    = [DateTimeOffset]::new([datetime]$Item.ReceivedTime).ToString('o')
        'unread'         = [bool]$Item.UnRead
    }
}

function Add-MailDetails {
    param([Parameter(Mandatory)]$Item, [Parameter(Mandatory)]$Summary)

    $address = if ($Item.SenderEmailType -eq 'EX') {
        $sender = $Item.Sender
        $exchangeUser = if ($null -ne $sender) { $sender.GetExchangeUser() }
        if ($null -ne $exchangeUser) { [string]$exchangeUser.PrimarySmtpAddress } else { '' }
    } else {
        [string]$Item.SenderEmailAddress
    }
    $Summary['sender-address'] = $address
    $Summary['to'] = [string]$Item.To
    $Summary['cc'] = [string]$Item.CC
    $Summary['body'] = [string]$Item.Body
    return $Summary
}

function Read-SendInput {
    $raw = [Console]::In.ReadToEnd()
    try {
        $message = ConvertFrom-Json -InputObject $raw -AsHashtable -NoEnumerate
    } catch {
        throw 'Expected a JSON object on stdin.'
    }

    if ($message -isnot [System.Collections.IDictionary]) {
        throw 'Expected a JSON object on stdin.'
    }
    foreach ($key in $message.Keys) {
        if ($key -cnotin @('to', 'subject', 'body')) {
            throw "Unexpected field: $key"
        }
    }
    foreach ($key in @('to', 'subject', 'body')) {
        if (-not $message.Contains($key)) {
            throw "Missing field: $key"
        }
    }
    if ($message['to'] -isnot [array] -or $message['to'].Count -eq 0) {
        throw 'The to field must be a nonempty array of recipient addresses.'
    }
    foreach ($recipient in $message['to']) {
        if ($recipient -isnot [string] -or [string]::IsNullOrWhiteSpace($recipient) -or $recipient -match '[;\r\n]') {
            throw 'Each recipient must be a nonempty address without separators or line breaks.'
        }
    }
    if ($message['subject'] -isnot [string] -or $message['body'] -isnot [string]) {
        throw 'The subject and body fields must be strings.'
    }
    return $message
}

try {
    $name = $Command.ToLowerInvariant()
    $allowed = switch ($name) {
        'help' { @('Command') }
        'list' { @('Command', 'Limit', 'Since', 'Before', 'IncludeBody') }
        'get' { @('Command', 'EntryId', 'StoreId') }
        'send' { @('Command') }
    }
    foreach ($key in $PSBoundParameters.Keys) {
        if ($key -notin $allowed) {
            throw "Parameter -$key is not valid for $name."
        }
    }

    if ($name -eq 'help') {
        $response = [ordered]@{
            list = 'list [-Since datetime] [-Before datetime] [-IncludeBody] [-Limit 1..100]: 受信トレイのメールを取得. Since 指定時は Limit を省略すると件数上限なし.'
            get  = 'get -EntryId <id> -StoreId <id>: read a mail item'
            send = 'send: read JSON from stdin with to (array), subject and body; send via the default account'
        }
    } else {
        if ($name -eq 'list' -and $PSBoundParameters.ContainsKey('Since') -and $PSBoundParameters.ContainsKey('Before') -and $Since -ge $Before) {
            throw 'Since は Before より前にしてください.'
        }
        if ($name -eq 'get' -and ([string]::IsNullOrWhiteSpace($EntryId) -or [string]::IsNullOrWhiteSpace($StoreId))) {
            throw 'Both -EntryId and -StoreId are required.'
        }
        if ($name -eq 'send') {
            $message = Read-SendInput
        }

        $outlook = New-Object -ComObject 'Outlook.Application'
        $namespace = $outlook.GetNamespace('MAPI')

        switch ($name) {
            'list' {
                $folder = $namespace.GetDefaultFolder(6)
                $items = $folder.Items
                [void]$items.Sort('[ReceivedTime]', $true)
                $messages = [System.Collections.Generic.List[object]]::new()
                $maximum = if ($PSBoundParameters.ContainsKey('Since') -and -not $PSBoundParameters.ContainsKey('Limit')) { [int]::MaxValue } else { $Limit }
                $item = $items.GetFirst()
                while ($null -ne $item -and $messages.Count -lt $maximum) {
                    if ([int]$item.Class -eq 43) {
                        $received = [DateTimeOffset]::new([datetime]$item.ReceivedTime)
                        if ($PSBoundParameters.ContainsKey('Since') -and $received -lt $Since) { break }
                        if (-not $PSBoundParameters.ContainsKey('Before') -or $received -lt $Before) {
                            $summary = Convert-MailSummary -Item $item
                            if ($IncludeBody) { $summary = Add-MailDetails -Item $item -Summary $summary }
                            $messages.Add($summary)
                        }
                    }
                    if ($messages.Count -lt $maximum) { $item = $items.GetNext() }
                }
                $response = $messages.ToArray()
            }
            'get' {
                $item = $namespace.GetItemFromID($EntryId, $StoreId)
                if ($null -eq $item -or [int]$item.Class -ne 43) {
                    throw 'The requested item is not a mail message.'
                }
                $response = Add-MailDetails -Item $item -Summary (Convert-MailSummary -Item $item)
            }
            'send' {
                $item = $outlook.CreateItem(0)
                $item.Subject = $message['subject']
                $item.Body = $message['body']
                foreach ($address in $message['to']) {
                    $recipient = $item.Recipients.Add($address.Trim())
                    $recipient.Type = 1
                }
                if (-not $item.Recipients.ResolveAll()) {
                    throw 'Recipient resolution failed. Nothing was sent.'
                }
                try {
                    [void]$item.Send()
                } catch {
                    throw 'Send was attempted; delivery status is unknown. Check Outlook before retrying.'
                }
                $response = [ordered]@{ status = 'submitted' }
            }
        }
    }

    $json = ConvertTo-Json -InputObject $response -Depth 6 -Compress
    Write-Output $json
    exit 0
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 1
}
