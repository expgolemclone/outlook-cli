[CmdletBinding(PositionalBinding = $false)]
param(
    [Parameter(Mandatory, Position = 0)]
    [ValidateSet('help', 'list', 'get', 'send')]
    [string]$Command,

    [ValidateRange(1, 100)]
    [int]$Limit = 20,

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
        'list' { @('Command', 'Limit') }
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
            list = 'list [-Limit 1..100]: list recent mail in the default inbox'
            get  = 'get -EntryId <id> -StoreId <id>: read a mail item'
            send = 'send: read JSON from stdin with to (array), subject and body; send via the default account'
        }
    } else {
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
                $item = $items.GetFirst()
                while ($null -ne $item -and $messages.Count -lt $Limit) {
                    if ([int]$item.Class -eq 43) {
                        $messages.Add((Convert-MailSummary -Item $item))
                    }
                    if ($messages.Count -lt $Limit) {
                        $item = $items.GetNext()
                    }
                }
                $response = $messages.ToArray()
            }
            'get' {
                $item = $namespace.GetItemFromID($EntryId, $StoreId)
                if ($null -eq $item -or [int]$item.Class -ne 43) {
                    throw 'The requested item is not a mail message.'
                }
                $response = Convert-MailSummary -Item $item
                $response['sender-address'] = [string]$item.SenderEmailAddress
                $response['to'] = [string]$item.To
                $response['cc'] = [string]$item.CC
                $response['body'] = [string]$item.Body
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
