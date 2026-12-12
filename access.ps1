param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('Initialize', 'Save')]
    [string] $Operation,

    [Parameter(Mandatory = $true)]
    [string] $DatabasePath
)

$ErrorActionPreference = 'Stop'
[Console]::InputEncoding = [System.Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

function Find-BookingId($Connection, [string] $Key) {
    $query = $Connection.CreateCommand()
    try {
        $query.CommandText = 'SELECT [BookingID] FROM [Bookings] WHERE [RequestKey] = ?'
        $query.Parameters.Add('key', [System.Data.OleDb.OleDbType]::VarWChar, 36).Value = $Key
        return $query.ExecuteScalar()
    }
    finally {
        $query.Dispose()
    }
}

$connection = $null
$command = $null
$stage = 'detecting ACE'
try {
    $provider = if ([type]::GetTypeFromProgID('Microsoft.ACE.OLEDB.16.0')) {
        'Microsoft.ACE.OLEDB.16.0'
    }
    elseif ([type]::GetTypeFromProgID('Microsoft.ACE.OLEDB.12.0')) {
        'Microsoft.ACE.OLEDB.12.0'
    }

    if (-not $provider) {
        throw 'Microsoft Access Database Engine (ACE) is unavailable for this PowerShell architecture.'
    }

    # Pass a plain string to ADOX and OleDb. A PowerShell-wrapped pipeline value
    # assigned through the connection-string builder can reach OleDb as PSObject.
    [string] $connectionString = 'Provider={0};Data Source="{1}";' -f $provider, $DatabasePath

    if ($Operation -eq 'Initialize' -and -not [IO.File]::Exists($DatabasePath)) {
        $stage = 'creating the Access file'
        $catalog = New-Object -ComObject ADOX.Catalog
        try {
            [void] $catalog.Create($connectionString)
            $activeConnection = $catalog.ActiveConnection
            try {
                $activeConnection.Close()
            }
            finally {
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($activeConnection)
            }
        }
        finally {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($catalog)
        }
    }

    $stage = 'opening the Access file'
    $connection = [System.Data.OleDb.OleDbConnection]::new($connectionString)
    $connection.Open()

    if ($Operation -eq 'Initialize') {
        $stage = 'initializing the Bookings table'
        $tables = $connection.GetSchema('Tables')
        if (-not ($tables.Rows | Where-Object { $_.TABLE_NAME -eq 'Bookings' -and $_.TABLE_TYPE -eq 'TABLE' })) {
            $command = $connection.CreateCommand()
            $command.CommandText = @'
CREATE TABLE [Bookings] (
    [BookingID] COUNTER CONSTRAINT [PK_Bookings] PRIMARY KEY,
    [RequestKey] TEXT(36) NOT NULL CONSTRAINT [UQ_Bookings_RequestKey] UNIQUE,
    [GuestName] TEXT(80) NOT NULL,
    [Phone] TEXT(32) NOT NULL,
    [BranchAddress] TEXT(100) NOT NULL,
    [VisitAt] DATETIME NOT NULL,
    [PartySize] SMALLINT NOT NULL,
    [SubmittedAt] DATETIME NOT NULL,
    [BookingStatus] TEXT(24) NOT NULL
)
'@
            [void] $command.ExecuteNonQuery()
        }
        return
    }

    $stage = 'saving the booking'
    $booking = [Console]::In.ReadToEnd() | ConvertFrom-Json
    [string] $requestKey = $booking.requestKey
    $existingId = Find-BookingId $connection $requestKey
    if ($null -ne $existingId) {
        [Console]::WriteLine([int] $existingId)
        return
    }

    $culture = [Globalization.CultureInfo]::InvariantCulture
    $visitAt = [datetime]::ParseExact($booking.visitAt, 'yyyy-MM-dd HH:mm', $culture)
    $submittedAt = [datetime]::ParseExact($booking.submittedAt, 'yyyy-MM-dd HH:mm:ss', $culture)

    $command = $connection.CreateCommand()
    $command.CommandText = @'
INSERT INTO [Bookings] ([RequestKey], [GuestName], [Phone], [BranchAddress], [VisitAt],
    [PartySize], [SubmittedAt], [BookingStatus])
VALUES (?, ?, ?, ?, ?, ?, ?, ?)
'@
    $command.Parameters.Add('key', [System.Data.OleDb.OleDbType]::VarWChar, 36).Value = $requestKey
    $command.Parameters.Add('name', [System.Data.OleDb.OleDbType]::VarWChar, 80).Value = [string] $booking.guestName
    $command.Parameters.Add('phone', [System.Data.OleDb.OleDbType]::VarWChar, 32).Value = [string] $booking.phone
    $command.Parameters.Add('branch', [System.Data.OleDb.OleDbType]::VarWChar, 100).Value = [string] $booking.branch
    $command.Parameters.Add('visit', [System.Data.OleDb.OleDbType]::Date).Value = $visitAt
    $command.Parameters.Add('size', [System.Data.OleDb.OleDbType]::SmallInt).Value = [int16] $booking.guests
    $command.Parameters.Add('created', [System.Data.OleDb.OleDbType]::Date).Value = $submittedAt
    $command.Parameters.Add('status', [System.Data.OleDb.OleDbType]::VarWChar, 24).Value = [string] $booking.status
    [void] $command.ExecuteNonQuery()

    $savedId = Find-BookingId $connection $requestKey
    if ($null -eq $savedId) {
        throw 'The inserted booking could not be located.'
    }
    [Console]::WriteLine([int] $savedId)
}
catch {
    $cause = $_.Exception.GetBaseException().Message
    [Console]::Error.WriteLine(('{0} (access.ps1:{1}, {2}-bit): {3}' -f $stage,
        $_.InvocationInfo.ScriptLineNumber, ([IntPtr]::Size * 8), $cause))
    exit 1
}
finally {
    if ($null -ne $command) { $command.Dispose() }
    if ($null -ne $connection) { $connection.Dispose() }
}
