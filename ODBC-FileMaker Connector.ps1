# version: 1.0
# ODBC
$Log_MaskableKeys = @(
    'password',
	'connection_string'
)


#
# System functions
#

function Idm-SystemInfo {
    param (
        # Operations
        [switch] $Connection,
        [switch] $TestConnection,
        [switch] $Configuration,
        # Parameters
        [string] $ConnectionParams
    )

    Log verbose "-Connection=$Connection -TestConnection=$TestConnection -Configuration=$Configuration -ConnectionParams='$ConnectionParams'"
    
    if ($Connection) {
        @(
            @{
                name = 'dsn'
                type = 'textbox'
                label = 'DSN'
                value = ''
            }
            @{
                name = 'username'
                type = 'textbox'
                label = 'Username'
                label_indent = $true
                tooltip = 'User account name to access Microsoft SQL server'
                value = ''
              #  hidden = 'use_svc_account_creds'
            }
            @{
                name = 'password'
                type = 'textbox'
                password = $true
                label = 'Password'
                label_indent = $true
                tooltip = 'User account password to access Microsoft SQL server'
                value = ''
             #   hidden = 'use_svc_account_creds'
            }
			@{
                name = 'nr_of_sessions'
                type = 'textbox'
                label = 'Max. number of simultaneous sessions'
                description = ''
                value = 1
            }
            @{
                name = 'sessions_idle_timeout'
                type = 'textbox'
                label = 'Session cleanup idle time (minutes)'
                description = ''
                value = 1
            }
        )
    }

    if ($TestConnection) {
        Open-odbcConnection $ConnectionParams
        close-odbcConnection
    }

    if ($Configuration) {
        @()
    }

    Log verbose "Done"
}


function Idm-OnUnload {
    Close-odbcConnection
}


#
# CRUD functions
#

$ColumnsInfoCache = @{}

function Idm-Dispatcher {
    param (
        # Optional Class/Operation
        [string] $Class,
        [string] $Operation,
        # Mode
        [switch] $GetMeta,
        # Parameters
        [string] $SystemParams,
        [string] $FunctionParams
    )

    Log verbose "-Class='$Class' -Operation='$Operation' -GetMeta=$GetMeta -SystemParams='$SystemParams' -FunctionParams='$FunctionParams'"

    #
    # Get all tables and views in database
    #

    Open-odbcConnection $SystemParams
    if(! $Global:tables) {
        Log verbose "Retrieving tables/views metadata"
        $Global:tables = $Global:odbcConnection.getSchema("Tables")

        # Add a NIM displayName ot handle cases where TABLE_NAME contains spaces.
        foreach ($t in $Global:tables) {
            $t | Add-Member -NotePropertyName 'NIM_displayName' -NotePropertyValue $t.TABLE_NAME.replace(' ', '_' )
        }
    }
    
    
    $tables = $Global:tables;

    if ($Class -eq '') {

        if ($GetMeta) {
            #
            # Output list of supported operations per table/view (named Class)
            #

            @(
                foreach ($t in $tables) {
					# Attempt PrimaryKeys
                    try {
                        $pkTable = $Global:odbcConnection.GetSchema("PrimaryKeys", @($null, $null, $Table, $null))
                        $pkColumns = $pkTable.Rows | ForEach-Object { $_.COLUMN_NAME }
						Log verbose "pkColumns: $($pkColumns -join ', ')"
                    }
                    catch { 
                        Log warn "GetSchema('PrimaryKeys') failed: $($_.Exception.Message)."
                    }

                    # If empty, try Indexes fallback (optional)
                    if (-not $pkColumns) {
                        try {
                            $idxTable = $Global:odbcConnection.GetSchema("Indexes", @($null, $null, $Table))
                            $uniqueIdx = $idxTable.Rows | Where-Object { [bool]$_["PRIMARY"] -or [bool]$_["UNIQUE"] }
                            $pkColumns = $uniqueIdx | ForEach-Object { $_.COLUMN_NAME } | Select-Object -Unique
							Log verbose "Fallback pkColumns: $($pkColumns -join ', ')"
							Log verbose "Indexes: $($idxTable | ConvertTo-JSON -depth 5)"
                        }
                        catch { 
                            Log warn "GetSchema('Indexes') fallback also failed: $($_.Exception.Message)."
                        }
                    }
                    $primary_key = $pkColumns -join ', '
                    # For non-table sources (e.g. views), only enable 'Read' operation.  For tables, enable all CRUD operations if primary key is present, otherwise only CR.
                    if ($t.TABLE_TYPE -ne 'Table') {
                        # Non-tables only support 'Read'
                        [ordered]@{
                            Class =  $t.NIM_displayName # Use displayName with spaces replaced by underscores
                            Operation = 'Read'
                            'Source type' = $t.TABLE_TYPE
                            'Primary key' = $primary_key
                            'Supported operations' = 'R'
                        }
                    }
                    else {
                        [ordered]@{
                            Class = $t.NIM_displayName # Use displayName with spaces replaced by underscores
                            Operation = 'Create'
                        }

                        [ordered]@{
                            Class = $t.NIM_displayName # Use displayName with spaces replaced by underscores
                            Operation = 'Read'
                            'Source type' = $t.TABLE_TYPE
                            'Primary key' = $primary_key
                            'Supported operations' = "CR$(if ($primary_key) { 'UD' } else { '' })"
                        }
                        
                        # 2026-02-26 - T4e JA - Allow Updates and Deletes to be enabled for any Table.
                        #if ($primary_key) {
                            # Only supported if primary key is present
                            [ordered]@{
                                Class = $t.NIM_displayName # Use displayName with spaces replaced by underscores
                                Operation = 'Update'
                            }

                            [ordered]@{
                                Class = $t.NIM_displayName # Use displayName with spaces replaced by underscores    
                                Operation = 'Delete'
                            }
                        #}
                    }
                }
            )

        }
        else {
            # Purposely no-operation.
        }

    }
    else {
        # Swap NIM Class back to actual table name (in case it contains spaces)
        $Class = ($tables | Where-Object { $_.NIM_displayName -eq $Class }).TABLE_NAME
        if ($GetMeta) {
            #
            # Get meta data
            #

            $columns = Get-SqlCommand-SelectColumnsInfo $Class
            $hasPrimaryKey = ($columns | Where-Object { $_.IsPrimaryKey } | Select-Object -First 1).IsPrimaryKey

            switch ($Operation) {
                'Create' {
                    @{
                        semantics = 'create'
                        parameters = @(
                            $columns | ForEach-Object {
                                @{
                                    name = $_.ColumnName;
                                    #allowance = if ($_.is_identity -or $_.is_computed) { 'prohibited' } elseif (! $_.is_nullable) { 'mandatory' } else { 'optional' }
                                    allowance = 'optional'
                                }
                            }
                        )
                    }
                    break
                }

                'Read' {
                    @(
                        @{
                            name = 'where_clause'
                            type = 'textbox'
                            label = 'Filter (SQL where-clause)'
                            description = 'Applied SQL where-clause'
                            value = ''
                        }
                        @{
                            name = 'primary_key'
                            type = 'combo'
                            label = 'Table Primary Key'
                            tooltip = 'Primary key of the table, used for update and delete operations'
                            table = @{
                                rows = @(
                                    $columns | ForEach-Object {
                                        @{
                                            id = $_.ColumnName
                                            display_text = if ($_.IsPrimaryKey) { "$($_.ColumnName) (PK)" } else { $_.ColumnName }
                                        }
                                    }
                                )
                                settings_combo = @{
                                    value_column = 'id'
                                    display_column = 'display_text'
                                }
                            }
                            value = ''    # Default value of combo item
                        }
                        @{
                            name = 'selected_columns'
                            type = 'grid'
                            label = 'Include columns'
                            description = 'Selected columns'
                            table = @{
                                rows = @($columns | ForEach-Object {
                                    @{
                                        name = $_.ColumnName
                                        config = @(
                                            if ($_.IsPrimaryKey) { 'Primary key' }
                                            if ($_.IsAutoIncrement)    { 'Auto identity' }
                                            if ($_.IsNullable)    { 'Nullable' }
                                        ) -join ' | '
                                    }
                                })
                                settings_grid = @{
                                    selection = 'multiple'
                                    key_column = 'name'
                                    checkbox = $true
                                    filter = $true
                                    columns = @(
                                        @{
                                            name = 'name'
                                            display_name = 'Name'
                                        }
                                        @{
                                            name = 'config'
                                            display_name = 'Configuration'
                                        }
                                    )
                                }
                            }
                            value = @($columns | ForEach-Object { $_.ColumnName })
                        }
                    )
                    break
                }

                'Update' {
                    @{
                        semantics = 'update'
                        parameters = @(
                            $columns | ForEach-Object {
                                @{
                                    name = $_.ColumnName;
                                    allowance = if ($_.IsKey -or $_.IsPrimaryKey) { 'mandatory' } else { 'optional' }
                                    #allowance = 'optional'
                                }
                            }
                            if(-not $hasPrimaryKey) {
                                @{
                                    name = '_-Primary_Key_FieldName-_'
                                    allowance = 'mandatory'
                                }
                            }
                        )
                    }
                    break
                }

                'Delete' {
                    @{
                        semantics = 'delete'
                        parameters = @(
                            $columns | ForEach-Object {
                                if ($_.IsPrimaryKey) {
                                    @{
                                        name = $_.ColumnName
                                        allowance = 'mandatory'
                                    }
                                } else {
                                    @{
                                        name = $_.ColumnName
                                        allowance = 'prohibited'
                                    }
                                }
                            }
                            if(-not $hasPrimaryKey) {
                                @{
                                    name = '_-Primary_Key_Field_Name-_'
                                    allowance = 'mandatory'
                                }
                                @{
                                    name = '_-Primary_Key_Field_Value-_'
                                    allowance = 'mandatory'
                                }
                            }
                        )
                    }
                    break
                }
            }

        }
        else {
            #
            # Execute function
            #
            if (! $Global:ColumnsInfoCache[$Class]) {
                $columns = Get-SqlCommand-SelectColumnsInfo $Class

                $Global:ColumnsInfoCache[$Class] = @{
                    primary_key = @($columns | Where-Object { $_.IsPrimaryKey } | ForEach-Object { $_.ColumnName })
                    identity_col = ''
                }
            }

            $primary_key  = $Global:ColumnsInfoCache[$Class].primary_key
            $identity_col = $Global:ColumnsInfoCache[$Class].identity_col

            $function_params = ConvertFrom-Json2 $FunctionParams

            $command = $null
            $query = $null
            # Projection only selective for READS and CREATES.  UPDATES pull only updated columns.
            $projection = if ($function_params['selected_columns'].count -eq 0) { '*' } else { @($function_params['selected_columns'] | ForEach-Object { "`"$_`"" }) -join ', ' }
            
            log verbose "Operation: $Operation"
            log verbose "Projection: $projection"

            switch ($Operation) {
                'Create' {
                    $selection = if ($identity_col) {
                                     "`"$identity_col`" = SCOPE_IDENTITY()"
                                 }
                                 elseif ($primary_key) {
                                     "`"$primary_key`" = '$($function_params[$primary_key])'"
                                 }
                                 else {
                                     @(
                                        $function_params.Keys | ForEach-Object { 
                                            "`"$_`" = $(
                                                if ($null -ne $function_params[$_]) { 
                                                    if([double]::TryParse($function_params[$_], [ref] $null)) {
                                                        $function_params[$_]
                                                    } elseif ($function_params[$_].ToString().Length -gt 255) {
                                                        "'$($function_params[$_].ToString().Substring(0, 255).replace("'", "''"))'"
                                                    } else {
                                                        "'$($function_params[$_].replace("'", "''"))'" 
                                                    }
                                                } else { 'null' }
                                            )"
                                        }  
                                    ) -join ' AND '
                                 }
                    $Values = @(
                        $function_params.Keys | ForEach-Object { 
                            "$(
                                if ($null -ne $function_params[$_]) { 
                                    if([double]::TryParse($function_params[$_], [ref] $null)) {
                                        $function_params[$_]
                                    } elseif ($function_params[$_].ToString().Length -gt 255) {
                                        "'$($function_params[$_].ToString().Substring(0, 255).replace("'", "''"))'"
                                    } else {
                                        "'$($function_params[$_].replace("'", "''"))'" 
                                    }
                                } else { 'null' }
                                )"
                        }  ) -join ', '
                    $command = "INSERT INTO `"$Class`" ($(@($function_params.Keys | ForEach-Object { '"' + $_ + '"' }) -join ', ')) 
                                VALUES ( $Values )"
                    $query = "SELECT $projection FROM `"$Class`" WHERE $selection"
                    break
                }

                'Read' {
                    $selection = if ($function_params['where_clause'].length -eq 0) { '' } else { " WHERE $($function_params['where_clause'])" }
                    log verbose "Selection: $selection"
                    $command = "SELECT $projection FROM `"$Class`" $selection"
                    log verbose "Command: $command"
                    break
                }

                'Update' {
                    if(-not $primary_key -and $function_params.ContainsKey('_-Primary_Key_FieldName-_')) {
                        $primary_key = $function_params['_-Primary_Key_FieldName-_'];
                        # Add quotes around primary key value if it's not numeric, to prevent SQL syntax errors.  This assumes that the primary key is either numeric or string - if your PK is a different type, you may need to adjust this logic.
                        $primary_key_query_value = if([double]::TryParse($function_params[$primary_key], [ref]  $null)) {
                            $function_params[$primary_key]
                        } else {
                            "'$($function_params[$primary_key])'"
                        }
                        $function_params.Remove('_-Primary_Key_FieldName-_');
                    } elseif (-not $primary_key) {
                        log error 'No Primary key found for update operation and no _-Primary_Key_FieldName-_ parameter provided.'
                        throw 'No Primary key found for update operation and no _-Primary_Key_FieldName-_ parameter provided.'
                        break
                    }
                    $nameValues = @(
                        $function_params.Keys | ForEach-Object { 
                            if ($_ -ne $primary_key) { 
                                "`"$_`" = $(
                                    if ($null -ne $function_params[$_]) { 
                                        if([double]::TryParse($function_params[$_], [ref] $null)) {
                                            $function_params[$_]
                                        } elseif ($function_params[$_].ToString().Length -gt 255) {
                                            "'$($function_params[$_].ToString().Substring(0, 255).replace("'", "''"))'"
                                        } else {
                                            "'$($function_params[$_].replace("'", "''"))'" 
                                        }
                                    } else { 'null' }
                                    )"
                            }
                        }  ) -join ', '
                    if($nameValues.Trim().Length -eq 0) {
                        log warning 'No columns provided to update.'
                        #throw 'No columns provided to update.'
                        break
                    }
                    $command = @"
                                UPDATE "$Class" 
                                SET $nameValues 
                                WHERE "$primary_key" = $primary_key_query_value
"@
                    $query =  @"
                                SELECT "$primary_key", $(@($function_params.Keys | ForEach-Object { if ($_ -ne $primary_key) { "`"$_`"" } }) -join ', ') 
                                FROM "$Class" 
                                WHERE "$primary_key" = $primary_key_query_value
"@
                    break
                }

                'Delete' {
                    if(-not $primary_key -and $function_params.ContainsKey('_-Primary_Key_FieldName-_')) {
                        $primary_key = function_params['_-Primary_Key_FieldName-_'];
                        $function_params[$primary_key] = $function_params['_-Primary_Key_Field_Value-_'];
                        # Add quotes around primary key value if it's not numeric, to prevent SQL syntax errors.  This assumes that the primary key is either numeric or string - if your PK is a different type, you may need to adjust this logic.
                        $primary_key_query_value = if([double]::TryParse($function_params[$primary_key], [ref] $null)) {
                            $function_params[$primary_key]
                        } else {
                            "'$($function_params[$primary_key])'"
                        }

                        $function_params.Remove('_-Primary_Key_FieldName-_');
                        $function_params.Remove('_-Primary_Key_Field_Value-_');
                    } elseif (-not $primary_key) {
                        log error 'No Primary key found for update operation and no _-Primary_Key_FieldName-_ parameter provided.'
                        throw 'No Primary key found for update operation and no _-Primary_Key_FieldName-_ parameter provided.'
                        break
                    }
                    $command = "DELETE `"$Class`" WHERE `"$primary_key`" = $primary_key_query_value"
                    break
                }
            }

            if ($command) {
                Log verbose $command
                LogIO info ($command -split ' ')[0] -In -Command $command

                if ($Operation -eq 'Read') {
                    # Streamed output
                    Invoke-odbcCommand ( new-odbcCommand $command)
                }
                else {
					# Log output
                    $rv = Invoke-odbcCommand ( new-odbcCommand $command )
                    LogIO info ( $command -split ' ' )[0] -Out $rv
                    
                    if($query) {
                        Log verbose "Executing follow-up query to retrieve affected record(s): $query"
                        $rv = Invoke-odbcCommand ( new-odbcCommand $query )
                        LogIO info ($query -split ' ')[0] -Out $rv  
                    }

                    $rv
                }
            }
        }
    }
	Close-odbcConnection
    Log verbose "Done"
}


#
# Helper functions
#
function New-odbcCommand {
	param (
		[string] $CommandText
	)
    New-Object System.Data.Odbc.OdbcCommand($CommandText, $Global:odbcConnection)
}

function Dispose-odbcCommand {
    param (
        [System.Data.Odbc.OdbcCommand] $Command
    )
    $Command.Dispose()
}

function Invoke-odbcCommand {
    param (
        [System.Data.Odbc.OdbcCommand] $Command
    )

    function Get-OdbcDataSafe {
        param(
            [Parameter(Mandatory)]
            [System.Data.Odbc.OdbcCommand] $Command,

            [string] $LogPrefix = "ODBC"
        )

        $originalSql = $Command.CommandText.Trim()
        Write-Verbose "$LogPrefix CommandText: $originalSql"
        Log verbose "$LogPrefix CommandText: $originalSql"

        # ---------- Fast path (original query) ----------
        try {
            $adapter = New-Object System.Data.Odbc.OdbcDataAdapter($Command)
            $table   = New-Object System.Data.DataTable
            [void]$adapter.Fill($table)
            return $table.Rows | Select-Object $table.Columns.ColumnName
        }
        catch [System.OverflowException] {
            Write-Warning "$LogPrefix OverflowException on Fill – probing columns..."
            log Warning "$LogPrefix OverflowException on Fill – probing columns..."
        }

        # ---------- Extract table name (simple but usually sufficient) ----------
        $tableName = $null
        if ($originalSql -match '(?i)\bFROM\s+["\[]?([^"\]\s]+)["\]]?') {
            $tableName = $Matches[1]
        }
        if (-not $tableName) {
            throw "Could not determine table name from SQL."
        }

        # ---------- Discover all columns ----------
        $allColumns = @()

        try {
            $schema = $Command.Connection.GetSchema("Columns", @($null, $null, $tableName))
            if ($schema.Rows.Count -gt 0) {
                $allColumns = $schema.Rows | ForEach-Object { $_["COLUMN_NAME"] }
            }
        } catch { }

        if ($allColumns.Count -eq 0) {
            $probeCmd = $Command.Connection.CreateCommand()
            $probeCmd.CommandText = "SELECT * FROM `"$tableName`" WHERE 1=0"
            $rdr = $null
            try {
                $rdr = $probeCmd.ExecuteReader()
                for ($i = 0; $i -lt $rdr.FieldCount; $i++) {
                    $allColumns += $rdr.GetName($i)
                }
            }
            finally { if ($rdr) { $rdr.Close() } }
        }

        if ($allColumns.Count -eq 0) {
            throw "Unable to discover columns for $tableName"
        }

        # ---------- Probe each column ----------
        $goodColumns = [System.Collections.Generic.List[string]]::new()
        $badColumns  = [System.Collections.Generic.List[string]]::new()

        foreach ($col in $allColumns) {
            $testCmd = $Command.Connection.CreateCommand()
            $testCmd.CommandText = "SELECT `"$col`" FROM `"$tableName`" FETCH FIRST 10 ROWS ONLY"
            $testCmd.CommandTimeout = 10

            $rdr = $null
            try {
                $rdr = $testCmd.ExecuteReader()
                if ($rdr.Read()) { [void]$rdr.GetValue(0) }   # force type materialisation
                $goodColumns.Add($col)
            }
            catch [System.OverflowException] {
                Write-Warning "$LogPrefix Excluding column [$col] (OverflowException)"
                log Warning "$LogPrefix Excluding column [$col] (OverflowException)"
                $badColumns.Add($col)
            }
            catch {
                Write-Warning "$LogPrefix Excluding column [$col] ($($_.Exception.Message))"
                log Warning "$LogPrefix Excluding column [$col] ($($_.Exception.Message))"
                $badColumns.Add($col)
            }
            finally { 
                if ($rdr) { $rdr.Close() } 
                if ($testCmd) { $testCmd.Dispose() }
            }
        }

        if ($goodColumns.Count -eq 0) {
            throw "No readable columns found in $tableName"
        }

        # ---------- Build safe SELECT ----------
        $quotedGood = $goodColumns | ForEach-Object { "`"$_`"" }
        $safeSelect = "SELECT $($quotedGood -join ', ') FROM `"$tableName`""

        # Keep any WHERE / ORDER BY / GROUP BY that was present
        if ($originalSql -match '(?is)\bFROM\s+.+?\b(WHERE|ORDER\s+BY|GROUP\s+BY|HAVING)\b(.+)$') {
            $remainder = $Matches[0] -replace '(?is)^FROM\s+["\[]?[^"\]\s]+["\]]?\s*', ''
            $safeSelect += " $remainder"
        }

        Write-Verbose "$LogPrefix Safe SQL: $safeSelect"
        log Verbose "$LogPrefix Safe SQL: $safeSelect"

        # ---------- Fast path again: Fill the safe query ----------
        $safeCmd = $Command.Connection.CreateCommand()
        $safeCmd.CommandText    = $safeSelect
        $safeCmd.CommandTimeout = $Command.CommandTimeout

        $adapter = New-Object System.Data.Odbc.OdbcDataAdapter($safeCmd)
        $table   = New-Object System.Data.DataTable
        [void]$adapter.Fill($table)

        # ---------- Add the bad columns back as NULL ----------
        foreach ($bad in $badColumns) {
            if (-not $table.Columns.Contains($bad)) {
                [void]$table.Columns.Add($bad, [object])
            }
        }

        # Rows already have $null for the newly added columns
        return $table.Rows | Select-Object $table.Columns.ColumnName
    }

    function Invoke-odbcCommand-ExecuteReader {
        param (
            [System.Data.Odbc.OdbcCommand] $Command
        )
        $data_adapter = New-Object System.Data.Odbc.OdbcDataAdapter($Command)
        log verbose "CommandText: $($Command.CommandText)"
        $data_table   = New-Object System.Data.DataTable
        $data_adapter.Fill($data_table) | Out-Null

        # Output data
        $data_table.Rows | Select-Object $data_table.Columns.ColumnName

        $data_table.Dispose()
        $data_adapter.Dispose()
        $Command.Dispose()
    }
	
	function Invoke-odbcCommand-ExecuteNonQuery {
        param (
            [System.Data.Odbc.OdbcCommand] $Command
        )
        log verbose "CommandText: $($Command.CommandText)"
        $Command.ExecuteNonQuery()
		
        $Command.Dispose()
    }

    try {
		if($Command.CommandText -match 'SELECT') {
			#Invoke-odbcCommand-ExecuteReader $Command
            Get-OdbcDataSafe $Command
		} else {
			Invoke-odbcCommand-ExecuteNonQuery $Command
		}
    }
    catch {
        Log error "Failed: $_"
        Write-Error $_
    }
}


function Open-odbcConnection {
    param (
        [string] $ConnectionParams
    )

    $connection_params = ConvertFrom-Json2 $ConnectionParams
    $connection_string =  "DSN=$($connection_params.DSN);UID=$($connection_params.username);PWD=$($connection_params.password)"
    Log verbose $connection_string

    if ($Global:odbcConnection -and $connection_string -ne $Global:odbcConnectionString) {
        Log verbose "odbcConnection connection parameters changed"
        Close-odbcConnection
    }

    if ($Global:odbcConnection -and $Global:odbcConnection.State -ne 'Open') {
        Log warn "odbcConnection State is '$($Global:odbcConnection.State)'"
        Close-odbcConnection
    }

    if ($Global:odbcConnection) {
        Log debug "Reusing ODBC Connection"
    }
    else {
        Log verbose "Opening ODBC Connection '$connection_string'"

        try {
            $connection = New-Object System.Data.Odbc.OdbcConnection($connection_string)
            $connection.open();

            $Global:odbcConnection       = $connection
            $Global:odbcConnectionString = $connection_string

            $Global:ColumnsInfoCache = @{}
        }
        catch {
            Log warn "Failed: $($_)"
            Write-Error $_
        }

        Log verbose "Done"
    }
}

function Get-SqlCommand-SelectColumnsInfo {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        [string] $Table,

        [string] $Schema   = $null,   # usually null for FileMaker
        [string] $Catalog  = $null    # sometimes FM filename without extension
    )

    Log verbose "Retrieving column metadata for table `"$Table`""
 
    # Get PK info
    $pkColumns = @()

    # Attempt PrimaryKeys
    try {
        $pkTable = $Global:odbcConnection.GetSchema("PrimaryKeys", @($null, $null, $Table, $null))
        $pkColumns = $pkTable.Rows | ForEach-Object { $_.COLUMN_NAME }
    }
    catch { 
        Log warn "GetSchema('PrimaryKeys') failed: $($_.Exception.Message)."
    }

    # If empty, try Indexes fallback (optional)
    if (-not $pkColumns) {
        try {
            $idxTable = $Global:odbcConnection.GetSchema("Indexes", @($null, $null, $Table))
            $uniqueIdx = $idxTable.Rows | Where-Object { [bool]$_["PRIMARY"] -or [bool]$_["UNIQUE"] }
            $pkColumns = $uniqueIdx | ForEach-Object { $_.COLUMN_NAME } | Select-Object -Unique
        }
        catch { 
            Log warn "GetSchema('Indexes') fallback also failed: $($_.Exception.Message)."
        }
    }
 
    # Try GetSchema first (cleaner, but may fail on buggy FM driver)
    try {
        $restrictions = @($Catalog, $Schema, $Table, $null)
        $schemaTable = $Global:odbcConnection.GetSchema("Columns", $restrictions)

        if ($schemaTable.Rows.Count -gt 0) {
            Log verbose "GetSchema succeeded - using metadata directly"
            return (Format-SchemaOutput $schemaTable $pkColumns)
        }
    }
    catch {
        Log warning "GetSchema('Columns') failed: $($_.Exception.Message). Falling back to ExecuteReader method."
    }

    # Fallback: Prepare SELECT with TOP 0 or equivalent to get metadata only
    try {
		$skipFormat = $false
        # Use a no-rows query to minimize work (TOP 0 works on SQL Server/PostgreSQL/MySQL; FileMaker ODBC accepts it too in most cases)
        #$commandText = "SELECT TOP 0 * FROM `"$Table`""   # safe; most drivers return empty result set + metadata

        # Alternative variants if TOP 0 fails on your driver:
        $commandText = "SELECT * FROM `"$Table`" WHERE 1=0"
        # $commandText = "SELECT * FROM `"$Table`" FETCH FIRST 0 ROWS ONLY"  # ANSI style, works on many

        $sqlCommand = New-Object System.Data.Odbc.OdbcCommand($commandText, $Global:odbcConnection)
        
        # Open reader (should be empty)
        $reader = $sqlCommand.ExecuteReader()
		
        # Get metadata without consuming rows
		try {
			$schemaTable = $reader.GetSchemaTable()
			
		} catch {
			log warning "GetSchemaTable erroring with error $_"
			$schemaTable = @()
			if($reader.FieldCount -gt 0) {
				log warning "Manually extracting Column Names"
				$skipFormat = $true
				for ($i = 0; $i -lt $reader.FieldCount; $i++) {
					$colName = $reader.GetName($i)

					# Basic type info (may be limited)
					$dataTypeName = $reader.GetDataTypeName($i)

					# Heuristic for Primary Key
					$isPk = $false
					if (-not $isPk) {
						if ($colName -match '(?i)^(ID|PrimaryKey|RecordID|UUID|__ID|Key|PK_)') {
							$isPk = $true
						}
						elseif ($i -eq 0 -and $colName -match '(?i)ID|Key') {
							$isPk = $true
						}
					}

					$schemaTable += [PSCustomObject]@{
						ColumnName      = $colName
						OrdinalPosition = $i + 1
						DataTypeName    = $dataTypeName
						SqlDbType       = $null                  # Not available in this method
						ColumnSize      = $null
						DecimalDigits   = $null
						IsNullable      = $null                  # Not reliably available
						IsAutoIncrement = $null
						IsPrimaryKey    = $isPk
					}
				}
			}
		} finally {
			$reader.Close()
			$reader.Dispose()
			$sqlCommand.Dispose()
		}
		
        if ($null -eq $schemaTable -or $schemaTable.Rows.Count -eq 0) {
            Log warning "No columns returned in fallback method for table '$Table'"
            return $null
        }

        Log verbose "Fallback ExecuteReader + GetSchemaTable succeeded"
		if($skipFormat) {
			return $schemaTable
		} else {
			return (Format-SchemaOutput $schemaTable $pkcolumns)
		}
    }
    catch {
        log Error "Fallback method also failed: $($_.Exception.Message)"
        Write-Error "Fallback method also failed: $($_.Exception.Message)"
        return $null
    }
}

# Helper to standardize output (same columns whether from GetSchema or GetSchemaTable)
# Helper to standardize output (PS 5.1 compatible)
function Format-SchemaOutput {
    param (
        [System.Data.DataTable] $dt,
        [string[]] $pkColumns = @()
    )

    $result = $dt.Rows | ForEach-Object {
        $row = $_

        function Get-Value($keys) {
            foreach ($key in $keys) {
                if ($null -ne $row[$key] -and $row[$key] -ne [DBNull]::Value) {
                    return $row[$key]
                }
            }
            return $null
        }

        $colName = Get-Value @('ColumnName', 'COLUMN_NAME')

        $isPk = if ($colName) { $colName -in $pkColumns } else { $false }

        $isAuto = $false
        $autoVal = Get-Value @('IsIdentity', 'IS_AUTOINCREMENT', 'AUTO_INCREMENT')
        if ($null -ne $autoVal) {
            $isAuto = [bool]$autoVal
        }

        $nullableVal = Get-Value @('AllowDBNull', 'IS_NULLABLE')

        $isNullable = if ($nullableVal -is [bool]) { 
                          $nullableVal 
                      } 
                      elseif ($nullableVal -eq 'YES') { 
                          $true 
                      } 
                      else { 
                          $false 
                      }

        [PSCustomObject]@{
            ColumnName      = $colName
            OrdinalPosition = Get-Value @('ColumnOrdinal', 'ORDINAL_POSITION')
            DataTypeName    = Get-Value @('DataTypeName', 'TYPE_NAME')
            SqlDbType       = Get-Value @('ProviderType', 'DATA_TYPE')
            ColumnSize      = Get-Value @('ColumnSize', 'COLUMN_SIZE')
            DecimalDigits   = Get-Value @('NumericScale', 'DECIMAL_DIGITS')
            IsNullable      = $isNullable
            IsAutoIncrement = $isAuto
            IsPrimaryKey    = $isPk
        }
    } | Where-Object { $null -ne $_.ColumnName } | Sort-Object OrdinalPosition

    return $result
}

function Close-odbcConnection {
    if ($Global:odbcConnection) {
        Log verbose "Closing odbcConnection"

        try {
            $Global:odbcConnection.Close()
            $Global:odbcConnection = $null
        }
        catch {
            # Purposely ignoring errors
        }

        Log verbose "Done"
    }
}
