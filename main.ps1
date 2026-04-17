$config = Get-Content -Raw -Path "$PSScriptRoot\config.json" | ConvertFrom-Json
$client_id = $config.client_id
$client_secret = $config.client_secret
$redirect_uri = "http://localhost:8080"
$url = "https://login.microsoftonline.com/common/oauth2/v2.0/authorize?tenant=common&response_type=code&client_id=$client_id&redirect_uri=$redirect_uri&state=null&scope=Tasks.Read"

function Get-AccessToken($code) {
    $headers = @{'Content-Type' = 'application/x-www-form-urlencoded' }
    $payload = @{
        'grant_type'    = 'authorization_code'
        'client_id'     = $client_id
        'client_secret' = $client_secret
        'code'          = $code
        'redirect_uri'  = $redirect_uri
        'scope'         = "Tasks.Read"
    }
    $response = Invoke-WebRequest -Uri 'https://login.microsoftonline.com/common/oauth2/v2.0/token' `
        -Method Post `
        -Headers $headers `
        -Body $payload

    $obj = $response.Content | ConvertFrom-Json
    $obj.access_token
}

function Set-OutputStream($context, $buffer) {
    $context.Response.ContentLength64 = $buffer.Length
    $context.Response.OutputStream.Write($buffer, 0, $buffer.Length)
    $context.Response.OutputStream.Close()
}

function Invoke-GraphGet {
    param([string]$Token, [string]$Url)

    $headers = @{ Authorization = "Bearer $Token" }
    $results = @()

    $nextUrl = $Url
    do {
        $page = Invoke-RestMethod -Method Get -Uri $nextUrl -Headers $headers
        if ($null -ne $page.value) {
            $results += $page.value
        }
        if ($page.PSObject.Properties.Name.Contains('@odata.nextLink')) {
            $nextUrl = $page.'@odata.nextLink'
        }
        else {
            $nextUrl = $null
        }
    } while ($nextUrl)

    write-output $results -NoEnumerate
}

function Export-Lists($accessToken) {
    $lists = Invoke-GraphGet -Token $accessToken -Url "https://graph.microsoft.com/v1.0/me/todo/lists/delta"

    write-host "Exporting lists to lists.json"
    # $lists | ConvertTo-Json -depth 100 | Out-File "out/lists.json"

    foreach ($list in $lists) {
        Write-Host "[Microsoft Todo Migration] Fetching tasks for list '$($list.displayName)' ($($list.id))"
        $list | Add-Member -NotePropertyName 'tasks' -NotePropertyValue @() -Force
        $list.tasks = Invoke-GraphGet -Token $accessToken -Url "https://graph.microsoft.com/v1.0/me/todo/lists/$($list.id)/tasks"
        Write-Host "[Microsoft Todo Migration] Got $($list.tasks.Count) tasks for list '$($list.displayName)'"
    }
    $lists | ConvertTo-Json -depth 100 | Out-File "out/lists.json"
}

$http = [System.Net.HttpListener]::new()
$http.Prefixes.Add("http://localhost:8080/")
$http.Start()

if ($http.IsListening) {
    Write-Host " HTTP Server Ready!  " -f 'black' -b 'gre'
    Write-Host "Listening $redirect_uri"
}

try {
    while ($http.IsListening) {
        $contextTask = $http.GetContextAsync()
        while (-not $contextTask.AsyncWaitHandle.WaitOne(200)) { }
        $context = $contextTask.GetAwaiter().GetResult()

        if ($context.Request.HttpMethod -eq 'GET' -and $context.Request.Url.AbsolutePath -eq '/' -and $context.Request.QueryString.AllKeys.Count -eq 0) {
            $here = "<a href='$url'>here</a>"
            [string]$html = "<h1>Microsoft To Do exporter</h1><p>Click $here to authorize and export all</p>"
            $buffer = [System.Text.Encoding]::UTF8.GetBytes($html)
            Set-OutputStream $context $buffer
        }

        if ($context.Request.HttpMethod -eq 'GET' -and $context.Request.Url.AbsolutePath.TrimStart('/') -eq '' -and $context.Request.QueryString.AllKeys.Contains("code")) {
            $code = $context.Request.QueryString['code']

            $accessToken = Get-AccessToken $code

            $buffer = [System.Text.Encoding]::UTF8.GetBytes($accessToken)
            write-host "$accessToken"
            Set-OutputStream $context $buffer

            Export-Lists $accessToken

            $http.Stop()
        }

        if ($context.Request.HttpMethod -eq 'GET' -and $context.Request.QueryString.AllKeys.Contains("error")) {
            [string]$html = $context.Request.QueryString['error_description']
            $buffer = [System.Text.Encoding]::UTF8.GetBytes($html)
            Set-OutputStream $context $buffer
        }
    }
}
finally {
    $http.Stop()
}