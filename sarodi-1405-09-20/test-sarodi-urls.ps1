# test-sarodi-urls.ps1
# Tests the 24 legacy QR URLs (+ Aral), redirect checks for old Persian URLs,
# and every header/home/footer target on sarodi.co/new.
# Run from a PC inside Iran WITHOUT VPN (the host resets foreign connections):
#   powershell -ExecutionPolicy Bypass -File .\test-sarodi-urls.ps1
# Output: sarodi-url-test-<date>.csv next to this script (UTF-8 with BOM, opens in Excel).
# The script is ASCII-only on purpose; Persian URLs are percent-encoded.
# Requires Windows PowerShell 5.1+ (default on Windows 10/11) or PowerShell 7.

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36'
$MaxHops = 10

function Get-Hop([string]$url) {
    $req = [System.Net.HttpWebRequest]::Create($url)
    $req.Method = 'GET'
    $req.AllowAutoRedirect = $false
    $req.UserAgent = $UA
    $req.Timeout = 20000
    $req.ReadWriteTimeout = 20000
    $req.KeepAlive = $false
    $resp = $null
    try {
        $resp = $req.GetResponse()
    } catch {
        # .NET exceptions arrive wrapped; walk down to the WebException
        $ex = $_.Exception
        while ($ex -and -not ($ex -is [System.Net.WebException])) { $ex = $ex.InnerException }
        if ($ex -and $ex.Response) {
            $resp = $ex.Response
        } else {
            $msg = if ($ex) { [string]$ex.Status } else { $_.Exception.Message }
            return @{ Status = 'ERR: ' + $msg; Location = $null; Title = '' }
        }
    }
    $status = [int]$resp.StatusCode
    $loc = $resp.Headers['Location']
    $title = ''
    if ($status -eq 200 -or $status -eq 404) {
        try {
            $sr = [System.IO.StreamReader]::new($resp.GetResponseStream(), [System.Text.Encoding]::UTF8)
            $buf = [char[]]::new(300000)
            $n = $sr.ReadBlock($buf, 0, $buf.Length)
            $html = [string]::new($buf, 0, $n)
            $m = [regex]::Match($html, '<title[^>]*>(.*?)</title>', 'Singleline,IgnoreCase')
            if ($m.Success) { $title = [System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value.Trim()) }
            $sr.Close()
        } catch { $title = '(title read error)' }
    }
    $resp.Close()
    return @{ Status = $status; Location = $loc; Title = $title }
}

function Test-Url($group, $row, $label, [string]$url, $expect) {
    $chain = @(); $current = $url; $first = $null; $final = $null
    for ($i = 0; $i -lt $MaxHops; $i++) {
        $h = Get-Hop $current
        if ($null -eq $first) { $first = $h.Status }
        if (($h.Status -is [int]) -and $h.Status -ge 300 -and $h.Status -lt 400 -and $h.Location) {
            $next = [System.Uri]::new([System.Uri]::new($current), $h.Location).AbsoluteUri
            $chain += ('{0} -> {1}' -f $h.Status, [System.Uri]::UnescapeDataString($next))
            $current = $next
            continue
        }
        $final = $h; break
    }
    if ($null -eq $final) { $final = @{ Status = 'TOO MANY REDIRECTS'; Title = '' } }
    $match = ''
    if ($expect) {
        $decoded = [System.Uri]::UnescapeDataString($current).ToLower().TrimEnd('/')
        $want = $expect.ToLower().TrimEnd('/')
        $match = if ($decoded.EndsWith($want) -and $final.Status -eq 200) { 'OK' } else { 'CHECK' }
    }
    [pscustomobject]@{
        Group        = $group
        Row          = $row
        Label        = $label
        StartUrl     = [System.Uri]::UnescapeDataString($url)
        FirstStatus  = $first
        Redirects    = ($chain -join ' | ')
        FinalUrl     = [System.Uri]::UnescapeDataString($current)
        FinalStatus  = $final.Status
        FinalTitle   = $final.Title
        Expected     = $expect
        Match        = $match
        TestedAt     = (Get-Date -Format 'yyyy-MM-dd HH:mm')
    }
}

$R = 'https://sarodi.co'
$N = 'https://sarodi.co/new'
$tests = @()

# A) Legacy QR URLs printed on packaging (exact case). Third item = expected /new/ destination.
$legacy = @(
    @(1,'Glorya','/new/product/glorya/'), @(2,'Planet','/new/product/planet/'), @(3,'Mahtab','/new/product/mahtab/'),
    @(4,'Flat','(decision: must reach BOTH flat and flat-200)'), @(5,'Homaak','/new/product/homaak/'),
    @(6,'aras','/new/product/aras/'), @(7,'arvand','/new/product/arvand/'), @(8,'caspian','/new/product/caspian/'),
    @(9,'Hirmand','/new/product/hirmand/'), @(10,'Hi-Sink','/new/product/hi-sink/'), @(11,'Kenzo','/new/product/kenzo/'),
    @(12,'persian','/new/product/persian/'), @(13,'Prima','/new/product/prima/'), @(14,'Roma','/new/product/roma/'),
    @(15,'Royan','/new/product/royan/'), @(16,'Verona','(check packaging: tissue verona or verona-stool)'),
    @(17,'Zima','/new/product/zima/'), @(18,'concealed-cistern-hung','/new/product/concealed-cistern-hung/'),
    @(19,'Imaa','/new/product/imaa/'), @(20,'imen','(no product found)'),
    @(21,'concealed-cistern-pan','/new/product/concealed-cistern-pan/'), @(22,'Ferron','/new/product/ferron/'),
    @(23,'bottom-entry-floater','(no product found)'), @(24,'Ferronplus','(no product found)'),
    @(25,'Aral','(outside the 24 list; models 100/200)')
)
Write-Host 'Testing legacy QR URLs...'
foreach ($l in $legacy) {
    $exp = if ($l[2] -like '(*') { $null } else { $l[2] }
    $tests += Test-Url 'A-legacy-QR' $l[0] $l[2] ($R + '/product/' + $l[1]) $exp
}

# B) Redirect checks for old Persian / renamed URLs inside /new/
$redir = @(
    @('category accessories (fa slug)', '/product-category/%D8%A7%DA%A9%D8%B3%D8%B3%D9%88%D8%B1%DB%8C/', '/new/product-category/accessories/'),
    @('category actuator plates (fa slug)', '/product-category/%D8%B5%D9%81%D8%AD%D9%87-%DA%A9%D9%84%DB%8C%D8%AF/', '/new/product-category/actuator-plates/'),
    @('product minima (fa slug) - control', '/product/%D9%85%DB%8C%D9%86%DB%8C%D9%85%D8%A7/', '/new/product/minima/'),
    @('kit old slug', '/product/wall-hung-frame-kit-concealed-pipe/', '/new/product/wallhung-structure-kit/'),
    @('caspian-plus old slug', '/product/caspian-plus/', '/new/product/caspianplus/'),
    @('old /place/ category (expected 404)', '/product-category/place/', $null)
)
Write-Host 'Testing redirects...'
$i = 0
foreach ($r in $redir) { $i++; $tests += Test-Url 'B-redirects' $i $r[0] ($N + $r[1]) $r[2] }

# C) Menu, home and footer targets (all should end 200; privacy-policy is a draft today)
$paths = @(
    '/', '/shop/', '/blog/', '/magazine/', '/about-us/', '/contact-us/', '/faq/', '/compare/', '/wishlist/', '/cart/', '/my-account/',
    '/privacy-policy/', '/category/sustainability/',
    '/product-category/flush/', '/product-category/liquid-dispenser/', '/product-category/tissue-dispenser/',
    '/product-category/accessories/', '/product-category/actuator-plates/',
    '/product/caspianplus/', '/product/caspian/', '/product/persian/', '/product/aras/', '/product/arvand/', '/product/hirmand/',
    '/product/concealed-cistern-hung/', '/product/concealed-cistern-pan/', '/product/wallhung-structure-kit/', '/product/double-wall-hung-kit/',
    '/product/homaak/', '/product/planet/', '/product/ferron/', '/product/flat/', '/product/flat-200/', '/product/persoma/',
    '/product/roma/', '/product/verona/', '/product/prima/', '/product/hi-sink/', '/product/zima/', '/product/glorya/',
    '/product/venice/', '/product/verona-stool/'
)
Write-Host 'Testing site links...'
$i = 0
foreach ($p in $paths) { $i++; $tests += Test-Url 'C-site-links' $i $p ($N + $p) $null }

$dir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
$stamp = Get-Date -Format 'yyyyMMdd-HHmm'
$out = Join-Path $dir ("sarodi-url-test-$stamp.csv")
$enc = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }
$tests | Export-Csv -Path $out -NoTypeInformation -Encoding $enc

Write-Host ''
Write-Host ('Saved: ' + $out)
Write-Host ''
Write-Host 'Final status counts:'
$tests | Group-Object FinalStatus | Sort-Object Name | ForEach-Object { Write-Host ('  {0}: {1}' -f $_.Name, $_.Count) }
Write-Host ''
Write-Host 'Needs attention (final status not 200, or Match = CHECK):'
$tests | Where-Object { $_.FinalStatus -ne 200 -or $_.Match -eq 'CHECK' } |
    Format-Table Group, Row, StartUrl, FinalStatus, FinalUrl -AutoSize
