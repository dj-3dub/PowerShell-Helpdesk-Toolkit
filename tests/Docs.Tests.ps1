Describe 'README and images' {
    BeforeAll {
        $repo = Split-Path $PSScriptRoot -Parent
        $menu = Get-Content (Join-Path $repo 'scripts/Invoke-HelpdeskToolkit.ps1') -Raw -Encoding UTF8
        $readme = (Get-Content (Join-Path $repo 'README.md') -Raw -Encoding UTF8) -replace "`r", ''
        $options = [regex]::Matches($menu, "(?m)^    '(\d+)' = 'Invoke-(\w+)'")
    }
    It 'lists the menu exactly as the toolkit shows it' {
        $lines = [regex]::Matches($menu, 'Write-Host "([ \d]\d\)  .+)"') | ForEach-Object { $_.Groups[1].Value }
        $lines.Count | Should -Be $options.Count
        $readme.Contains($lines -join "`n") | Should -BeTrue
    }
    It 'places every tool in the coverage table once' {
        $listed = [regex]::Matches($readme, '(?m)^\| \S+ \| \*\*[^|]+\*\* \| ([\d ]+(?:\u00B7 \d+ ?)*)') | ForEach-Object { [regex]::Matches($_.Groups[1].Value, '\d+').Value }
        $expected = $options | Where-Object { $_.Groups[2].Value -notlike 'View*' } | ForEach-Object { $_.Groups[1].Value }
        ($listed | Sort-Object { [int]$_ }) -join ',' | Should -Be (($expected | Sort-Object { [int]$_ }) -join ',')
    }
    It 'shows the current number of options, and every image exists' {
        Get-Content (Join-Path $repo 'docs/images/banner.svg') -Raw | Should -Match ">$($options.Count) options<"
        $readme | Should -Match "Toolkit: $($options.Count) options"
        $images = [regex]::Matches($readme, 'src="(docs/[^"]+)"') | ForEach-Object { $_.Groups[1].Value }
        $images.Count | Should -Be 3
        foreach ($image in $images) { Join-Path $repo $image | Should -Exist }
    }
}
