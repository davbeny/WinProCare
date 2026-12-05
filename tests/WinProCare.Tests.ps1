# Requires Pester 5. Run on Windows: Invoke-Pester .\tests
BeforeAll {
    $script:root = Split-Path $PSScriptRoot -Parent
    Import-Module (Join-Path $script:root 'src\WinProCare.psm1') -Force
}

Describe 'Source files' {
    It 'all parse without syntax errors' {
        $files = Get-ChildItem $script:root -Recurse -Include *.ps1, *.psm1, *.psd1
        foreach ($file in $files) {
            $errors = $null
            [void][System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$errors)
            $errors | Should -BeNullOrEmpty -Because $file.Name
        }
    }
    It 'translations have the same keys' {
        $fr = Import-PowerShellDataFile (Join-Path $script:root 'src\lang\fr.psd1')
        $en = Import-PowerShellDataFile (Join-Path $script:root 'src\lang\en.psd1')
        ($fr.Keys | Sort-Object) | Should -Be ($en.Keys | Sort-Object)
    }
}

Describe 'Task catalog' {
    It 'runs the restore point first' {
        (Get-WpcTaskCatalog)[0].Id | Should -Be 'RestorePoint'
    }
    It 'has a name and description for every task' {
        foreach ($task in Get-WpcTaskCatalog) {
            Get-WpcString "task.$($task.Id).name" | Should -Not -Be "task.$($task.Id).name"
            Get-WpcString "task.$($task.Id).desc" | Should -Not -Be "task.$($task.Id).desc"
        }
    }
}

Describe 'Profiles' {
    It '<name> only references existing tasks' -ForEach @(@{ name = 'Checkup' }, @{ name = 'Cleanup' }, @{ name = 'Full' }) {
        $ids = (Get-WpcTaskCatalog).Id
        foreach ($id in Get-WpcProfile -Name $name) { $ids | Should -Contain $id }
    }
    It 'Checkup is read only' {
        $changing = (Get-WpcTaskCatalog | Where-Object { $_.ModifiesSystem }).Id
        foreach ($id in Get-WpcProfile -Name Checkup) { $changing | Should -Not -Contain $id }
    }
}

Describe 'Temporary file safety' {
    It 'refuses <path>' -ForEach @(
        @{ path = '' }, @{ path = 'C:\' }, @{ path = 'C:\Windows' }, @{ path = 'C:\Temp' }, @{ path = 'C:\Users\me' }
    ) {
        Test-WpcSafeTempRoot $path | Should -BeFalse
    }
    It 'accepts a user temp folder' {
        Test-WpcSafeTempRoot 'C:\Users\me\AppData\Local\Temp' | Should -BeTrue
    }
    It 'deletes nothing in preview mode' {
        $file = New-Item (Join-Path $TestDrive 'a\old.tmp') -ItemType File -Force
        (Remove-WpcOldFiles -Root (Join-Path $TestDrive 'a') -OlderThan (Get-Date).AddDays(1) -Preview).Count | Should -Be 1
        $file.FullName | Should -Exist
    }
    It 'keeps recent files' {
        $file = New-Item (Join-Path $TestDrive 'b\new.tmp') -ItemType File -Force
        Remove-WpcOldFiles -Root (Join-Path $TestDrive 'b') | Out-Null
        $file.FullName | Should -Exist
    }
    It 'does not follow junctions' {
        $outside = New-Item (Join-Path $TestDrive 'outside\keep.txt') -ItemType File -Force
        New-Item (Join-Path $TestDrive 'c') -ItemType Directory -Force | Out-Null
        New-Item (Join-Path $TestDrive 'c\link') -ItemType Junction -Target $outside.DirectoryName | Out-Null
        Remove-WpcOldFiles -Root (Join-Path $TestDrive 'c') -OlderThan (Get-Date).AddDays(1) | Out-Null
        $outside.FullName | Should -Exist
    }
}

Describe 'Calculations' {
    It 'computes CPU as a percentage of all processors' {
        $a = [pscustomobject]@{ ProcessId = 4; CreationDate = 'x'; Name = 'p'; KernelModeTime = 0; UserModeTime = 0; ReadTransferCount = 0; WriteTransferCount = 0; WorkingSetSize = 10 }
        $b = $a.PSObject.Copy(); $b.UserModeTime = 100000000; $b.ReadTransferCount = 1000
        $r = Measure-WpcProcessDelta -Before $a -After $b -Seconds 10 -Processors 4
        $r.CpuPercent | Should -Be 25
        $r.IoBytesPerSecond | Should -Be 100
    }
    It 'recognises security updates only' {
        Test-WpcSecurityCategory '0FA1201D-4330-4FA8-8AE9-B877473B6441' | Should -BeTrue
        Test-WpcSecurityCategory '00000000-0000-0000-0000-000000000000' | Should -BeFalse
    }
}

Describe 'Strings' {
    It 'formats a single zero value' {
        Set-WpcLanguage -Language en
        Get-WpcString 'network.flush' @(0) | Should -Match 'exit code 0$'
    }
}

Describe 'French texts' {
    It 'keep their apostrophes' {
        $fr = Import-PowerShellDataFile (Join-Path $script:root 'src\lang\fr.psd1')
        $fr['ui.disk.open'] | Should -Match "l'Explorateur"
        $lost = @($fr.Values | Where-Object { $_ -cmatch '\b(lExplorateur|lexploration|lespace|lanalyse|dabord|derreurs|nest|quun|dau|Lespace)\b' })
        $lost.Count | Should -Be 0
    }
}

Describe 'Disk analysis' {
    It 'adds up sizes and ignores junctions' {
        $root = Join-Path $TestDrive 'scan'
        New-Item (Join-Path $root 'a\b') -ItemType Directory -Force | Out-Null
        [IO.File]::WriteAllBytes((Join-Path $root 'a\b\two.bin'), (New-Object byte[] 2048))
        [IO.File]::WriteAllBytes((Join-Path $root 'a\one.bin'), (New-Object byte[] 1024))
        New-Item (Join-Path $root 'link') -ItemType Junction -Target (Join-Path $root 'a') | Out-Null
        InModuleScope WinProCare -Parameters @{ root = $root } {
            $result = Invoke-WpcDiskUsage -Root $root
            $result.Status | Should -Be 'Success'
            ($result.Details -join "`n") | Should -Match '3\.0 KB|3,0 KB'
            ($result.Details -join "`n") | Should -Not -Match 'link'
            [WinProCare.DiskScanner]::Scan($root, 5, @{ Requested = $true }).Cancelled | Should -BeTrue
        }
    }
}

Describe 'Report' {
    It 'encodes HTML' {
        $result = New-WpcResult Success '<script>x</script>'
        $path = Export-WpcReport -Result $result -Directory (Join-Path $TestDrive 'r')
        Get-Content $path -Raw | Should -Not -Match '<script>'
    }
}

Describe 'Recommendations' {
    BeforeAll { Set-WpcLanguage -Language en }
    It 'says nothing about facts it does not have' {
        @(ConvertTo-WpcRecommendation -Facts @{}).Count | Should -Be 0
    }
    It 'ignores healthy values' {
        $facts = @{ disks = ''; space = @{ Free = 50GB; Total = 100GB }; reboot = $false; defender = $true; temp = 1MB; browser = 1MB; bin = @{ Count = 0; Bytes = 0 }; startup = 3; updates = 0; reports = 0 }
        @(ConvertTo-WpcRecommendation -Facts $facts).Count | Should -Be 0
    }
    It 'sorts by severity, then by benefit' {
        $facts = @{ disks = 'Disk A'; space = @{ Free = 5GB; Total = 100GB }; reboot = $true; defender = $false; temp = 1GB; browser = 2GB; bin = @{ Count = 2; Bytes = 3GB }; startup = 20; updates = 2; reports = 200MB }
        $all = @(ConvertTo-WpcRecommendation -Facts $facts)
        $all.Count | Should -Be 10
        $all[0].Severity | Should -Be 3
        $all[-1].Severity | Should -Be 1
        ($all | Where-Object Severity -eq 1)[0].Id | Should -Be 'bin'
        foreach ($item in $all) {
            foreach ($text in $item.Title, $item.Why, $item.Risk) { $text | Should -Not -Match '^reco\.|\{\d' }
        }
    }
    It 'only references existing tasks' {
        $facts = @{ temp = 1GB; browser = 2GB; bin = @{ Count = 2; Bytes = 3GB }; updates = 2; reports = 200MB }
        $ids = (Get-WpcTaskCatalog).Id
        foreach ($id in (ConvertTo-WpcRecommendation -Facts $facts).TaskId) { $ids | Should -Contain $id }
    }
    It 'keeps five and lists failed checks as not verified' {
        $checks = [ordered]@{ disks = { 'Disk A' }; reboot = { $true }; updates = { 1 }; temp = { 1GB }; browser = { 1GB }; startup = { 30 }; space = { throw 'nope' } }
        $analysis = Invoke-WpcAnalysis -Checks $checks
        $analysis.Recommendations.Count | Should -Be 5
        $analysis.Others | Should -Be 1
        $analysis.Checked | Should -Be 6
        $analysis.Unavailable.Count | Should -Be 1
    }
}

Describe 'Treemap' {
    It 'fills the area without leaving it' {
        $rects = @(Get-WpcTreemap -Value 60, 30, 20, 10, 5, 1, 0 -Width 600 -Height 400)
        $rects.Count | Should -Be 6
        ($rects | ForEach-Object { $_.Width * $_.Height } | Measure-Object -Sum).Sum | Should -BeGreaterThan 239999
        foreach ($r in $rects) {
            ($r.X + $r.Width) | Should -BeLessOrEqual 600.01
            ($r.Y + $r.Height) | Should -BeLessOrEqual 400.01
        }
    }
    It 'returns nothing for an empty folder' {
        @(Get-WpcTreemap -Value 0 -Width 600 -Height 400).Count | Should -Be 0
    }
}

Describe 'Disk explorer' {
    It 'builds a tree whose entries add up' {
        $root = Join-Path $TestDrive 'tree'
        New-Item (Join-Path $root 'big\sub') -ItemType Directory -Force | Out-Null
        [IO.File]::WriteAllBytes((Join-Path $root 'big\sub\large.bin'), (New-Object byte[] (3MB)))
        [IO.File]::WriteAllBytes((Join-Path $root 'small.txt'), (New-Object byte[] 10))
        $scan = Invoke-WpcDiskScan -Root $root
        $scan.Root.Bytes | Should -Be (3MB + 10)
        $items = [WinProCare.DiskScanner]::GetItems($scan.Root)
        $items[0].Name | Should -Be 'big'
        $items[0].IsFolder | Should -BeTrue
        $items[1].IsRest | Should -BeTrue
        $sub = [WinProCare.DiskScanner]::GetItems($items[0].Node)[0]
        [WinProCare.DiskScanner]::GetItems($sub.Node)[0].Name | Should -Be 'large.bin'
        $sub.Path | Should -Be (Join-Path ([IO.Path]::GetFullPath($root)) 'big\sub')
    }
    It 'reads paths longer than 260 characters' {
        $root = Join-Path $TestDrive 'long'
        $deep = [IO.Path]::GetFullPath($root)
        foreach ($i in 1..6) { $deep = Join-Path $deep ('d' * 50) }
        [void][IO.Directory]::CreateDirectory("\\?\$deep")
        [IO.File]::WriteAllBytes("\\?\$deep\f.bin", (New-Object byte[] 100))
        $scan = Invoke-WpcDiskScan -Root $root
        $scan.Root.Bytes | Should -Be 100
        $scan.Inaccessible | Should -Be 0
        [IO.Directory]::Delete("\\?\$([IO.Path]::GetFullPath($root))", $true)
    }
}

Describe 'Reversible cleanup' {
    BeforeAll {
        Set-WpcLanguage -Language en
        Mock Test-WpcAdmin -ModuleName WinProCare { $false }
        function New-OldFile($path) {
            $file = New-Item $path -ItemType File -Force -Value 'content'
            $file.CreationTime = (Get-Date).AddDays(-3); $file.LastWriteTime = (Get-Date).AddDays(-3)
            $file.FullName
        }
    }
    It 'sets files aside, records the run and restores them' {
        $base = Join-Path $TestDrive 'flow'
        $temp = Join-Path $base 'Temp'
        $data = Join-Path $base 'data'
        $old = New-OldFile (Join-Path $temp 'deep\old.tmp')
        $saved = $env:TEMP
        try {
            $env:TEMP = $temp
            $run = Invoke-WpcRun -TaskId CleanTemp -DataDirectory $data -ReportDirectory (Join-Path $base 'r')
            $old | Should -Not -Exist
            $entry = @(Get-WpcHistory -DataDirectory $data)[0]
            $entry.Id | Should -Be $run.Id
            $entry.RestorableFiles | Should -Be 1
            $outcome = Restore-WpcQuarantine -Id $run.Id -DataDirectory $data
        }
        finally { $env:TEMP = $saved }
        $outcome.Restored | Should -Be 1
        Get-Content $old -Raw | Should -Be 'content'
        @(Get-WpcHistory -DataDirectory $data)[0].RestorableFiles | Should -Be 0
    }
    It 'never overwrites and never restores outside the allowed folder' {
        $base = Join-Path $TestDrive 'guard'
        $data = Join-Path $base 'data'
        $id = '20260101_000000_000'
        $folder = Join-Path $data "Quarantine\$id"
        $a = New-OldFile (Join-Path $base 'Temp\a.tmp')
        Remove-WpcOldFiles -Root (Join-Path $base 'Temp') -Quarantine $folder | Out-Null
        Set-Content $a 'newer'
        $name = 'a' * 32
        Set-Content (Join-Path $folder "files\$name") 'evil'
        $outside = Join-Path $base 'Temp\..\outside.txt'
        Add-Content (Join-Path $folder 'manifest.jsonl') (@{ f = $name; p = $outside } | ConvertTo-Json -Compress)
        $outcome = Restore-WpcQuarantine -Id $id -DataDirectory $data -AllowedRoot (Join-Path $base 'Temp')
        $outcome.Restored | Should -Be 0
        $outcome.Kept | Should -Be 2
        Get-Content $a | Should -Be 'newer'
        Join-Path $base 'outside.txt' | Should -Not -Exist
    }
    It 'purges only after seven days' {
        $data = Join-Path $TestDrive 'purge'
        $folder = Join-Path $data 'Quarantine\20260101_000000_000\files'
        New-Item (Join-Path $folder 'x') -ItemType File -Force | Out-Null
        Clear-WpcExpiredQuarantine -DataDirectory $data -Now ([datetime]'2026-01-05')
        $folder | Should -Exist
        Clear-WpcExpiredQuarantine -DataDirectory $data -Now ([datetime]'2026-01-10')
        $folder | Should -Not -Exist
    }
    It 'rejects a forged run identifier' {
        { Remove-WpcQuarantine -Id '..\..' -DataDirectory $TestDrive } | Should -Throw
    }
    It 'refuses to restore with administrator rights' {
        Mock Test-WpcAdmin -ModuleName WinProCare { $true }
        { Restore-WpcQuarantine -Id '20260101_000000_000' -DataDirectory $TestDrive } | Should -Throw
    }
}

Describe 'Applications' {
    It 'splits <line>' -ForEach @(
        @{ line = 'MsiExec.exe /I{12345678-1234-1234-1234-123456789012}'; file = 'msiexec.exe'; args2 = '/X{12345678-1234-1234-1234-123456789012}' }
        @{ line = '"C:\Program Files\App\unins000.exe" /x'; file = 'unins000.exe'; args2 = '/x' }
        @{ line = 'C:\Program Files\App\remove.exe'; file = 'remove.exe'; args2 = '' }
    ) {
        $command = Split-WpcCommandLine $line
        Split-Path $command.File -Leaf | Should -Be $file
        $command.Arguments | Should -Be $args2
    }
    It 'gives up on an unclear command' {
        Split-WpcCommandLine 'rundll32 something' | Should -BeNullOrEmpty
    }
    It 'lists installed programs' {
        @(Get-WpcInstalledProgram).Count | Should -BeGreaterThan 0
    }
    It 'disables and enables a startup entry without removing it' {
        Mock Test-WpcAdmin -ModuleName WinProCare { $false }
        $base = 'HKCU:\Software\WinProCareTest'
        try {
            New-Item "$base\Run" -Force | Out-Null
            New-ItemProperty "$base\Run" -Name 'Sample' -Value 'C:\sample.exe' | Out-Null
            $source = @(@{ Kind = 'Registry'; Path = "$base\Run"; Approved = "$base\Approved"; Machine = $false })
            $entry = @(Get-WpcStartupEntry -Source $source)[0]
            $entry.Enabled | Should -BeTrue
            Set-WpcStartupEntry -Entry $entry -Enabled $false -DataDirectory (Join-Path $TestDrive 's')
            $entry = @(Get-WpcStartupEntry -Source $source)[0]
            $entry.Enabled | Should -BeFalse
            $entry.Command | Should -Be 'C:\sample.exe'
            Start-Sleep -Milliseconds 5
            Set-WpcStartupEntry -Entry $entry -Enabled $true -DataDirectory (Join-Path $TestDrive 's')
            @(Get-WpcStartupEntry -Source $source)[0].Enabled | Should -BeTrue
        }
        finally { Remove-Item $base -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

Describe 'Duplicates and Recycle Bin' {
    BeforeAll {
        Set-WpcLanguage -Language en
        $script:userRoot = Join-Path $TestDrive 'user'
        New-Item (Join-Path $userRoot 'Documents\sub') -ItemType Directory -Force | Out-Null
        New-Item (Join-Path $userRoot 'AppData\x') -ItemType Directory -Force | Out-Null
        $data = New-Object byte[] (2MB); $data[5] = 7
        [IO.File]::WriteAllBytes((Join-Path $userRoot 'Documents\a.bin'), $data)
        [IO.File]::WriteAllBytes((Join-Path $userRoot 'Documents\sub\b.bin'), $data)
        $data[2MB - 1] = 1 # same size and same beginning, different end
        [IO.File]::WriteAllBytes((Join-Path $userRoot 'Documents\c.bin'), $data)
    }
    It 'groups identical contents only' {
        $found = Find-WpcDuplicate -Root (Join-Path $userRoot 'Documents')
        $found.Groups.Count | Should -Be 1
        $found.Groups[0].Paths.Count | Should -Be 2
        $found.Groups[0].Wasted | Should -Be 2MB
    }
    It 'protects the main folders, AppData and anything outside the profile' {
        Test-WpcRecyclable -Path (Join-Path $userRoot 'Documents') -ProfileRoot $userRoot | Should -BeFalse
        Test-WpcRecyclable -Path (Join-Path $userRoot 'AppData\x') -ProfileRoot $userRoot | Should -BeFalse
        Test-WpcRecyclable -Path (Join-Path $userRoot 'Documents\..\..\other') -ProfileRoot $userRoot | Should -BeFalse
        Test-WpcRecyclable -Path 'C:\Windows\System32' -ProfileRoot $userRoot | Should -BeFalse
        Test-WpcRecyclable -Path (Join-Path $userRoot 'Documents\a.bin') -ProfileRoot $userRoot | Should -BeTrue
    }
    It 'keeps the last copy and really uses the Recycle Bin' {
        $a = Join-Path $userRoot 'Documents\a.bin'
        $b = Join-Path $userRoot 'Documents\sub\b.bin'
        $before = @((New-Object -ComObject Shell.Application).Namespace(10).Items()).Count
        Remove-WpcDuplicateCopy -Path $b -Group $a, $b -ProfileRoot $userRoot -DataDirectory (Join-Path $TestDrive 'd')
        $b | Should -Not -Exist
        @((New-Object -ComObject Shell.Application).Namespace(10).Items()).Count | Should -BeGreaterThan $before
        { Remove-WpcDuplicateCopy -Path $a -Group $a, $b -ProfileRoot $userRoot -DataDirectory (Join-Path $TestDrive 'd') } | Should -Throw
        $a | Should -Exist
    }
    It 'updates the explorer totals after a removal' {
        $scan = Invoke-WpcDiskScan -Root $userRoot
        $total = $scan.Root.Bytes
        $item = [WinProCare.DiskScanner]::GetItems($scan.Root) | Where-Object Name -eq 'Documents'
        [WinProCare.DiskScanner]::Forget($scan.Root, $item)
        $scan.Root.Bytes | Should -Be ($total - $item.Bytes)
    }
}
