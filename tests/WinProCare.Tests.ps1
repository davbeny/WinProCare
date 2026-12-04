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
