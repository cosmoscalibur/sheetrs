@echo off
rem Runs once, at the end of the unattended installation of Windows (dockur copies this folder to C:\OEM).
rem It makes the machine reachable over SSH with the public key that scripts/ci-vm.sh generated for it.
powershell -NoProfile -ExecutionPolicy Bypass -Command "if (-not (Get-Service sshd -ErrorAction SilentlyContinue)) { Add-WindowsCapability -Online -Name OpenSSH.Server~~~~0.0.1.0 }"
sc config sshd start= auto
net start sshd
copy /y C:\OEM\authorized_keys C:\ProgramData\ssh\administrators_authorized_keys
icacls C:\ProgramData\ssh\administrators_authorized_keys /inheritance:r /grant "Administrators:F" /grant "SYSTEM:F"
reg add HKLM\SOFTWARE\OpenSSH /v DefaultShell /t REG_SZ /d "C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe" /f
netsh advfirewall firewall add rule name="sheetrs-ssh" dir=in action=allow protocol=TCP localport=22
net stop sshd
net start sshd
echo done > C:\OEM\ssh-ready
