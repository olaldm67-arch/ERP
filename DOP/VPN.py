import subprocess

ssh_path = r"C:\Windows\Sysnative\OpenSSH\ssh.exe"
command = f'"{ssh_path}" -N -M -D 8080 socks5@95.214.8.26 -p22'

subprocess.Popen(f'start "SSH Tunnel" cmd /k "{command}"', shell=True)