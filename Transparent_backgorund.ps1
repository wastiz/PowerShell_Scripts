$path = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"

Set-ItemProperty -Path $path -Name EnableTransparency -Value 1

Stop-Process -Name explorer -Force