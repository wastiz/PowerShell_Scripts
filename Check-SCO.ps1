Get-CimInstance Win32_OperatingSystem | Select-Object Caption, Version   # какая ОС
Get-CimInstance Win32_ComputerSystem  | Select-Object Manufacturer, Model, Domain
Get-Service | Where-Object Status -eq Running | Sort-Object DisplayName   # какие службы есть у кассового ПО
Get-CimInstance Win32_PnPEntity | Where-Object ConfigManagerErrorCode -ne 0   # устройства с ошибками
Get-CimInstance -Namespace root -ClassName __NAMESPACE | Select-Object Name  # есть ли у вендора свои WMI-пространства