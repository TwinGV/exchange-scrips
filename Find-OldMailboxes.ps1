#Requires -Version 7.4
#Requires -Modules ActiveDirectory

param (
    [int]$DisabledDays = 90,  # Порог "давно" в днях (0 — все отключенные, без учета времени)
    [switch]$PromptCredentials,
    [switch]$UseLastLogonTimestamp,  # Использовать lastLogonTimestamp для критерия старости
    [switch]$UseLastLogon,  # Использовать lastLogon для критерия старости
    [switch]$GUI,  # Выводить результат в Out-GridView
    [switch]$ExportCSV  # Автоматически выгружать полный отчет в CSV
)

# Глобальная переменная для имени сервера Exchange
$Global:ExchangeServer = "DC-EX01"

# Отладочный вывод параметров
Write-Host "Переданные параметры:" -ForegroundColor Cyan
Write-Host "DisabledDays: $DisabledDays" -ForegroundColor Cyan
Write-Host "PromptCredentials: $PromptCredentials" -ForegroundColor Cyan
Write-Host "UseLastLogonTimestamp: $UseLastLogonTimestamp" -ForegroundColor Cyan
Write-Host "UseLastLogon: $UseLastLogon" -ForegroundColor Cyan
Write-Host "GUI: $GUI" -ForegroundColor Cyan
Write-Host "ExportCSV: $ExportCSV" -ForegroundColor Cyan

# Функция для подключения к Exchange
function Connect-Exchange {
    param (
        [PSCredential]$Credentials = $null
    )

    try {
        $sessionOptions = New-PSSessionOption -SkipCACheck -SkipCNCheck -SkipRevocationCheck
        Write-Host "Попытка подключения к Exchange ($Global:ExchangeServer)..." -ForegroundColor Cyan
        if ($PromptCredentials -and $Credentials) {
            Write-Host "Используем предоставленные учетные данные." -ForegroundColor Cyan
            $session = New-PSSession -ConfigurationName Microsoft.Exchange -ConnectionUri "http://$Global:ExchangeServer/PowerShell" -Authentication Kerberos -Credential $Credentials -SessionOption $sessionOptions
        } else {
            Write-Host "Используем текущие учетные данные (Kerberos)." -ForegroundColor Cyan
            $session = New-PSSession -ConfigurationName Microsoft.Exchange -ConnectionUri "http://$Global:ExchangeServer/PowerShell" -Authentication Kerberos -SessionOption $sessionOptions
        }
        if ($null -eq $session) {
            Write-Error "Не удалось создать сессию. Проверьте доступ к http://$Global:ExchangeServer/PowerShell."
            exit
        }
        Import-Module (Import-PSSession $session -DisableNameChecking -AllowClobber) -Global
        Write-Host "Подключение к Exchange успешно!" -ForegroundColor Green
    } catch {
        Write-Error "Ошибка подключения: $_"
        exit
    }
}

# Функция для получения последнего значения lastLogon с учётом всех контроллеров домена
function Get-LastLogon {
    param (
        [string]$DistinguishedName
    )
    $dcs = Get-ADDomainController -Filter *
    $lastLogon = $null
    foreach ($dc in $dcs) {
        try {
            $user = Get-ADUser -Identity $DistinguishedName -Server $dc.HostName -Properties lastLogon
            if ($user.lastLogon) {
                $logonDate = [DateTime]::FromFileTime($user.lastLogon)
                if ($null -eq $lastLogon -or $logonDate -gt $lastLogon) {
                    $lastLogon = $logonDate
                }
            }
        } catch {
            Write-Warning "Не удалось получить lastLogon с контроллера $($dc.HostName): $_"
        }
    }
    return $lastLogon
}

# Основная логика
try {
    $creds = $null
    if ($PromptCredentials) {
        $creds = Get-Credential -Message "Введите учетные данные для подключения к Exchange (домен\логин)"
    }
    Connect-Exchange -Credentials $creds
    Write-Host "Получение почтовых ящиков..." -ForegroundColor Cyan
    $mailboxes = Get-Mailbox -ResultSize Unlimited | Where-Object { $_.HiddenFromAddressListsEnabled -eq $true }
    $oldMailboxes = @()
    $cutoffDate = (Get-Date).AddDays(-$DisabledDays)

    foreach ($mbx in $mailboxes) {
        $adUser = Get-ADUser -Identity $mbx.DistinguishedName -Properties Enabled, whenChanged, AccountExpirationDate, lastLogonTimestamp
        if ($adUser.Enabled -eq $false) {
            if ($UseLastLogon) {
                $disableDate = Get-LastLogon -DistinguishedName $mbx.DistinguishedName
                if ($null -eq $disableDate) {
                    $disableDate = $adUser.whenChanged
                }
            } elseif ($UseLastLogonTimestamp) {
                $disableDate = if ($adUser.lastLogonTimestamp) { 
                    [DateTime]::FromFileTime($adUser.lastLogonTimestamp) 
                } else { 
                    $adUser.whenChanged 
                }
            } else {
                $disableDate = if ($adUser.AccountExpirationDate) { 
                    $adUser.AccountExpirationDate 
                } else { 
                    $adUser.whenChanged 
                }
            }
            if ($DisabledDays -eq 0 -or $disableDate -lt $cutoffDate) {
                $mailboxData = [PSCustomObject]@{
                    Name                = $mbx.Name
                    PrimarySmtpAddress  = $mbx.PrimarySmtpAddress
                    Identity            = $mbx.Identity
                    ADDisabled          = $adUser.Enabled -eq $false
                    DisableDate         = $disableDate.ToString("yyyy-MM-dd")
                    LastLogonTimestamp  = if ($adUser.lastLogonTimestamp) { 
                        [DateTime]::FromFileTime($adUser.lastLogonTimestamp).ToString("yyyy-MM-dd") 
                    } else { 
                        $null 
                    }
                    WhenChanged         = $adUser.whenChanged.ToString("yyyy-MM-dd")
                    AccountExpirationDate = if ($adUser.AccountExpirationDate) { 
                        $adUser.AccountExpirationDate.ToString("yyyy-MM-dd") 
                    } else { 
                        $null 
                    }
                    HiddenFromGAL       = $mbx.HiddenFromAddressListsEnabled
                }
                # Добавляем поле LastLogon только если указан параметр -UseLastLogon
                if ($UseLastLogon) {
                    $lastLogon = Get-LastLogon -DistinguishedName $mbx.DistinguishedName
                    $mailboxData | Add-Member -MemberType NoteProperty -Name LastLogon -Value $(if ($lastLogon) { $lastLogon.ToString("yyyy-MM-dd") } else { $null })
                }
                $oldMailboxes += $mailboxData
            }
        }
    }

    if ($oldMailboxes.Count -eq 0) {
        Write-Host "Не найдено старых почтовых ящиков по критериям." -ForegroundColor Yellow
    } else {
        Write-Host "Найдено $($oldMailboxes.Count) старых почтовых ящиков:" -ForegroundColor Green
        # Формируем список полей для Format-Table, исключая LastLogon, если не указан -UseLastLogon
        $tableProperties = @("Name", "PrimarySmtpAddress", "Identity", "ADDisabled", "DisableDate", "LastLogonTimestamp", "WhenChanged", "AccountExpirationDate", "HiddenFromGAL")
        if ($UseLastLogon) {
            $tableProperties += "LastLogon"
        }
        $oldMailboxes | Format-Table $tableProperties -AutoSize
        
        # Экспорт в CSV, если указан параметр -ExportCSV
        if ($ExportCSV) {
            Write-Host "Выгрузка полного отчета в OldMailboxesReport.csv..." -ForegroundColor Cyan
            $oldMailboxes | Export-Csv -Path "OldMailboxesReport.csv" -NoTypeInformation -Encoding UTF8
            Write-Host "Отчет сохранен в OldMailboxesReport.csv" -ForegroundColor Green
        }

        # Вывод в GUI, если указан параметр -GUI
        if ($GUI) {
            Write-Host "Открытие результатов в Out-GridView..." -ForegroundColor Cyan
            $selectedMailboxes = $oldMailboxes | Out-GridView -Title "Старые почтовые ящики (VTS Exchange 2010)" -PassThru
            if ($selectedMailboxes) {
                $emailsToExport = $selectedMailboxes | ForEach-Object { $_.PrimarySmtpAddress }
                if ($emailsToExport.Count -eq 0) {
                    $emailsToExport = $oldMailboxes | ForEach-Object { $_.PrimarySmtpAddress }
                }
                $emailsToExport | Out-File -FilePath "listEmails.txt" -Encoding UTF8
                Write-Host "Email-адреса сохранены в listEmails.txt" -ForegroundColor Green
            } else {
                Write-Host "GUI закрыто без сохранения (нажата кнопка Cancel)." -ForegroundColor Yellow
            }
        }
    }
} catch {
    Write-Error "Ошибка выполнения: $_"
} finally {
    Get-PSSession | Remove-PSSession
    Remove-Module Microsoft.Exchange -ErrorAction SilentlyContinue
    Write-Host "Сессия Exchange закрыта." -ForegroundColor Cyan
}