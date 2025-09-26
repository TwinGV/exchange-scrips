# Find-OldMailboxes.ps1

A PowerShell script for identifying and reporting old or disabled mailboxes in Microsoft Exchange 2010, with options to filter by inactivity period, display results in a GUI, and export data to files.

## Overview

The `Find-OldMailboxes.ps1` script connects to an Exchange 2010 server and Active Directory to find mailboxes that are:
- Hidden from the Global Address List (`HiddenFromAddressListsEnabled = $true`).
- Associated with disabled Active Directory accounts.
- Optionally filtered by inactivity period (based on `lastLogon`, `lastLogonTimestamp`, or `AccountExpirationDate`/`whenChanged`).

Results can be displayed in the console, shown in a GUI table (`Out-GridView`), and exported to:
- `listEmails.txt` (email addresses of selected or all mailboxes from the GUI).
- `OldMailboxesReport.csv` (full report with all mailbox details).

## Features

- **Flexible Filtering**: Filter mailboxes by inactivity period using `lastLogon`, `lastLogonTimestamp`, or `AccountExpirationDate`/`whenChanged`.
- **GUI Support**: Display results in `Out-GridView` with the ability to select mailboxes and export their email addresses to `listEmails.txt` upon clicking "OK".
- **CSV Export**: Automatically export full mailbox details to `OldMailboxesReport.csv`.
- **Customizable Server**: Configure the Exchange server via a global variable (`$Global:ExchangeServer`).
- **Credential Support**: Option to prompt for credentials for Exchange connectivity.
- **Conditional `lastLogon` Usage**: Only queries `lastLogon` (which requires polling all domain controllers) if explicitly enabled, improving performance.

## Requirements

- **PowerShell**: Version 7.4 or later.
- **Modules**:
  - `ActiveDirectory` module (part of RSAT tools).
  - `Microsoft.PowerShell.GraphicalTools` for GUI support (`Out-GridView`).
- **Environment**:
  - Access to an Exchange 2010 server with PowerShell remoting enabled (`http://<server>/PowerShell`).
  - Active Directory permissions to query user accounts.
  - Kerberos authentication configured for Exchange.
- **Operating System**: Windows (with .NET Framework for GUI functionality).

## Installation

1. **Download the Script**:
   - Clone or download the repository to your local machine:
     ```bash
     git clone https://github.com/<your-username>/<your-repo>.git
     ```
   - Or copy `Find-OldMailboxes.ps1` to a directory (e.g., `C:\Scripts\Exchange`).

2. **Install Required Modules**:
   - Ensure the `ActiveDirectory` module is installed (part of RSAT):
     ```powershell
     Install-WindowsFeature RSAT-AD-PowerShell
     ```
   - Install the `Microsoft.PowerShell.GraphicalTools` module for GUI support:
     ```powershell
     Install-Module -Name Microsoft.PowerShell.GraphicalTools
     ```

3. **Configure Exchange Server**:
   - Open `Find-OldMailboxes.ps1` and set the `$Global:ExchangeServer` variable to your Exchange server’s hostname:
     ```powershell
     $Global:ExchangeServer = "YOUR-EXCHANGE-SERVER"
     ```

## Usage

Run the script from PowerShell 7.4 in a directory where you have write permissions (e.g., `C:\Scripts\Exchange`).

### Parameters

| Parameter                 | Type    | Description                                                                 |
|---------------------------|---------|-----------------------------------------------------------------------------|
| `-DisabledDays <int>`     | Integer | Number of days to consider a mailbox "old" (default: 90). Use `0` to include all disabled mailboxes. |
| `-PromptCredentials`      | Switch  | Prompt for credentials to connect to Exchange.                               |
| `-UseLastLogonTimestamp`  | Switch  | Use `lastLogonTimestamp` to determine inactivity (less accurate but faster). |
| `-UseLastLogon`           | Switch  | Use `lastLogon` (queries all domain controllers, more accurate but slower).  |
| `-GUI`                    | Switch  | Display results in `Out-GridView`. Clicking "OK" exports selected email addresses to `listEmails.txt`. |
| `-ExportCSV`              | Switch  | Export full mailbox details to `OldMailboxesReport.csv`.                    |

### Examples

1. **Find mailboxes inactive for 30 days using `lastLogonTimestamp`, show in GUI, and export to CSV**:
   ```powershell
   .\Find-OldMailboxes.ps1 -DisabledDays:30 -UseLastLogonTimestamp -GUI -ExportCSV
   ```
   - Displays results in console and `Out-GridView`.
   - Saves email addresses to `listEmails.txt` if "OK" is clicked in GUI.
   - Saves full report to `OldMailboxesReport.csv`.

2. **Find all disabled mailboxes with credentials**:
   ```powershell
   .\Find-OldMailboxes.ps1 -DisabledDays:0 -PromptCredentials
   ```
   - Prompts for credentials and lists all disabled mailboxes hidden from GAL.

3. **Use `lastLogon` for accurate inactivity check**:
   ```powershell
   .\Find-OldMailboxes.ps1 -DisabledDays:30 -UseLastLogon -GUI
   ```
   - Uses `lastLogon` (polls all domain controllers) and shows results in GUI.

### Output Files

- **listEmails.txt**:
  - Created when clicking "OK" in `Out-GridView` (with `-GUI`).
  - Contains `PrimarySmtpAddress` of selected mailboxes (or all if none selected), one per line.
  - Example:
    ```
    user1@volgatransstroy.ru
    user2@volgatransstroy.ru
    ```

- **OldMailboxesReport.csv**:
  - Created when `-ExportCSV` is specified.
  - Contains all mailbox details: `Name`, `PrimarySmtpAddress`, `Identity`, `ADDisabled`, `DisableDate`, `LastLogonTimestamp`, `LastLogon` (if `-UseLastLogon`), `WhenChanged`, `AccountExpirationDate`, `HiddenFromGAL`.
  - Example:
    ```
    "Name","PrimarySmtpAddress","Identity","ADDisabled","DisableDate","LastLogonTimestamp","WhenChanged","AccountExpirationDate","HiddenFromGAL"
    "User1","user1@volgatransstroy.ru","User1","True","2024-01-15","2024-01-10","2024-01-15",,"True"
    "User2","user2@volgatransstroy.ru","User2","True","2023-12-20",,"2023-12-20","2023-12-20","True"
    ```

## Troubleshooting

- **Error: `InvalidArgument` for parameters**:
  - Ensure parameters are specified correctly, using `:` for values (e.g., `-DisabledDays:30`).
  - Example:
    ```powershell
    .\Find-OldMailboxes.ps1 -DisabledDays:30 -UseLastLogonTimestamp -GUI -ExportCSV
    ```

- **Error: Cannot connect to Exchange server**:
  - Verify that `$Global:ExchangeServer` is set to the correct hostname.
  - Ensure the Exchange server’s PowerShell endpoint (`http://<server>/PowerShell`) is accessible.
  - Check that Kerberos authentication is enabled in IIS on the Exchange server.

- **GUI (`Out-GridView`) not displaying**:
  - Ensure the `Microsoft.PowerShell.GraphicalTools` module is installed:
    ```powershell
    Install-Module -Name Microsoft.PowerShell.GraphicalTools
    ```
  - Try running in Windows PowerShell 5.1 if PowerShell 7.4 fails:
    ```powershell
    powershell.exe -File .\Find-OldMailboxes.ps1 -DisabledDays:30 -GUI
    ```

- **Slow performance with `-UseLastLogon`**:
  - The script queries all domain controllers for `lastLogon`. To speed up, specify a single DC:
    ```powershell
    # In Get-LastLogon function, replace:
    $dcs = Get-ADDomainController -Filter *
    # With:
    $dcs = Get-ADDomainController -Identity "specific-dc.volgatransstroy.ru"
    ```

- **File write errors**:
  - Ensure write permissions in the script’s directory.
  - Change output paths if needed (edit `Out-File` and `Export-Csv` paths, e.g., `C:\Reports\listEmails.txt`).

## Contributing

Feel free to submit issues or pull requests to improve the script. Suggestions for new features (e.g., mailbox deletion, custom output paths) are welcome!

## License

This project is licensed under the MIT License.

## Описание на русском

### Обзор

Скрипт `Find-OldMailboxes.ps1` для PowerShell ищет старые или отключённые почтовые ящики в Microsoft Exchange 2010. Он подключается к Exchange и Active Directory, чтобы найти ящики:
- Скрытые из глобального адресного списка (`HiddenFromAddressListsEnabled = $true`).
- С отключёнными учётными записями в Active Directory.
- Неактивные более заданного периода (по `lastLogon`, `lastLogonTimestamp` или `AccountExpirationDate`/`whenChanged`).

Результаты выводятся в консоль, графический интерфейс (`Out-GridView`) и могут быть экспортированы в файлы:
- `listEmails.txt` — email-адреса выбранных ящиков (или всех) при нажатии "OK" в GUI.
- `OldMailboxesReport.csv` — полный отчёт с данными ящиков.

### Возможности

- Фильтрация ящиков по периоду неактивности.
- Вывод в таблицу (`Out-GridView`) с возможностью выбора строк.
- Экспорт email-адресов в `listEmails.txt` и полного отчёта в `OldMailboxesReport.csv`.
- Настройка имени сервера Exchange через переменную `$Global:ExchangeServer`.
- Запрос учётных данных для подключения.
- Оптимизация: `lastLogon` запрашивается только при явном указании.

### Требования

- PowerShell 7.4 или новее.
- Модули: `ActiveDirectory`, `Microsoft.PowerShell.GraphicalTools` (для GUI).
- Доступ к серверу Exchange 2010 и Active Directory.
- Windows с .NET Framework.

### Установка

1. Скачай скрипт в папку, например, `C:\Scripts\Exchange`.
2. Убедись, что модули установлены:
   ```powershell
   Install-WindowsFeature RSAT-AD-PowerShell
   Install-Module -Name Microsoft.PowerShell.GraphicalTools
   ```
3. Укажи свой сервер Exchange в скрипте:
   ```powershell
   $Global:ExchangeServer = "YOUR-EXCHANGE-SERVER"
   ```

### Использование

Запускай скрипт в PowerShell 7.4:
```powershell
.\Find-OldMailboxes.ps1 -DisabledDays:30 -UseLastLogonTimestamp -GUI -ExportCSV
```
- `-DisabledDays <число>`: Период неактивности в днях (0 — все отключённые ящики).
- `-PromptCredentials`: Запросить логин/пароль.
- `-UseLastLogonTimestamp`: Использовать `lastLogonTimestamp` для фильтра.
- `-UseLastLogon`: Использовать `lastLogon` (точнее, но медленнее).
- `-GUI`: Показать таблицу в GUI.
- `-ExportCSV`: Сохранить отчёт в `OldMailboxesReport.csv`.

### Пример вывода

- **listEmails.txt**:
  ```
  user1@volgatransstroy.ru
  user2@volgatransstroy.ru
  ```
- **OldMailboxesReport.csv**:
  ```
  "Name","PrimarySmtpAddress","Identity","ADDisabled","DisableDate","LastLogonTimestamp","WhenChanged","AccountExpirationDate","HiddenFromGAL"
  "User1","user1@volgatransstroy.ru","User1","True","2024-01-15","2024-01-10","2024-01-15",,"True"
  ```