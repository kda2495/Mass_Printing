# Версия скрипта:
$ScriptVersion = "2.1.0"

# Задержка между печатью файлов в миллисекундах:
$PrintDelayMs = 3600

# Функция настройки консоли:
function Initialize-Console {
	try {
		$RawUI = $Host.UI.RawUI
		
		# Настройка размера буфера экрана:
		$BufferSize = $RawUI.BufferSize
		$BufferSize.Width = [Math]::Max($BufferSize.Width, 90)
		$BufferSize.Height = [Math]::Max($BufferSize.Height, 9001)
		$RawUI.BufferSize = $BufferSize
		
		# Расширение окна до 90 символов:
		$WindowSize = $RawUI.WindowSize
		$WindowWidth = [Math]::Min(90, $RawUI.MaxPhysicalWindowSize.Width)
		if ($WindowWidth -gt $WindowSize.Width) {
			$WindowSize.Width = $WindowWidth
			$RawUI.WindowSize = $WindowSize
		}
	} catch { }
}

# Функция разделителя:
function Write-Separator {
	Write-Host ('=' * 53) -ForegroundColor Green
}

# Функция запроса положительного числа:
function Read-PositiveInt {
	param ([string]$Prompt)
	$Number = 0
	while ($true) {
		$InputText = Read-Host $Prompt
		Write-Separator
		if ([int]::TryParse($InputText, [System.Globalization.NumberStyles]::None, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$Number) -and $Number -gt 0) {
			return $Number
		}
		Write-Host "Ошибка: Неверный ввод." -ForegroundColor DarkRed
		Write-Separator
	}
}

# Функция выбора файлов для печати:
function Select-PrintFile {
	$Mask = '*.pdf;*.doc;*.docx;*.xls;*.xlsx;*.ppt;*.pptx;*.txt'
	$Dialog = New-Object System.Windows.Forms.OpenFileDialog -Property @{
		Multiselect = $true
		Filter      = "Документы ($($Mask.Replace(';', ',')))|$Mask"
	}
	$OwnerForm = New-Object System.Windows.Forms.Form -Property @{ TopMost = $true }
	try {
		if ($Dialog.ShowDialog($OwnerForm) -eq 'OK') {
			return [System.IO.FileInfo[]]$Dialog.FileNames
		}
	} finally {
		$Dialog.Dispose()
		$OwnerForm.Dispose()
	}
}

# Функция отправки файла на печать:
function Send-PrintJob {
	param ([string]$Path)
	
	$StartInfo = [System.Diagnostics.ProcessStartInfo]@{
		FileName        = $Path
		Verb            = 'Print'
		UseShellExecute = $true
		WindowStyle     = 'Minimized'
	}
	[void][System.Diagnostics.Process]::Start($StartInfo)
}

# Настройка консоли на Windows:
Initialize-Console

# Баннер с версией скрипта:
Write-Separator
Write-Host "Mass_Printing $ScriptVersion"

# Вывод сообщения с информацией о системе и используемой версии PowerShell:
Write-Separator
Write-Host "$([System.Environment]::OSVersion)"
Write-Host "PowerShell $($PSVersionTable.PSVersion)"

# Подключение Windows Forms:
Add-Type -AssemblyName System.Windows.Forms

# Выбор файлов для печати:
Write-Separator
Write-Host "Выберите файлы для печати:"

# Формирование списка файлов с естественной сортировкой:
$FilesToPrint = @(Select-PrintFile | Sort-Object { [regex]::Replace($_.Name, '\d+', { $args[0].Value.PadLeft(10, '0') }) })
$FilesTotal = $FilesToPrint.Count

# Проверка выбора файлов:
if ($FilesTotal -eq 0) {
	Write-Separator
	Write-Host "Ошибка: Файлы не выбраны." -ForegroundColor DarkRed
	Write-Separator
	exit
}

Write-Separator
Write-Host "Выбрано файлов: $FilesTotal"
Write-Separator

# Запрос количества копий:
$Copies = Read-PositiveInt -Prompt "Введите количество копий"

# Печать файлов:
$FailedPaths = [System.Collections.Generic.HashSet[string]]::new()

for ($Copy = 1; $Copy -le $Copies; $Copy++) {
	Write-Host "Печать файлов:"
	for ($i = 0; $i -lt $FilesTotal; $i++) {
		$File = $FilesToPrint[$i]
		Write-Host "Копия ${Copy}: $($i + 1)/$FilesTotal. Печать файла: $($File.Name)"
		
		try {
			Send-PrintJob -Path $File.FullName
			Start-Sleep -Milliseconds $PrintDelayMs
		} catch {
			Write-Separator
			Write-Host "Ошибка: Не удалось отправить на печать: $($File.Name): `n$($_.Exception.GetBaseException().Message)" -ForegroundColor DarkRed
			[void]$FailedPaths.Add($File.FullName)
		}
	}
	Write-Separator
}

# Разделение файлов на ошибочные и распечатанные:
$FailedFiles, $PrintedFiles = $FilesToPrint.Where({ $FailedPaths.Contains($_.FullName) }, 'Split')

# Список файлов с ошибками печати:
if ($FailedFiles.Count -gt 0) {
	Write-Host "Не удалось напечатать следующие файлы:" -ForegroundColor DarkRed
	$FailedFiles.ForEach({ Write-Host $_.Name -ForegroundColor DarkRed })
	Write-Separator
}

if ($PrintedFiles.Count -gt 0) {
	# Запрос на перемещение файлов:
	$OwnerForm = New-Object System.Windows.Forms.Form -Property @{ TopMost = $true }
	try {
		$Answer = [System.Windows.Forms.MessageBox]::Show($OwnerForm, "Переместить распечатанные файлы в папку Распечатано?", "Перемещение файлов", 'YesNo', 'Question')
	} finally {
		$OwnerForm.Dispose()
	}
	
	# Перемещение файлов:
	if ($Answer -eq 'Yes') {
		$PrintedFolder = Join-Path -Path $FilesToPrint[0].DirectoryName -ChildPath "Распечатано_$(Get-Date -Format 'dd.MM.yyyy')"
		
		Write-Host "Перемещение файлов:"
		
		for ($i = 0; $i -lt $PrintedFiles.Count; $i++) {
			$File = $PrintedFiles[$i]
			if (-not (Test-Path -LiteralPath $File.FullName)) { continue }
			
			# Подбор свободного имени в папке назначения:
			$Target = Join-Path -Path $PrintedFolder -ChildPath $File.Name
			for ($Index = 2; Test-Path -LiteralPath $Target; $Index++) {
				$Target = Join-Path -Path $PrintedFolder -ChildPath "$($File.BaseName) ($Index)$($File.Extension)"
			}
			
			try {
				# Создание папки назначения и перенос файла:
				[void][System.IO.Directory]::CreateDirectory($PrintedFolder)
				[System.IO.File]::Move($File.FullName, $Target)
				Write-Host "$($i + 1)/$($PrintedFiles.Count). Файл $([System.IO.Path]::GetFileName($Target)) перемещен в $PrintedFolder"
			} catch {
				Write-Host "$($i + 1)/$($PrintedFiles.Count). Ошибка: Файл $($File.Name) не перемещен: $($_.Exception.GetBaseException().Message)" -ForegroundColor DarkRed
			}
		}
		Write-Separator
	}
}

Write-Host "Печать завершена."
Write-Separator
