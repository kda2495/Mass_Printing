# Версия скрипта:
$ScriptVersion = "2.1.0"

# Задержка между печатью файлов в миллисекундах:
$PrintDelayMs = 3600

# Функция настройки консоли:
function Initialize-Console {
	# Установка шрифта консоли вне Windows Terminal:
	if (-not $env:WT_SESSION) {
		# Компиляция типа при первом запуске в текущей сессии:
		if (-not ('ConsoleFont' -as [type])) {
			Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public class ConsoleFont {
	[StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
	public struct CONSOLE_FONT_INFO_EX {
		public uint cbSize;
		public uint nFont;
		public short dwFontSizeX;
		public short dwFontSizeY;
		public int FontFamily;
		public int FontWeight;
		[MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)]
		public string FaceName;
	}
	[DllImport("kernel32.dll", SetLastError = true)]
	public static extern bool SetCurrentConsoleFontEx(IntPtr hConsoleOutput, bool bMaximumWindow, ref CONSOLE_FONT_INFO_EX lpConsoleCurrentFontEx);
	[DllImport("kernel32.dll", SetLastError = true)]
	public static extern IntPtr GetStdHandle(int nStdHandle);
	public static void SetFont(string fontName, short fontSize = 12) {
		IntPtr hConsole = GetStdHandle(-11);
		CONSOLE_FONT_INFO_EX fontInfo = new CONSOLE_FONT_INFO_EX();
		fontInfo.cbSize = (uint)Marshal.SizeOf(fontInfo);
		fontInfo.FaceName = fontName;
		fontInfo.dwFontSizeY = fontSize;
		SetCurrentConsoleFontEx(hConsole, false, ref fontInfo);
	}
}
"@
		}
		
		[ConsoleFont]::SetFont("Consolas", 16)
	}
	
	# Настройка размера буфера экрана:
	try {
		$RawUI = $Host.UI.RawUI
		$WindowSize = $RawUI.WindowSize
		$BufferSize = $RawUI.BufferSize
		
		# Настройки ширины и высоты буфера экрана:
		$BufferWidth = [Math]::Max([Math]::Max($BufferSize.Width, 90), $WindowSize.Width)
		$BufferHeight = [Math]::Max([Math]::Max($BufferSize.Height, 9001), $WindowSize.Height)
		
		if ($BufferSize.Width -ne $BufferWidth -or $BufferSize.Height -ne $BufferHeight) {
			$RawUI.BufferSize = New-Object System.Management.Automation.Host.Size($BufferWidth, $BufferHeight)
		}
		
		# Расширение окна до 90 символов:
		$WindowWidth = [Math]::Min([Math]::Max($WindowSize.Width, 90), $RawUI.MaxPhysicalWindowSize.Width)
		if ($WindowWidth -gt $WindowSize.Width) {
			$RawUI.WindowSize = New-Object System.Management.Automation.Host.Size($WindowWidth, $WindowSize.Height)
		}
	} catch { }
}

# Включение UTF-8 по умолчанию:
[Console]::InputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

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
	try {
		if ($Dialog.ShowDialog($OwnerForm) -eq 'OK') {
			return [System.IO.FileInfo[]]$Dialog.FileNames
		}
	} finally {
		$Dialog.Dispose()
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
Write-Separator

# Создание окна-владельца диалогов:
Add-Type -AssemblyName System.Windows.Forms
$OwnerForm = New-Object System.Windows.Forms.Form -Property @{ TopMost = $true }

# Выбор файлов для печати:
Write-Host "Выберите файлы для печати:"

# Формирование списка файлов с естественной сортировкой:
$FilesToPrint = @(Select-PrintFile | Sort-Object { [regex]::Replace($_.Name, '\d+', { $args[0].Value.PadLeft(10, '0') }) })
$FilesTotal = $FilesToPrint.Count

# Проверка выбора файлов:
if ($FilesTotal -eq 0) {
	Write-Separator
	Write-Host "Ошибка: Файлы не выбраны" -ForegroundColor DarkRed
	Write-Separator
	Write-Host "Нажмите любую клавишу для выхода..."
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
	$Answer = [System.Windows.Forms.MessageBox]::Show($OwnerForm, "Переместить распечатанные файлы в папку Распечатано?", "Перемещение файлов", 'YesNo', 'Question')
	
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

# Освобождение окна диалогов:
$OwnerForm.Dispose()

Write-Host "Печать завершена.`nНажмите любую клавишу для выхода..."
Write-Separator
