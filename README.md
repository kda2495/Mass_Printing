[![GitHub release](https://img.shields.io/github/v/release/kda2495/Mass_Printing.svg?label=Release)](https://github.com/kda2495/Mass_Printing/releases)
[![License](https://img.shields.io/github/license/kda2495/Mass_Printing.svg?label=License&color=blue)](https://github.com/kda2495/Mass_Printing/blob/main/LICENSE)
[![Downloads](https://img.shields.io/github/downloads/kda2495/Mass_Printing/total?label=Downloads&color=blue)](https://github.com/kda2495/Mass_Printing/releases)
[![Downloads](https://img.shields.io/github/downloads/kda2495/Mass_Printing/latest/total?label=Downloads%20(latest)&color=blue)](https://github.com/kda2495/Mass_Printing/releases)   
[![CloudTips](https://img.shields.io/badge/Поблагодарить_разработчика_через-CloudTips-blue?style=flat)](https://pay.cloudtips.ru/p/c70c9e56)

# Mass_Printing
Скрипт для массовой печати документов в Windows.

### <ins>Возможности</ins>
* Массовая печать файлов (по алфавитно-числовому порядку)
* Массовая печать нескольких копий файлов

### <ins>Общие требования для использования:</ins>
* Windows 7-11
* PowerShell версии 5.1 и выше
* Принтер

### <ins>Требования для Windows 7 и 8.1:</ins>
#### 1. Установите .NET Framework 4.8:
* Загрузите файл NDP48-x86-x64-AllOS-ENU.exe по ссылке:
- [Загрузить .NET Framework 4.8](https://go.microsoft.com/fwlink/?linkid=2088631)
* Запустите файл NDP48-x86-x64-AllOS-ENU.exe
* Установите .NET Framework 4.8 следуя инструкциям мастера установки
#### 2. Установите обновление KB3191564/KB3191566 (для добавления поддержки PowerShell 5.1):
* Загрузите обновление KB3191564/KB3191566 по ссылке:
- [Загрузить KB3191566 для Windows 7](https://download.microsoft.com/download/6/f/5/6f5ff66c-6775-42b0-86c4-47d41f2da187/Win7AndW2K8R2-KB3191566-x64.zip)
- [Загрузить KB3191564 для Windows 8.1](https://download.microsoft.com/download/6/f/5/6f5ff66c-6775-42b0-86c4-47d41f2da187/Win8.1AndW2K12R2-KB3191564-x64.msu)
* После загрузки KB3191566 для Windows 7 дополнительно распакуйте архив Win7AndW2K8R2-KB3191566-x64.zip
* Запустите файлы: Win7AndW2K8R2-KB3191566-x64.msu (для Windows 7) или Win8.1AndW2K12R2-KB3191564-x64.msu (для Windows 8.1)
* Установите обновление KB3191564/KB3191566 следуя инструкциям мастера установки
#### 3. Установите обновление KB2999226:
* Загрузите обновление KB2999226 по ссылке:
- [Загрузить KB2999226 для Windows 7](https://download.microsoft.com/download/1/1/5/11565a9a-ea09-4f0a-a57e-520d5d138140/Windows6.1-KB2999226-x64.msu)
- [Загрузить KB2999226 для Windows 8.1](https://download.microsoft.com/download/9/6/f/96fd0525-3ddf-423d-8845-5f92f4a6883e/Windows8.1-KB2999226-x64.msu)
* Запустите файлы: Windows6.1-KB2999226-x64.msu (для Windows 7) или Windows8.1-KB2999226-x64.msu (для Windows 8.1)
* Установите обновление KB2999226 следуя инструкциям мастера установки
#### 5. Перезагрузите ПК/ноутбук
#### 6. Настройте шрифт и размер шрифта в командной строке:
* Нажмите на звголовок окна командной строки правой кнопкой мыши и выберите Умолчания
* Перейдите на вкладку Шрифт
* Выберите шрифт: `Consolas`, размер: `16`

### <ins>Как использовать:</ins>
#### 1. Дважды кликните левой кнопкой мыши по файлу `Start_Mass_Printing.bat`
#### 2. Откройте папку с файлами для печати
#### 3. Выберите файлы для печати (для выбора всех файлов в папке используйте комбинацию Ctrl + A)
#### 4. Выберите количество копий для печати
#### 5. Дождитесь окончания печати

#### Примечание:
* Скрипт сортирует файлы для печати в алфавитном и числовом порядке.  
* Опционально после печати распечатанные файлы перемещаются в папку `Распечатано_Текущая дата`.

### <ins>Поблагодарить разработчика:</ins>
Mass_Printing полностью бесплатен, однако, если вы хотите безвозмездно поддержать проект, то можно это сделать по следующим реквизитам:  
[Поддержать через CloudTips](https://pay.cloudtips.ru/p/c70c9e56)  

<img width="320" height="320" alt="qrCode" src="https://github.com/user-attachments/assets/89186c0c-338a-4356-b2c9-1b876e29a712" />
