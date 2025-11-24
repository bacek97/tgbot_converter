chcp 65001

# === НАСТРОЙКИ ===
$BotToken = "8333076215:AAEViRnGiGlCJ7GHhdQOB6EvQroi5bzs2gI"
$Port = 80

# === ПУТИ ===
$DownloadDir = "$PSScriptRoot\downloads"
$ConvertedDir = "$PSScriptRoot\converted"
$ConverterScript = "$PSScriptRoot\convert_to_pdf.ps1"

# Создание директорий
New-Item -ItemType Directory -Force -Path $DownloadDir, $ConvertedDir | Out-Null

# === HTTP LISTENER ===
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://+:$Port/")
$listener.Start()
Write-Host "🚀 Telegram Webhook Listener started on port $Port"

while ($true) {
    $context = $listener.GetContext()
    $request = $context.Request
    $response = $context.Response

    try {
        if ($request.HasEntityBody) {
            $reader = [System.IO.StreamReader]::new($request.InputStream)
            $jsonText = $reader.ReadToEnd()
            $reader.Close()

            if (-not $jsonText) { throw "❌ Пустое тело запроса" }
            $json = $jsonText | ConvertFrom-Json
        } else { throw "❌ Нет тела запроса" }

        $chatId = $json.message.chat.id
        $fileId = $json.message.document.file_id
        $fileName = $json.message.document.file_name

        if (-not $fileId) {
            Invoke-RestMethod -Uri "https://api.telegram.org/bot$BotToken/sendMessage" `
                -Method Post -ContentType "application/json" `
                -Body (@{ chat_id = $chatId; text = "Send .doc .docx .ppt .pptx or .svg" } | ConvertTo-Json)
            $response.StatusCode = 200
            $response.Close()
            continue
        }

        Write-Host "📥 Получен файл: $fileName от $chatId"

        # 1. Получаем путь и скачиваем файл
        $fileInfo = Invoke-RestMethod -Uri "https://api.telegram.org/bot$BotToken/getFile?file_id=$fileId"
        $filePath = $fileInfo.result.file_path
        $downloadedFile = Join-Path $DownloadDir $fileName
        Invoke-WebRequest -Uri "https://api.telegram.org/file/bot$BotToken/$filePath" -OutFile $downloadedFile
        Write-Host "💾 Скачан: $downloadedFile"

        # === ЕСЛИ SVG — делаем замены и отправляем новый файл ===
        if ($fileName.ToLower().EndsWith(".svg")) {
            $newFile = Join-Path $ConvertedDir $fileName
            (Get-Content $downloadedFile -Raw) `
                -replace '>Created by', ' style="opacity: 0">Created by' `
                -replace '>from Noun Project', ' style="opacity: 0">from Noun Project' |
                Set-Content $newFile -Encoding UTF8
            Write-Host "✏️ SVG изменён: $newFile"

            # Отправляем SVG обратно
            Add-Type -AssemblyName "System.Net.Http"
            $sendFileUrl = "https://api.telegram.org/bot$BotToken/sendDocument"
            $httpClient = New-Object System.Net.Http.HttpClient
            $content = New-Object System.Net.Http.MultipartFormDataContent
            $content.Add((New-Object System.Net.Http.StringContent($chatId)), "chat_id")

            $fileStream = [System.IO.File]::OpenRead($newFile)
            $fileContent = New-Object System.Net.Http.StreamContent($fileStream)
            $fileContent.Headers.ContentType = [System.Net.Http.Headers.MediaTypeHeaderValue]::Parse("image/svg+xml")
            $disposition = New-Object System.Net.Http.Headers.ContentDispositionHeaderValue("form-data")
            $disposition.Name = '"document"'
            $disposition.FileName = '"' + $fileName + '"'
            $fileContent.Headers.ContentDisposition = $disposition
            $content.Add($fileContent)

            $tgResponse = $httpClient.PostAsync($sendFileUrl, $content).Result
            if ($tgResponse.IsSuccessStatusCode) {
                Write-Host "📤 SVG отправлен пользователю $chatId"
            } else {
                Write-Host "❌ Ошибка при отправке SVG: $($tgResponse.StatusCode)"
            }

            $response.StatusCode = 200
            $response.Close()
            continue
        }

        # === ИНАЧЕ: DOCX и т.п. → PDF ===
        $convertedFile = Join-Path $ConvertedDir ([IO.Path]::GetFileNameWithoutExtension($fileName) + ".pdf")
        Write-Host "⚙️ Конвертация $fileName → PDF"
        & powershell -ExecutionPolicy Bypass -File $ConverterScript -InputFile $downloadedFile -OutputFile $convertedFile

        if (-not (Test-Path $convertedFile)) { throw "❌ Конвертация не удалась" }

        # Отправка PDF
        Add-Type -AssemblyName "System.Net.Http"
        $sendFileUrl = "https://api.telegram.org/bot$BotToken/sendDocument"
        $httpClient = New-Object System.Net.Http.HttpClient
        $content = New-Object System.Net.Http.MultipartFormDataContent
        $content.Add((New-Object System.Net.Http.StringContent($chatId)), "chat_id")

        $fileStream = [System.IO.File]::OpenRead($convertedFile)
        $fileContent = New-Object System.Net.Http.StreamContent($fileStream)
        $fileContent.Headers.ContentType = [System.Net.Http.Headers.MediaTypeHeaderValue]::Parse("application/pdf")
        $disposition = New-Object System.Net.Http.Headers.ContentDispositionHeaderValue("form-data")
        $disposition.Name = '"document"'
        $disposition.FileName = '"document.pdf"'
        $fileContent.Headers.ContentDisposition = $disposition
        $content.Add($fileContent)

        $tgResponse = $httpClient.PostAsync($sendFileUrl, $content).Result
        if ($tgResponse.IsSuccessStatusCode) {
            Write-Host "📤 PDF отправлен пользователю $chatId"
        } else {
            Write-Host "❌ Ошибка при отправке PDF: $($tgResponse.StatusCode)"
        }

        $response.StatusCode = 200
        $response.Close()

    } catch {
        Write-Host "❌ Ошибка: $_"
        try {
            Invoke-RestMethod -Uri "https://api.telegram.org/bot$BotToken/sendMessage" `
                -Method Post -ContentType "application/json" `
                -Body (@{ chat_id = $chatId; text = "Error converting $fileName" } | ConvertTo-Json)
        } catch {}
        try { $response.StatusCode = 200; $response.Close() } catch {}
    }
}
