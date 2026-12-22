# setup-msoos.ps1 — настройка фермы Microsoft Office Online Server 2019
# для работы с внешними WOPI-хостами (такими как wopi-client на Debian).
#
# Запускать В PowerShell НА СЕРВЕРЕ OOS от имени администратора
# (модуль OfficeWebApps установлен вместе с OOS).

Write-Host "== 1. Проверка состояния фермы =="
Get-OfficeWebAppsMachine | Format-List Name, Role, MachineName

Write-Host "== 2. Разрешение внешних (не-AD) пользователей WOPI =="
# Обязательно: без этого WAC откажет WOPI-хосту с анонимным/локальным UserId.
Set-OfficeWebAppsFarm -AllowOutboundJavaScript:$true `
                      -OpenFromUrlEnabled:$true `
                      -AllowAnonymous:$true `
                      -EditingEnabled:$true

Write-Host "== 3. Binding Redirecting =="
# Позволяет браузеру клиента попасть на WOPI-хост по адресу, недоступному
# серверу напрямую (актуально для https://localhost:<port> у пользователя).
# Требует, чтобы хост отдавал /hosting/discovery в формате MS-OFD и
# поддерживал заголовок X-WOPI-RedirectedRequest (в wopi-client включено).
Set-OfficeWebAppsFarm -AllowBackendSessionSigningCookie:$true
$farm = Get-OfficeWebAppsFarm
if ($farm.InternalURLs -and $farm.ExternalURLs) {
    Write-Host "Binding Redirecting доступен (внутренние+внешние URL настроены)."
} else {
    Write-Warning "Для Binding Redirecting нужны InternalURLs и ExternalURLs:"
    Write-Warning '  New-OfficeWebAppsHost -Domain "corp.example.com"'
    Write-Warning '  Set-OfficeWebAppsFarm -InternalURL "https://oos.corp.example.com" -ExternalURL "https://oos.corp.example.com" -CertificateName "<thumbprint>"'
}

Write-Host "== 4. Proof keys (подпись запросов WAC к хосту) =="
# Ключи используются OOS для подписи обращений к WOPI-хосту; клиент получает
# публичную часть из discovery XML, а секрет задаёт через:
#   wopi-client link https://oos.corp.example.com --secret <ProofKeySecret>
Get-OfficeWebAppsProofKey -Current | Format-List Id, SourceId, Expires
Get-OfficeWebAppsProofKey -Old | Format-List Id, SourceId, Expires

Write-Host "== 5. Применение =="
Restart-Service WACSM -Force
Write-Host "Готово. Проверка с клиента: wopi-client check"
