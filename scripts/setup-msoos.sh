#!/bin/bash
# setup-msoos.sh — вспомогательная шпаргалка для настройки фермы
# Microsoft Office Online Server 2019 под внешние WOPI-хосты.
# Основная настройка выполняется PowerShell-модулем OfficeWebApps:
# см. scripts/setup-msoos.ps1 (запускать НА СЕРВЕРЕ OOS).
set -euo pipefail

cat <<'TEXT'
== Настройка Microsoft Office Online Server 2019 (ферма WAC) ==

Выполните в PowerShell на сервере OOS от администратора
(или используйте готовый scripts/setup-msoos.ps1):

  # 1. Разрешить открытие файлов с внешних URL и редактирование
  Set-OfficeWebAppsFarm -OpenFromUrlEnabled:$true `
                        -EditingEnabled:$true `
                        -AllowOutboundJavaScript:$true `
                        -AllowAnonymous:$true

  # 2. Binding Redirecting — чтобы браузер клиента мог использовать
  #    WOPI-хост по адресу https://localhost:<port> / локальному IP.
  #    Требует настроенных InternalURL/ExternalURL одного домена:
  New-OfficeWebAppsHost -Domain "corp.example.com"
  Set-OfficeWebAppsFarm -InternalURL "https://oos.corp.example.com" `
                        -ExternalURL "https://oos.corp.example.com" `
                        -CertificateName "<thumbprint>"

  # 3. Proof keys (подпись запросов WAC -> WOPI host). Секрет текущего
  #    ключа передаётся клиенту:
  Get-OfficeWebAppsProofKey -Current

  # 4. Перезапуск сервиса
  Restart-Service WACSM -Force

== Клиентская машина (Debian 12/13) ==

  sudo apt install ./wopi-client_1.0.0-1_all.deb
  wopi-client link https://oos.corp.example.com --secret <ProofKeySecret> \
      --public-host <имя-или-IP-клиента-из-DNS-домена-OOS> [--bind-all]
  wopi-client check        # проверка /hosting/discovery
  wopi-client ~/Documents/report.docx

Сетевые требования: ферма OOS должна резолвить и иметь доступ по TCP к
адресу public_host:port клиента (домен из New-OfficeWebAppsHost или
ssh -R туннель на сам OOS-сервер). TLS-сертификат клиента (self-signed
для localhost) принимается только при Binding Redirect через браузер;
для прямых callbacks WAC добавьте CA клиента в доверие на ферме либо
используйте сертификат от внутренней PKI (config: ca_bundle + cert).
TEXT
