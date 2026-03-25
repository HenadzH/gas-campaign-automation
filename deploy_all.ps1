# --- МАСТЕР-ДЕПЛОЙ (СХЕМА: ОДНА ПАПКА -> 4 АККАУНТА) ---
# Перед запуском убедитесь, что все скрипты расшарены для rebusvet.lab@gmail.com

# 1. СПИСОК ВАШИХ SCRIPT ID
$masterID = "1BnAdyIup-7V7jqUXDu2TmwCKcVhGPThvw0o-9lna4AFh_k2z3kN1mlUD"
$scriptIDs = @(
    "1BnAdyIup-7V7jqUXDu2TmwCKcVhGPThvw0o-9lna4AFh_k2z3kN1mlUD", # rebusvet.lab
    "1xbStxorssLWtieIZHZ-GCNKiKkBdSM6F31n40Oubht5AcQIsTS7kd5kO", # rebusvet.by
    "1-YH5WdeWhRBXtbKt7hHodBtZPFZNPkP1u6oKRLB_YNaHGK-suat6xX35", # vetrebus
    "1I2O56Lj6eu8XzRIG2vQHZRemosMhW22vK7sRFyetWhN1rZgiy1axHqL7"  # mindrayanimal
)

# 2. Файл настроек clasp
$claspFile = ".clasp.json"
$currentDir = Get-Location

Write-Host "`n>>> [START] ЗАПУСК ЦЕНТРАЛЬНОГО ОБНОВЛЕНИЯ ДЛЯ ВСЕХ 4 АККАУНТОВ..." -ForegroundColor Cyan

foreach ($id in $scriptIDs) {
    Write-Host "`n>>> [TARGET] Подключаемся к ID: $id..." -ForegroundColor Yellow
    
    # ПЕРЕЗАПИСЫВАЕМ .clasp.json под лету (умная подмена)
    $json = '{"scriptId":"' + $id + '","rootDir":"' + $currentDir.Path.Replace('\', '/') + '"}'
    Set-Content -Path $claspFile -Value $json -Force
    
    # ТРЮК: Пушим файлы!
    # (Вы должны быть залогинены в clasp под rebusvet.lab@gmail.com)
    clasp push
    
    # Небольшая пауза, чтобы Google успел обработать изменения
    Start-Sleep -Seconds 2
}

# В КОНЦЕ ВОЗВРАЩАЕМ МАСТЕР-АККАУНТ в настройки
$json = '{"scriptId":"' + $masterID + '","rootDir":"' + $currentDir.Path.Replace('\', '/') + '"}'
Set-Content -Path $claspFile -Value $json -Force

Write-Host "`n>>> [FINISH] ГОТОВО! Все аккаунты обновлены одной командой." -ForegroundColor Green
Write-Host "Нажмите любую клавишу для выхода из пульта управления..."
$null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
