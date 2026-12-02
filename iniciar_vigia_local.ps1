# Inicio do vigia no login do Windows (02/12/2026).
#
# LIGAR_SINCRONIZACAO_AO_MUDAR.bat copia ESTE arquivo para o disco local
# (%LOCALAPPDATA%\CGAPE) e a chave Run aponta para a copia local. Motivo: o
# X: e unidade de rede (\\tuba\Coapi) e no login ainda pode nao estar
# conectado -- chamar o script direto em X: falhava calado e o vigia nao
# subia (a planilha PAC deixava de chegar ao .exe).
#
# Espera a pasta do projeto ficar acessivel (ate 30 min), nao abre um
# segundo vigia se ja houver um rodando e entao chama lancar_vigia_oculto.ps1.
param([Parameter(Mandatory = $true)][string]$Pasta)

$Log = Join-Path $env:LOCALAPPDATA "CGAPE\vigia_inicio.log"
function Registrar($msg) {
    try { Add-Content -LiteralPath $Log -Value ("[{0:dd/MM/yyyy HH:mm:ss}] {1}" -f (Get-Date), $msg) -Encoding UTF8 } catch {}
}

$Pasta = $Pasta.TrimEnd('.', '\')
$lancador = Join-Path $Pasta "lancar_vigia_oculto.ps1"
$limite = (Get-Date).AddMinutes(30)
$esperou = $false
while (-not (Test-Path -LiteralPath $lancador)) {
    if ((Get-Date) -gt $limite) {
        Registrar "Pasta do projeto inacessivel apos 30 min ($Pasta). Vigia NAO iniciado."
        exit 1
    }
    $esperou = $true
    Start-Sleep -Seconds 15
}

$rodando = Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue |
    Where-Object { $_.CommandLine -like '*VIGIAR_GITHUB.ps1*' }
if ($rodando) {
    Registrar "Vigia ja estava rodando (PID $($rodando[0].ProcessId))."
    exit 0
}

& $lancador
Registrar ("Vigia iniciado" + $(if ($esperou) { " (esperou a unidade de rede)" } else { "" }) + ".")
