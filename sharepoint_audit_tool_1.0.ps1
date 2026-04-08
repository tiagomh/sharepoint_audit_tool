
# =========================
# VERSÃO
# =========================
$scriptVersion = "1.5"

Write-Host "========================================" -ForegroundColor Gray
Write-Host " Sharepoint Audit Tool - v$scriptVersion" -ForegroundColor Cyan
Write-Host "========================================`n" -ForegroundColor Gray

# =========================
# VALIDAR POWERSHELL
# =========================
if ($PSVersionTable.PSVersion -lt [Version]"7.4") {
    Write-Host "❌ PowerShell 7.4 ou superior obrigatório" -ForegroundColor Red
    exit
}

# =========================
# VALIDAR PNP
# =========================
if (-not (Get-Module -ListAvailable -Name "PnP.PowerShell")) {
    Write-Host "⚠️ Instalando módulo PnP.PowerShell..." -ForegroundColor Yellow
    Install-Module PnP.PowerShell -Scope CurrentUser -Force
}

Import-Module PnP.PowerShell

# =========================
# VALIDAR IMPORTEXCEL
# =========================
if (-not (Get-Module -ListAvailable -Name "ImportExcel")) {
    Write-Host "⚠️ Módulo ImportExcel não encontrado. Instalando..." -ForegroundColor Yellow
    try {
        Install-Module ImportExcel -Scope CurrentUser -Force -ErrorAction Stop
        Write-Host "✔ Módulo ImportExcel instalado com sucesso!" -ForegroundColor Green
    }
    catch {
        Write-Host "❌ Falha ao instalar o módulo ImportExcel." -ForegroundColor Red
        Write-Host "Erro: $($_.Exception.Message)"
        exit
    }
}

Import-Module ImportExcel -ErrorAction Stop

# =========================
# VARIÁVEIS
# =========================
$basePath = "C:\Temp"
$clientMapFile = "$basePath\pnp_clientids.txt"

if (!(Test-Path $basePath)) { New-Item -ItemType Directory -Path $basePath | Out-Null }
if (!(Test-Path $clientMapFile)) { New-Item -ItemType File -Path $clientMapFile | Out-Null }

# =========================
# STATUS
# =========================
function Show-SessionStatus {
    Write-Host "`n====== STATUS ======" -ForegroundColor DarkCyan
    Write-Host "Versão Script: $scriptVersion"

    if (-not $tenantName) {
        Write-Host "Tenant: NÃO CONFIGURADO" -ForegroundColor Red
        return
    }

    Write-Host "Tenant: $tenantName.onmicrosoft.com"
    Write-Host "Domínio: $tenantName.sharepoint.com"
    Write-Host "ClientId: $clientId"
    Write-Host "Dominios: $dominiosCliente"
    Write-Host "Modulo Excel: OK" -ForegroundColor Green
    try {
        if (Get-PnPConnection) {
            Write-Host "Status: CONECTADO" -ForegroundColor Green
        }
    } catch {
        Write-Host "Status: NÃO CONECTADO" -ForegroundColor Yellow
    }
}

# =========================
# CLIENT IDS
# =========================
function Get-ClientMap {
    $map = @{}
    Get-Content $clientMapFile | ForEach-Object {
        if ($_ -match "=") {
            $p = $_.Split("=")
            $map[$p[0].Trim().ToLower()] = $p[1].Trim()
        }
    }
    return $map
}

function Ensure-App($tenantName) {

    if (-not $tenantName) {
        Write-Host "❌ Tenant não definido!" -ForegroundColor Red
        return
    }

    $map = Get-ClientMap

    if ($map.ContainsKey($tenantName)) {
        Write-Host "✔ ClientId já existe para $tenantName" -ForegroundColor Green
        return $map[$tenantName]
    }

    Write-Host "⚠️ Criando App Registration..." -ForegroundColor Yellow

    $app = Register-PnPEntraIDAppForInteractiveLogin `
        -ApplicationName "PnP.PowerShell-$tenantName" `
        -Tenant "$tenantName.onmicrosoft.com"

    $clientId = $app.'AzureAppId/ClientId'

    Add-Content $clientMapFile "$tenantName=$clientId"

    Write-Host "✔ App criado com sucesso!" -ForegroundColor Green

    return $clientId
}

# =========================
# CONEXÃO PERSISTENTE
# =========================
function Connect-PnPIfNeeded($url, $clientId) {

    if (-not $clientId) {
        Write-Host "❌ ClientId não definido!" -ForegroundColor Red
        return
    }

    try {
        $conn = Get-PnPConnection -ErrorAction Stop
        if ($conn -and $conn.Url -eq $url) {
            Write-Host "🔄 Reutilizando sessão" -ForegroundColor Green
            return
        }
    } catch {}

    Write-Host "🔐 Conectando ao PnP..." -ForegroundColor Yellow
    Connect-PnPOnline -Url $url -ClientId $clientId -Interactive
}

# ====================
# 🔥 LISTAR SITES 
# ====================
function List-TeamSites($tenantName, $clientId) {

    Write-Host "`n=== MODO DE LISTAGEM ===" -ForegroundColor Cyan
    Write-Host "1 - Apenas Storage (RÁPIDO)"
    Write-Host "2 - Storage + Arquivos (COMPLETO)"

    $modo = Read-Host "Escolha"

    $adminUrl = "https://$tenantName-admin.sharepoint.com"
    Connect-PnPIfNeeded $adminUrl $clientId

    $sites = Get-PnPTenantSite | Where-Object {
        $_.Template -like "STS*" -and
        $_.Template -notlike "RedirectSite*" -and
        $_.Url -notlike "*-my.sharepoint.com*"
    }

    $resultado = @()

    foreach ($site in $sites) {

        Write-Host "`nProcessando: $($site.Url)" -ForegroundColor Cyan

        $storageGB = [math]::Round(($site.StorageUsageCurrent / 1024), 2)
        $totalArquivos = "N/A"

        # 🚀 MODO RÁPIDO
        if ($modo -eq "1") {

            $resultado += [PSCustomObject]@{
                Nome           = $site.Title
                URL            = $site.Url
                "Storage (GB)" = $storageGB
            }

            continue
        }

        # 🐢 MODO COMPLETO
        $totalArquivos = 0

        try {
            Connect-PnPIfNeeded $site.Url $clientId

            $lists = Get-PnPList | Where-Object {
                $_.BaseTemplate -eq 101 -and $_.Hidden -eq $false
            }

            foreach ($list in $lists) {
                try {
                    $items = Get-PnPListItem -List $list -PageSize 1000 -Fields "ID"
                    $totalArquivos += $items.Count
                }
                catch {}
            }

        } catch {
            Write-Host "❌ Erro no site: $($site.Url)" -ForegroundColor Red
        }

        $resultado += [PSCustomObject]@{
            Nome           = $site.Title
            URL            = $site.Url
            "Storage (GB)" = $storageGB
            "Arquivos"     = $totalArquivos
        }
    }

    $resultado | Format-Table -AutoSize

    $export = Read-Host "`nExportar para CSV? (S/N)"

    if ($export -eq "S") {
        $file = "$basePath\Sites_$tenantName.csv"
        $resultado | Export-Csv -Path $file -NoTypeInformation -Encoding UTF8
        Write-Host "✔ Exportado para $file" -ForegroundColor Green
    }
}

# ============================
# CRIAR SITE (SEM TEAMS STS#3)
# ============================
function Create-TeamSite($tenantName, $clientId) {

    $adminUrl = "https://$tenantName-admin.sharepoint.com"
    Connect-PnPIfNeeded $adminUrl $clientId

    $title = Read-Host "Nome do site"
    $url = Read-Host "URL (ex: financeiro)"
    $owner = Read-Host "Email do proprietário"

    New-PnPTenantSite `
        -Title $title `
        -Url "https://$tenantName.sharepoint.com/sites/$url" `
        -Owner $owner `
        -Template "STS#3" `
        -TimeZone 65

    Write-Host "✔ Site criado com sucesso!" -ForegroundColor Green
}

# =========================
# 🗑️ EXCLUIR SITE 
# =========================
function Remove-TeamSite($tenantName, $clientId) {

    $adminUrl = "https://$tenantName-admin.sharepoint.com"
    Connect-PnPIfNeeded $adminUrl $clientId

    $siteUrl = Read-Host "Informe a URL completa do site"

    Write-Host "🗑️ Removendo site..." -ForegroundColor Red
    Remove-PnPTenantSite -Url $siteUrl -Force -SkipRecycleBin

    Write-Host "✔ Site removido permanentemente!"
}

# =========================
# 🗑️ LISTAR SITES EXCLUIDOS 
# =========================
function List-DeletedSites($tenantName, $clientId) {

    Write-Host "`n🗑️ Listando sites excluídos..." -ForegroundColor Yellow

    $adminUrl = "https://$tenantName-admin.sharepoint.com"
    Connect-PnPIfNeeded $adminUrl $clientId

    Get-PnPTenantDeletedSite | Format-Table Url, DeletionTime
}

# =========================
# RELATÓRIO (MULTI DOMÍNIO)
# =========================
function Run-Report($tenantName, $clientId, $dominiosCliente) {

    $adminUrl = "https://$tenantName-admin.sharepoint.com"
    $output = "$basePath\Permissoes_$tenantName.xlsx"

    Connect-PnPIfNeeded $adminUrl $clientId

    $dominiosInternos = @("$tenantName.onmicrosoft.com") + $dominiosCliente

    $sites = Get-PnPTenantSite | Where-Object {
        $_.Template -like "STS*" -and
        $_.Template -notlike "RedirectSite*"
    }

    if (Test-Path $output) { Remove-Item $output }

    foreach ($site in $sites) {

        Write-Host "`nProcessando:" $site.Url -ForegroundColor Cyan

        try {
            Connect-PnPIfNeeded $site.Url $clientId

            $web = Get-PnPWeb

            $groups = @(
                @{Nome="Proprietário"; Grupo=$web.AssociatedOwnerGroup},
                @{Nome="Membro"; Grupo=$web.AssociatedMemberGroup},
                @{Nome="Visitante"; Grupo=$web.AssociatedVisitorGroup}
            )

            $siteData = @()

            foreach ($g in $groups) {

                if ($null -eq $g.Grupo) { continue }

                $users = Get-PnPGroupMember -Identity $g.Grupo

                foreach ($user in $users) {

                    $email = $user.Email
                    if (-not $email -and $user.LoginName -match "\|(.+)$") {
                        $email = $matches[1]
                    }

                    if (-not $email -or $email -notmatch "@") { continue }
                    if ($email -match "sharepoint|system|app@") { continue }

                    $tipo = "Interno"

                    if ($email -match "#EXT#") {
                        $tipo = "Externo"
                    }
                    else {
                        $dominio = $email.Split("@")[1].ToLower()
                        if ($dominiosInternos -notcontains $dominio) {
                            $tipo = "Externo"
                        }
                    }

                    $siteData += [PSCustomObject]@{
                        Nome = $user.Title
                        Email = $email
                        Permissão = $g.Nome
                        TipoUsuario = $tipo
                    }
                }
            }

            $sheetName = ($site.Url.Split("/")[-1]).Substring(0, [Math]::Min(31, ($site.Url.Split("/")[-1]).Length))

            if ($siteData.Count -gt 0) {

                $total = $siteData.Count
                $externos = ($siteData | Where-Object {$_.TipoUsuario -eq "Externo"}).Count

                [PSCustomObject]@{Nome="Site: $($web.Title)"} |
                    Export-Excel -Path $output -WorksheetName $sheetName -StartRow 1

                $siteData |
                    Export-Excel -Path $output -WorksheetName $sheetName -StartRow 3 -AutoSize -AutoFilter -BoldTopRow

                @(
                    [PSCustomObject]@{Nome="Total usuários"; Email=$total}
                    [PSCustomObject]@{Nome="Externos"; Email=$externos}
                ) |
                    Export-Excel -Path $output -WorksheetName $sheetName -StartRow ($siteData.Count + 5)
            }

        } catch {
            Write-Host "❌ Erro:" $_.Exception.Message -ForegroundColor Red
        }
    }

    Write-Host "`n✔ Relatório gerado em $output" -ForegroundColor Green
}


# =========================
# MENU
# =========================
do {

    Show-SessionStatus

    Write-Host "`n====== MENU ======" -ForegroundColor Cyan
    Write-Host "0 - Configurar Tenant e Domínio"
    Write-Host "1 - Registrar / Validar Registration App"
    Write-Host "2 - Gerar Relatório de Permissões"
    Write-Host "3 - Listar Sites de Equipe (SEM Teams - STS#3)"
    Write-Host "4 - Criar Site de Equipe (SEM Teams - STS#3)"
    Write-Host "5 - Excluir Site Equipe"
    Write-Host "6 - Listar Sites Excluídos"
    Write-Host "9 - Sair"

    $op = Read-Host "Escolha"

    if (-not $tenantName -and $op -ne "0" -and $op -ne "9") {
        Write-Host "❌ Configure o tenant primeiro (opção 0)" -ForegroundColor Red
        continue
    }

    switch ($op) {

        "0" {
            $tenantName = Read-Host "Tenant (ex: empresa)"
            $entrada = Read-Host "Domínios (separados por vírgula)"
            $dominiosCliente = $entrada.Split(",") | ForEach-Object { $_.Trim().ToLower() }

            $clientId = Ensure-App $tenantName
        }

        "1" {
            $clientId = Ensure-App $tenantName
        }

        "2" {
            if (-not $clientId) { $clientId = Ensure-App $tenantName }
            Run-Report $tenantName $clientId $dominiosCliente
        }

        "3" {
            if (-not $clientId) { $clientId = Ensure-App $tenantName }
            List-TeamSites $tenantName $clientId
        }

        "4" {
            if (-not $clientId) { $clientId = Ensure-App $tenantName }
            Create-TeamSite $tenantName $clientId
        }

        "5" {
            if (-not $clientId) { $clientId = Ensure-App $tenantName }
            Remove-TeamSite $tenantName $clientId
        }

        "6" {
            if (-not $clientId) { $clientId = Ensure-App $tenantName }
            List-DeletedSites $tenantName $clientId
        }

        "9" {
            Disconnect-PnPOnline
        }
    }

} while ($op -ne "9")