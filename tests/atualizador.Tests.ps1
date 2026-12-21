<#
  Testes do atualizador com um leitor Zepp falso e pastas temporárias.
  Nunca usa a pasta privada real nem os dados reais. Executar com:
    powershell -NoProfile -ExecutionPolicy Bypass -File tests\atualizador.Tests.ps1
  -Parte 1 (cenários 1–9) e -Parte 2 (10–22) usam pastas independentes: podem correr ao mesmo tempo.
#>
param([ValidateSet(0, 1, 2)][int]$Parte = 0)
$ErrorActionPreference = 'Stop'
$raiz = Split-Path $PSScriptRoot -Parent
$python = Join-Path $raiz '.venv\Scripts\python.exe'
$script = Join-Path $raiz 'scripts\atualizar-zepp.ps1'
$t = Join-Path ([IO.Path]::GetTempPath()) ('zepp-teste-' + [guid]::NewGuid().ToString('N'))
$dados = Join-Path $t 'dados'; $resultados = Join-Path $t 'resultados'; $privado = Join-Path $t 'credenciais'
[void](New-Item -ItemType Directory -Path $t)
$falhas = 0
function Confirmar([bool]$condicao, [string]$descricao) {
    if ($condicao) { Write-Host "  ok  $descricao" -ForegroundColor Green }
    else { Write-Host "  FALHOU  $descricao" -ForegroundColor Red; $script:falhas++ }
}
function Resposta([int]$dias, [int]$remover = 0) {
    $saida = Join-Path $t 'resposta.json'
    & $python -c "import json,sys; sys.path.insert(0, r'$raiz'); from zepp_life_excel_ia import sintetico; w=sintetico.exportacao($dias)[${remover}:]; json.dump({'token':'utilizador:token-de-teste','weights':w}, open(r'$saida','w'))"
    if ($LASTEXITCODE -ne 0) { throw 'Falha ao criar a resposta de teste.' }
}
function Atualizar([string[]]$extra) {
    $saida = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script -SemPausa -SemExcelReal -Hoje 2026-05-10 `
        -PastaDados $dados -PastaResultados $resultados -PastaPrivada $privado -Leitor (Join-Path $t 'leitor.cmd') -Config (Join-Path $t 'config.json') @extra 2>&1
    return @{ Codigo = $LASTEXITCODE; Texto = ($saida | Out-String) }
}
# Como Atualizar, mas em modo interativo. O Read-Host lê da consola (não de stdin), por isso é substituído por
# uma função que devolve as respostas por ordem; sem respostas que cheguem, falha em vez de ficar à espera.
function Atualizar-Interativo([string[]]$respostas) {
    [IO.File]::WriteAllLines((Join-Path $t 'respostas.txt'), $respostas)
    $ErrorActionPreference = 'Continue'      # stderr do processo filho é texto a verificar, não um erro do teste
    $saida = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $t 'interativo.ps1') 2>&1
    return @{ Codigo = $LASTEXITCODE; Texto = ($saida | Out-String) }
}
function Hash([string]$caminho) { (Get-FileHash -LiteralPath $caminho -Algorithm SHA256).Hash }

try {
    & $python -c "import sys; sys.path.insert(0, r'$raiz'); from pathlib import Path; from zepp_life_excel_ia import sintetico; sintetico.criar_projeto(Path(r'$t'))"
    # Leitor falso: ignora o pedido em stdin e devolve a resposta preparada.
    Set-Content -LiteralPath (Join-Path $t 'leitor.cmd') -Value "@type `"%~dp0resposta.json`"`r`n@exit /b 0" -Encoding ASCII
    $interativo = @'
if ($env:ZEPP_TESTE_UTF8) { [Console]::InputEncoding = [Text.Encoding]::UTF8 }      # com BOM
$global:filaRespostas = New-Object Collections.Queue
foreach ($r in [IO.File]::ReadAllLines('{T}\respostas.txt')) { $global:filaRespostas.Enqueue($r) }
function global:Read-Host([string]$Prompt, [switch]$AsSecureString) {
    Write-Host "PERGUNTA: $Prompt"
    if ($global:filaRespostas.Count -eq 0) { throw 'Pergunta sem resposta preparada.' }
    $resposta = [string]$global:filaRespostas.Dequeue()
    if ($AsSecureString) { return (ConvertTo-SecureString $resposta -AsPlainText -Force) }
    return $resposta
}
& '{S}' -SemExcelReal -Hoje 2026-05-10 -PastaDados '{T}\dados' -PastaResultados '{T}\resultados' -PastaPrivada '{T}\credenciais' -Leitor '{T}\leitor.cmd' -Config '{T}\config.json'
exit $LASTEXITCODE
'@
    [IO.File]::WriteAllText((Join-Path $t 'interativo.ps1'), $interativo.Replace('{T}', $t).Replace('{S}', $script), [Text.UTF8Encoding]::new($true))
    # Sessão fictícia guardada com DPAPI na pasta privada DE TESTE (nunca na real).
    [void](New-Item -ItemType Directory -Path $privado)
    ConvertTo-SecureString 'utilizador:sessao-ficticia' -AsPlainText -Force | Export-Clixml -LiteralPath (Join-Path $privado 'sessao.clixml')
    $livro = Join-Path $resultados 'analise-historico-zepp-life.xlsx'
    $ia = Join-Path $resultados 'dados-zepp-life-ia.json'
    $resumo = Join-Path $resultados 'dados-zepp-life-ia-resumo.json'
    $copiaManuais = Join-Path $dados 'medidas-manuais.csv'

    if ($Parte -ne 2) {
    Write-Host '1. Primeira atualização'
    Resposta 100
    $r = Atualizar @()
    Confirmar ($r.Codigo -eq 0) 'termina com sucesso'
    Confirmar ((Test-Path $livro) -and (Test-Path $ia)) 'cria Excel e JSON'
    Confirmar ((Test-Path $resumo) -and ((Get-Item $resumo).Length -lt (Get-Item $ia).Length / 3)) 'cria o JSON compacto (menos de um terço do completo)'
    Confirmar ((Get-Content $copiaManuais -TotalCount 1) -like '*Semana*;*Cintura*') 'guarda a cópia CSV das medidas manuais'
    Confirmar (Test-Path (Join-Path $t 'leitor.cmd.sha256')) 'regista o SHA-256 do leitor na primeira utilização'
    Confirmar (Test-Path (Join-Path $privado 'sessao.clixml')) 'guarda a sessão na pasta privada de teste'
    Confirmar (-not ((Get-Content (Join-Path $privado 'sessao.clixml') -Raw).Contains('token-de-teste'))) 'sessão não fica em texto legível'
    Confirmar (@(Get-ChildItem (Join-Path $dados 'temporario') -Directory -ErrorAction SilentlyContinue).Count -eq 0) 'remove a pasta temporária após sucesso'
    $csv = Get-Content (Join-Path $dados 'exportacao-zepp\zepp-completo.csv') -TotalCount 1
    Confirmar ($csv -like '*;*') 'CSV usa ponto e vírgula'

    Write-Host '2. Nova pesagem'
    Resposta 110
    $r = Atualizar @()
    Confirmar ($r.Codigo -eq 0) 'termina com sucesso'
    $copias = @(Get-ChildItem (Join-Path $dados 'historico') -Directory)
    Confirmar ($copias.Count -eq 1 -and @(Get-ChildItem $copias[0].FullName).Count -eq 6) 'guarda as 6 versões anteriores em historico'

    Write-Host '3. Exportação que perde pesagens antigas'
    $antes = Hash $livro
    Resposta 110 3
    $r = Atualizar @()
    Confirmar ($r.Codigo -eq 1) 'é recusada'
    Confirmar ($r.Texto -match 'perdeu 3 pesagem') 'explica quantas pesagens se perderiam'
    Confirmar ((Hash $livro) -eq $antes) 'Excel fica inalterado'

    Write-Host '4. Bloqueio libertado depois de uma falha'
    Resposta 110
    $r = Atualizar @()
    Confirmar ($r.Codigo -eq 0) 'a atualização seguinte não fica bloqueada'

    Write-Host '5. Excel aberto'
    $aberto = [IO.File]::Open($livro, 'Open', 'ReadWrite', 'None')
    try { $r = Atualizar @() } finally { $aberto.Dispose() }
    Confirmar ($r.Codigo -eq 1 -and $r.Texto -match 'feche o Excel') 'pede para fechar o Excel'

    Write-Host '6. Atualização em curso'
    $lock = [IO.File]::Open((Join-Path $dados '.atualizacao.lock'), 'OpenOrCreate', 'ReadWrite', 'None')
    try { $r = Atualizar @() } finally { $lock.Dispose() }
    Confirmar ($r.Codigo -eq 1 -and $r.Texto -match 'em curso') 'recusa uma segunda atualização simultânea'

    Write-Host '7. Recalcular sem descarregar'
    $exportAntes = Hash (Join-Path $dados 'exportacao-zepp\zepp-completo.json')
    $r = Atualizar @('-SoExcel')
    Confirmar ($r.Codigo -eq 0) 'termina com sucesso'
    Confirmar ((Hash (Join-Path $dados 'exportacao-zepp\zepp-completo.json')) -eq $exportAntes) 'não altera a exportação'

    Write-Host '8. Falha do gerador repõe tudo'
    $antes = Hash $livro
    Copy-Item $livro (Join-Path $t 'bom.xlsx')
    [IO.File]::WriteAllText($livro, 'corrompido')
    $corrompido = Hash $livro
    $r = Atualizar @('-SoExcel')
    Confirmar ($r.Codigo -eq 1 -and $r.Texto -match 'preservar as medidas manuais') 'recusa um Excel ilegível em vez de perder medidas'
    Confirmar ((Hash $livro) -eq $corrompido) 'não substitui o ficheiro'
    Confirmar (@(Get-ChildItem (Join-Path $dados 'temporario') -Directory).Count -ge 1) 'guarda a tentativa falhada com o registo'
    Copy-Item (Join-Path $t 'bom.xlsx') $livro -Force

    Write-Host '9. Falha a meio da substituição repõe o que já tinha sido substituído'
    $antes = Hash $livro
    $preso = [IO.File]::Open($ia, 'Open', 'ReadWrite', 'None')
    try { $r = Atualizar @('-SoExcel') } finally { $preso.Dispose() }
    Confirmar ($r.Codigo -eq 1 -and $r.Texto -match 'foram repostos') 'falha e avisa que repôs os ficheiros'
    Confirmar ((Hash $livro) -eq $antes) 'o Excel volta a ser o anterior'

    }
    if ($Parte -ne 1) {
    if ($Parte -eq 2) { Resposta 110; [void](Atualizar @()) }
    Write-Host '10. Excel apagado: medidas manuais repostas a partir da cópia CSV'
    Copy-Item $livro (Join-Path $t 'bom.xlsx') -Force
    $linhas = @(Get-Content $copiaManuais -Encoding UTF8)
    $linhas[1] = ($linhas[1] -split ';')[0] + ';' + ($linhas[1] -split ';')[0] + ';91.7;39.9;nota de teste'
    [IO.File]::WriteAllLines($copiaManuais, $linhas, [Text.UTF8Encoding]::new($true))
    Remove-Item $livro -Force
    $r = Atualizar @('-SoExcel')
    Confirmar ($r.Codigo -eq 0 -and $r.Texto -match 'repostas') 'gera o Excel e avisa que usou a cópia'
    Confirmar ((Get-Content $ia -Raw -Encoding UTF8) -match '"cintura_cm": 91\.7') 'a medida da cópia aparece no JSON'

    Write-Host '11. Retenção do histórico'
    $historico = Join-Path $dados 'historico'
    foreach ($nome in @('2026-01-05_10-00-00-000', '2026-01-20_10-00-00-000', '2026-02-03_10-00-00-000')) {
        [void](New-Item -ItemType Directory -Path (Join-Path $historico $nome))
        Set-Content -LiteralPath (Join-Path $historico "$nome\x.txt") -Value 'x'
    }
    $recentes = @(Get-ChildItem $historico -Directory | Where-Object { $_.Name -notlike '2026-0[12]-*' }).Count
    $r = Atualizar @('-SoExcel')
    $nomes = @(Get-ChildItem $historico -Directory | ForEach-Object Name)
    Confirmar ($r.Codigo -eq 0 -and $nomes -notcontains '2026-01-05_10-00-00-000') 'apaga a cópia antiga que não é a última do mês'
    Confirmar ($nomes -contains '2026-01-20_10-00-00-000' -and $nomes -contains '2026-02-03_10-00-00-000') 'mantém a última cópia de cada mês'
    Confirmar (@($nomes | Where-Object { $_ -notlike '2026-0[12]-*' }).Count -eq $recentes + 1) 'mantém todas as cópias recentes'
    [void](New-Item -ItemType Directory -Path (Join-Path $historico '2026-01-02_10-00-00-000'))
    $r = Atualizar @('-SoExcel', '-ManterHistoricoDias', '0')
    Confirmar (Test-Path (Join-Path $historico '2026-01-02_10-00-00-000')) '-ManterHistoricoDias 0 não apaga nada'

    Write-Host '12. Leitor alterado'
    # Leitor que recusa a sessão (pedido com Token) e aceita a conta (pedido com Account).
    Set-Content -LiteralPath (Join-Path $t 'leitor.cmd') -Encoding ASCII -Value "@echo off`r`nfindstr /C:`"Token`" >nul`r`nif not errorlevel 1 exit /b 1`r`ntype `"%~dp0resposta.json`"`r`nexit /b 0"
    Resposta 110
    $antes = Hash $livro
    $r = Atualizar @()
    Confirmar ($r.Codigo -eq 1 -and $r.Texto -match 'foi alterado') 'recusa um leitor diferente do registado'
    Confirmar ((Hash $livro) -eq $antes) 'Excel fica inalterado'
    Remove-Item (Join-Path $t 'leitor.cmd.sha256') -Force

    Write-Host '13. Sessão expirada: usa a palavra-passe guardada'
    ConvertTo-SecureString '{"Account":"teste@example.invalid","Password":"senha-ficticia"}' -AsPlainText -Force |
        Export-Clixml -LiteralPath (Join-Path $privado 'conta.clixml')
    Resposta 112
    $r = Atualizar @()
    Confirmar ($r.Codigo -eq 0 -and $r.Texto -match 'A autenticar') 'autentica com a conta guardada e termina com sucesso'
    Confirmar (-not ($r.Texto -match 'senha-ficticia')) 'a palavra-passe não aparece na saída'
    Confirmar (-not ((Get-Content (Join-Path $privado 'conta.clixml') -Raw).Contains('senha-ficticia'))) 'conta não fica em texto legível'

    Write-Host '14. Esquecer só a palavra-passe'
    $r = Atualizar @('-EsquecerPalavraPasse')
    Confirmar ($r.Codigo -eq 0 -and -not (Test-Path (Join-Path $privado 'conta.clixml')) -and (Test-Path (Join-Path $privado 'sessao.clixml'))) 'remove a conta e mantém a sessão'

    Write-Host '15. Pesagens em falta: pergunta interativa'
    # De novo o leitor que aceita a sessão guardada.
    Set-Content -LiteralPath (Join-Path $t 'leitor.cmd') -Value "@type `"%~dp0resposta.json`"`r`n@exit /b 0" -Encoding ASCII
    Remove-Item (Join-Path $t 'leitor.cmd.sha256') -Force
    Resposta 112 2
    $antes = Hash $livro
    $r = Atualizar-Interativo @('sim', '')
    Confirmar ($r.Codigo -eq 1 -and $r.Texto -match 'perdeu 2 pesagem' -and (Hash $livro) -eq $antes) 'só a palavra SIM, em maiúsculas, aceita'
    $r = Atualizar-Interativo @('SIM', '')
    Confirmar ($r.Codigo -eq 0 -and (Hash $livro) -ne $antes) 'com SIM remove as pesagens e atualiza'

    Write-Host '16. Descarga recusada não perde a sessão nova'
    ConvertTo-SecureString '{"Account":"teste@example.invalid","Password":"senha-ficticia"}' -AsPlainText -Force |
        Export-Clixml -LiteralPath (Join-Path $privado 'conta.clixml')
    Remove-Item (Join-Path $privado 'sessao.clixml') -Force
    Resposta 112 9
    $r = Atualizar @()
    Confirmar ($r.Codigo -eq 1 -and (Test-Path (Join-Path $privado 'sessao.clixml'))) 'a sessão fica guardada apesar da recusa'

    Write-Host '17. Início de sessão interativo'
    Resposta 113
    foreach ($caso in @(@('n', $false), @('s', $true))) {
        foreach ($f in @('conta.clixml', 'sessao.clixml')) { Remove-Item (Join-Path $privado $f) -Force -ErrorAction SilentlyContinue }
        $r = Atualizar-Interativo @('teste@example.invalid', 'senha-ficticia', 'talvez', $caso[0], '')
        Confirmar ($r.Codigo -eq 0 -and (Test-Path (Join-Path $privado 'sessao.clixml'))) "resposta '$($caso[0])': entra e guarda a sessão"
        Confirmar ((Test-Path (Join-Path $privado 'conta.clixml')) -eq $caso[1]) "resposta '$($caso[0])': palavra-passe guardada = $($caso[1])"
        Confirmar (-not ($r.Texto -match 'senha-ficticia')) 'a palavra-passe não aparece na saída'
    }

    Write-Host '18. O pedido chega ao leitor em UTF-8, sem BOM, com os acentos certos'
    # Leitor que valida os bytes recebidos (dá erro com BOM ou com outra codificação) antes de responder.
    [IO.File]::WriteAllText((Join-Path $t 'leitor.py'), @'
import json, sys
pedido = json.loads(sys.stdin.buffer.read().decode("utf-8"))
if pedido != {"Account": "teste@example.invalid", "Password": "ficticia-\u00e7\u00e3\u20ac"}:
    sys.exit("pedido diferente do esperado")
sys.stdout.write(open(sys.argv[1], encoding="utf-8").read())
'@)
    Set-Content -LiteralPath (Join-Path $t 'leitor.cmd') -Encoding ASCII -Value "@`"$python`" `"%~dp0leitor.py`" `"%~dp0resposta.json`""
    Remove-Item (Join-Path $t 'leitor.cmd.sha256') -Force
    foreach ($utf8 in @('', '1')) {
        foreach ($f in @('conta.clixml', 'sessao.clixml')) { Remove-Item (Join-Path $privado $f) -Force -ErrorAction SilentlyContinue }
        $env:ZEPP_TESTE_UTF8 = $utf8
        try { $r = Atualizar-Interativo @('teste@example.invalid', 'ficticia-çã€', 'n', '') } finally { $env:ZEPP_TESTE_UTF8 = $null }
        Confirmar ($r.Codigo -eq 0) ('consola ' + $(if ($utf8) { 'em UTF-8' } else { 'com a codificação do sistema' }))
    }

    Write-Host '19. Verificação Xiaomi sem ninguém para a concluir'
    Set-Content -LiteralPath (Join-Path $t 'leitor.cmd') -Encoding ASCII -Value "@echo XIAOMI_VERIFICATION_URL=https://account.xiaomi.com/teste 1>&2`r`n@exit /b 1"
    Remove-Item (Join-Path $t 'leitor.cmd.sha256') -Force
    ConvertTo-SecureString '{"Account":"teste@example.invalid","Password":"senha-ficticia"}' -AsPlainText -Force |
        Export-Clixml -LiteralPath (Join-Path $privado 'conta.clixml')
    $r = Atualizar @()
    Confirmar ($r.Codigo -eq 1 -and $r.Texto -match 'pede uma verifica') 'explica o que fazer e não abre o navegador'

    Write-Host '20. Excel editado durante a atualização'
    # Python falso: gera normalmente e, no fim, simula o utilizador a guardar outra versão do livro.
    Copy-Item $livro (Join-Path $t 'editado.xlsx') -Force
    [IO.File]::AppendAllText((Join-Path $t 'editado.xlsx'), 'edicao')
    Set-Content -LiteralPath (Join-Path $t 'python.cmd') -Encoding ASCII -Value "@echo off`r`n`"$python`" %*`r`nif errorlevel 1 exit /b 1`r`ncopy /y `"%~dp0editado.xlsx`" `"$livro`" >nul"
    $r = Atualizar @('-SoExcel', '-Python', (Join-Path $t 'python.cmd'))
    Confirmar ($r.Codigo -eq 1 -and $r.Texto -match 'foi alterado durante') 'recusa substituir e explica'
    Confirmar ((Hash $livro) -eq (Hash (Join-Path $t 'editado.xlsx'))) 'a versão do utilizador fica intacta'
    Copy-Item (Join-Path $t 'bom.xlsx') $livro -Force

    Write-Host '21. Falha ao arrumar o histórico'
    $antes = Hash $livro
    $r = Atualizar @('-SoExcel', '-ManterHistoricoDias', '2000000000')     # data impossível: a arrumação falha
    Confirmar ($r.Codigo -eq 0 -and $r.Texto -match 'arrumar o hist') 'avisa mas não desfaz a atualização'
    Confirmar ((Hash $livro) -ne $antes) 'o Excel novo fica no lugar'

    Write-Host '22. Esquecer conta'
    $r = Atualizar @('-EsquecerConta')
    Confirmar ($r.Codigo -eq 0 -and -not (Test-Path (Join-Path $privado 'sessao.clixml'))) 'remove a sessão guardada'
    }
} finally {
    if (Test-Path -LiteralPath $t) { Remove-Item -LiteralPath $t -Recurse -Force }
}
if ($falhas) { Write-Host "$falhas verificação(ões) falharam." -ForegroundColor Red; exit 1 }
Write-Host 'Todos os testes do atualizador passaram.' -ForegroundColor Green
