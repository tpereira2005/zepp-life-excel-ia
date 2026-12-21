<#
  Atualiza o Excel e o JSON para IA.
  - Sem parâmetros: descarrega as pesagens da Zepp Life (sessão/conta guardadas com DPAPI) e regenera.
  - -SoExcel: regenera a partir da exportação local, sem contactar a Xiaomi/Zepp.
  - -EsquecerConta: apaga a conta e a sessão guardadas neste computador.
  - -EsquecerPalavraPasse: apaga só a palavra-passe guardada (a sessão continua até expirar).
  - -ManterHistoricoDias N: dias em que todas as cópias de privado\historico são mantidas (30); das mais
    antigas fica uma por mês. 0 = nunca apagar.
  Os resultados são preparados numa pasta temporária, validados e só depois substituem os anteriores;
  as versões anteriores ficam em privado\historico\. Em caso de falha, nada é substituído.
  Pastas: 'Excel e JSON' (resultados que se abrem) e 'privado' (exportação, histórico, temporários).
#>
param(
    [switch]$SoExcel,
    [switch]$EsquecerConta,
    [switch]$EsquecerPalavraPasse,
    [int]$ManterHistoricoDias = 30,
    [switch]$SemPausa,
    [switch]$SemExcelReal,
    [switch]$PermitirRemocoes,
    [string]$PastaDados,
    [string]$PastaResultados,
    [string]$PastaPrivada = (Join-Path $env:LOCALAPPDATA 'ZeppLifeExcel'),
    [string]$Leitor,
    [string]$Config,
    [string]$Python,
    [string]$Hoje
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$raiz = Split-Path $PSScriptRoot -Parent
if (-not $PastaDados) { $PastaDados = Join-Path $raiz 'privado' }
if (-not $PastaResultados) { $PastaResultados = Join-Path $raiz 'Excel e JSON' }
if (-not $Leitor) { $Leitor = Join-Path $raiz 'bin\zepp-reader.exe' }
if (-not $Config) { $Config = Join-Path $raiz 'config.json' }
if (-not $Python) { $Python = Join-Path $raiz '.venv\Scripts\python.exe' }

$contaPath = Join-Path $PastaPrivada 'conta.clixml'
$sessaoPath = Join-Path $PastaPrivada 'sessao.clixml'
$exportJson = Join-Path $PastaDados 'exportacao-zepp\zepp-completo.json'
$exportCsv = Join-Path $PastaDados 'exportacao-zepp\zepp-completo.csv'
$livroPath = Join-Path $PastaResultados 'analise-historico-zepp-life.xlsx'
$iaPath = Join-Path $PastaResultados 'dados-zepp-life-ia.json'
$resumoPath = Join-Path $PastaResultados 'dados-zepp-life-ia-resumo.json'
$copiaManuaisPath = Join-Path $PastaDados 'medidas-manuais.csv'
$pastaTemporaria = Join-Path $PastaDados 'temporario'
$stage = $null
$lockStream = $null
$commitados = @()
$credencial = $null
$guardarSenha = $false
$codigoPython = 0
$resposta = $null
$resultado = $null
$falhou = $false
$sucesso = $false
$logPath = $null

function Ler-Segredo([Security.SecureString]$segredo) {
    $ponteiro = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($segredo)
    try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($ponteiro) }
    finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ponteiro) }
}
function Guardar-Privado($valor, [string]$destino) {
    $temp = $destino + '.new'
    $valor | Export-Clixml -LiteralPath $temp -Encoding UTF8
    Move-Item -LiteralPath $temp -Destination $destino -Force
}
function Invoke-Leitor($pedido) {
    $info = New-Object Diagnostics.ProcessStartInfo
    $info.FileName = $Leitor
    $info.WorkingDirectory = $stage
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    $info.RedirectStandardInput = $true
    $info.RedirectStandardOutput = $true
    $info.RedirectStandardError = $true
    $info.StandardOutputEncoding = [Text.UTF8Encoding]::new($false)
    $processo = New-Object Diagnostics.Process
    $processo.StartInfo = $info
    # O .NET escreve no stdin com a codificação da consola: em UTF-8 acrescenta um BOM que o leitor recusa, e
    # em CP850 estraga os acentos da palavra-passe. Usar UTF-8 sem BOM ao arrancar e enviar os bytes diretamente.
    $codificacaoEntrada = $null
    try { $codificacaoEntrada = [Console]::InputEncoding; [Console]::InputEncoding = [Text.UTF8Encoding]::new($false) } catch { }
    try {
        [void]$processo.Start()
        $saida = $processo.StandardOutput.ReadToEndAsync()
        $erro = $processo.StandardError.ReadToEndAsync()
        # Os segredos seguem por stdin; nunca por argumentos, ficheiros ou registos.
        $bytes = [Text.UTF8Encoding]::new($false).GetBytes(($pedido | ConvertTo-Json -Compress) + "`n")
        $processo.StandardInput.BaseStream.Write($bytes, 0, $bytes.Length)
        $processo.StandardInput.BaseStream.Flush()
        [Array]::Clear($bytes, 0, $bytes.Length)
        $processo.StandardInput.Close()
        if (-not $processo.WaitForExit(300000)) { $processo.Kill(); throw 'A Zepp demorou demasiado a responder. Tente mais tarde.' }
        return @{ Codigo = $processo.ExitCode; Saida = $saida.Result; Erro = $erro.Result }
    } finally {
        $processo.Dispose()
        if ($null -ne $codificacaoEntrada) { try { [Console]::InputEncoding = $codificacaoEntrada } catch { } }
    }
}
function Concluir-Verificacao($res) {
    $m = [regex]::Match($res.Erro, 'XIAOMI_VERIFICATION_URL=(https://\S+)')
    if (-not $m.Success) { return $res }
    $uri = [uri]$m.Groups[1].Value
    if ($uri.Host -ne 'account.xiaomi.com') { throw 'Endereço de verificação inesperado.' }
    if ($SemPausa) { throw 'A Xiaomi pede uma verificação no navegador. Execute ATUALIZAR-EXCEL.cmd e siga as instruções.' }
    $html = Join-Path $stage 'verificacao.html'
    $codificado = [Net.WebUtility]::HtmlEncode($uri.AbsoluteUri)
    [IO.File]::WriteAllText($html, '<meta charset="utf-8"><a id="go" href="' + $codificado + '">Continuar na Xiaomi</a><script>document.getElementById("go").click()</script>', [Text.UTF8Encoding]::new($false))
    $chrome = Join-Path $env:ProgramFiles 'Google\Chrome\Application\chrome.exe'
    if (Test-Path -LiteralPath $chrome) { Start-Process -FilePath $chrome -ArgumentList @('--incognito', '--new-window', ('"' + $html + '"')) }
    else { Start-Process -FilePath $html }
    Write-Host 'Conclua a verificação Xiaomi no navegador.' -ForegroundColor Yellow
    Write-Host 'Na página final (mesmo com erro 404), copie o endereço com Ctrl+L e Ctrl+C.'
    [void](Read-Host 'Regresse aqui e prima Enter')
    $copiado = "$(Get-Clipboard -Raw)".Trim()
    if ($copiado -notmatch '^https://') { throw 'Não há nenhum endereço copiado. Repita e, na página final, copie o endereço completo com Ctrl+L e Ctrl+C.' }
    $regresso = [uri]$copiado
    if ($regresso.Scheme -ne 'https' -or $regresso.Host -ne 'api-mifit-cn.huami.com') { throw 'O endereço copiado não corresponde ao regresso da Xiaomi.' }
    $codigo = [regex]::Match($regresso.Query, '(?:^|[?&])code=([^&]+)')
    if (-not $codigo.Success) { throw 'Falta o código de autorização no endereço copiado.' }
    return Invoke-Leitor @{ Code = [Uri]::UnescapeDataString($codigo.Groups[1].Value) }
}
# Corre `python -m zepp_life_excel_ia <comando> ...`, grava toda a saída no registo e devolve o código de saída.
# Mostra as linhas de resumo e lança o erro (linha "ERRO: ...") se o comando falhar.
# Códigos em $tolerar não lançam erro: ficam em $script:codigoPython para quem chamou decidir.
function Invoke-Python([string[]]$argumentos, [string]$registo, [string]$falha, [int[]]$tolerar = @()) {
    # O Windows PowerShell trata stderr nativo como erro: capturar tudo e decidir pelo código de saída.
    # Também descodifica a saída do Python com a página de código da consola (cp850), o que estraga
    # os acentos: usar UTF-8 durante a chamada e repor a codificação no fim.
    $preferencia = $ErrorActionPreference
    $codificacaoConsola = $null
    try { $codificacaoConsola = [Console]::OutputEncoding; [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false) } catch { }
    $env:PYTHONIOENCODING = 'utf-8'
    Push-Location $raiz
    try {
        $ErrorActionPreference = 'Continue'
        # "$_" converte cada linha de stderr (ErrorRecord) no texto original, sem o prefixo "python.exe :"
        # nem quebras de linha à largura da consola.
        & $Python -m zepp_life_excel_ia @argumentos 2>&1 | ForEach-Object { "$_" } |
            Out-File -LiteralPath $registo -Append -Encoding utf8
        $codigo = $LASTEXITCODE
    } finally {
        Pop-Location; $ErrorActionPreference = $preferencia
        if ($null -ne $codificacaoConsola) { try { [Console]::OutputEncoding = $codificacaoConsola } catch { } }
    }
    $linhas = @(Get-Content -LiteralPath $registo)
    $linhas | Where-Object { $_ -match '^(Excel real|Aviso|LEITURAS=)' } | ForEach-Object { Write-Host $_ }
    $script:codigoPython = $codigo
    if ($codigo -ne 0 -and $tolerar -notcontains $codigo) {
        $motivo = $linhas | Where-Object { $_ -match '^ERRO:' } | Select-Object -First 1
        throw ($falha + $(if ($motivo) { ' ' + ($motivo -replace '^ERRO:\s*', '') } else { '' }) + ' Registo completo: ' + $registo)
    }
}
# O executável do leitor recebe a palavra-passe: confirmar que é o mesmo da primeira utilização.
# O hash fica em <leitor>.sha256; se o leitor for substituído de propósito, apaga-se esse ficheiro.
function Confirmar-Leitor {
    $publicado = Join-Path $raiz 'leitor\zepp-reader.exe.sha256'
    $hash = (Get-FileHash -LiteralPath $Leitor -Algorithm SHA256).Hash.ToLowerInvariant()
    $registado = $Leitor + '.sha256'
    if (Test-Path -LiteralPath $registado) {
        $esperado = ((Get-Content -LiteralPath $registado -TotalCount 1) -split '\s+')[0].Trim().ToLowerInvariant()
        if ($esperado -ne $hash) {
            throw ("O leitor Zepp ($Leitor) foi alterado desde a última utilização (SHA-256 $hash, esperado $esperado). " +
                'Por segurança, nada foi enviado. Se o substituiu de propósito, apague o ficheiro ' + $registado + ' e repita.')
        }
    } else {
        [IO.File]::WriteAllText($registado, $hash + "`r`n", [Text.UTF8Encoding]::new($false))
        Write-Host "Leitor Zepp registado (SHA-256 $hash)."
    }
    if (Test-Path -LiteralPath $publicado) {
        $oficial = ((Get-Content -LiteralPath $publicado -TotalCount 1) -split '\s+')[0].Trim().ToLowerInvariant()
        if ($oficial -ne $hash) {
            Write-Host 'Aviso: o leitor não é o compilado pelo CI a partir deste repositório. Para o trocar: docs/INSTALACAO.md.' -ForegroundColor Yellow
        }
    }
}
function Get-HashOuVazio([string]$caminho) {
    if (-not (Test-Path -LiteralPath $caminho)) { return '' }
    try { return (Get-FileHash -LiteralPath $caminho -Algorithm SHA256).Hash }
    catch { throw 'O Excel foi aberto durante a atualização. Nada foi substituído. Guarde, feche o Excel e repita.' }
}
# Mantém todas as cópias dos últimos $dias dias; das anteriores, só a mais recente de cada mês.
function Limpar-Historico([string]$pasta, [int]$dias) {
    if ($dias -le 0 -or -not (Test-Path -LiteralPath $pasta)) { return }
    $limite = (Get-Date).Date.AddDays(-$dias).ToString('yyyy-MM-dd')
    $antigas = @(Get-ChildItem -LiteralPath $pasta -Directory |
        Where-Object { $_.Name -match '^\d{4}-\d{2}-\d{2}_' -and $_.Name.Substring(0, 10) -lt $limite })
    $apagadas = 0
    foreach ($grupo in ($antigas | Group-Object { $_.Name.Substring(0, 7) })) {
        $grupo.Group | Sort-Object Name -Descending | Select-Object -Skip 1 | ForEach-Object {
            try { Remove-Item -LiteralPath $_.FullName -Recurse -Force; $apagadas++ } catch { }
        }
    }
    if ($apagadas) { Write-Host "Histórico: $apagadas cópia(s) com mais de $dias dias removida(s); fica uma por mês." }
}

try {
    if ($EsquecerPalavraPasse) {
        if (Test-Path -LiteralPath $contaPath) { Remove-Item -LiteralPath $contaPath -Force }
        Write-Host 'Palavra-passe guardada removida deste computador. A sessão atual continua válida até expirar.'
        $sucesso = $true
        return
    }
    if ($EsquecerConta) {
        foreach ($alvo in @($contaPath, $sessaoPath)) { if (Test-Path -LiteralPath $alvo) { Remove-Item -LiteralPath $alvo -Force } }
        Write-Host 'Conta e sessão guardadas removidas deste computador. Os dados e o Excel foram mantidos.'
        $sucesso = $true
        return
    }
    [void](New-Item -ItemType Directory -Force -Path $PastaDados)
    [void](New-Item -ItemType Directory -Force -Path $PastaResultados)
    try { $lockStream = [IO.File]::Open((Join-Path $PastaDados '.atualizacao.lock'), 'OpenOrCreate', 'ReadWrite', 'None') }
    catch { throw 'Já existe uma atualização em curso. Feche a outra janela de atualização e tente novamente.' }
    if (Test-Path -LiteralPath $livroPath) {
        try { $teste = [IO.File]::Open($livroPath, 'Open', 'ReadWrite', 'None'); $teste.Dispose() }
        catch { throw 'Guarde e feche o Excel antes de atualizar.' }
    }
    if (-not (Test-Path -LiteralPath $Python)) { throw 'O ambiente Python não está instalado. Execute INSTALAR.cmd.' }
    if (-not (Test-Path -LiteralPath $Config)) { throw 'Falta config.json. Copie config.example.json para config.json e ajuste os valores.' }
    $stage = Join-Path $pastaTemporaria ((Get-Date -Format 'yyyy-MM-dd_HH-mm-ss') + '_' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    [void](New-Item -ItemType Directory -Path $stage -Force)
    $logPath = Join-Path $stage 'gerador.log'
    $novoJson = Join-Path $stage 'zepp-completo.json'
    $novoCsv = Join-Path $stage 'zepp-completo.csv'
    $novoLivro = Join-Path $stage 'analise-historico-zepp-life.xlsx'
    $novoIa = Join-Path $stage 'dados-zepp-life-ia.json'
    $novoResumo = Join-Path $stage 'dados-zepp-life-ia-resumo.json'
    $novaCopiaManuais = Join-Path $stage 'medidas-manuais.csv'

    if (-not $SoExcel) {
        if (-not (Test-Path -LiteralPath $Leitor)) { throw "Leitor Zepp não encontrado em $Leitor. Consulte docs/INSTALACAO.md." }
        [void](New-Item -ItemType Directory -Path $PastaPrivada -Force)
        # Só o utilizador atual acede à pasta privada (apenas DACL; sem pedir privilégios de auditoria).
        $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User
        $acl = New-Object Security.AccessControl.DirectorySecurity
        $acl.SetAccessRuleProtection($true, $false)
        $acl.SetAccessRule((New-Object Security.AccessControl.FileSystemAccessRule($sid, 'FullControl', 'ContainerInherit,ObjectInherit', 'None', 'Allow')))
        [IO.Directory]::SetAccessControl($PastaPrivada, $acl)
        Confirmar-Leitor
        if (Test-Path -LiteralPath $sessaoPath) {
            Write-Host 'A reutilizar a sessão guardada...' -ForegroundColor Cyan
            try { $resultado = Invoke-Leitor @{ Token = (Ler-Segredo (Import-Clixml -LiteralPath $sessaoPath)) } }
            catch { Write-Host 'Não foi possível reutilizar a sessão.' }
        }
        if ($null -eq $resultado -or $resultado.Codigo -ne 0) {
            if (Test-Path -LiteralPath $contaPath) {
                $guardada = (Ler-Segredo (Import-Clixml -LiteralPath $contaPath)) | ConvertFrom-Json
                $credencial = New-Object Management.Automation.PSCredential($guardada.Account, (ConvertTo-SecureString $guardada.Password -AsPlainText -Force))
                $guardada = $null
                $guardarSenha = $true
            } else {
                Write-Host 'É preciso iniciar sessão na conta Xiaomi.' -ForegroundColor Cyan
                $conta = Read-Host 'Email ou identificador Xiaomi'
                if ([string]::IsNullOrWhiteSpace($conta)) { throw 'Falta a conta Xiaomi.' }
                $senha = Read-Host 'Palavra-passe Xiaomi' -AsSecureString
                $credencial = New-Object Management.Automation.PSCredential($conta.Trim(), $senha)
                Write-Host 'A sessão é sempre guardada (cifrada para o seu utilizador Windows). A palavra-passe é opcional:'
                Write-Host '  s = guardar cifrada, para renovar a sessão sem a voltar a pedir;'
                Write-Host '  n = não guardar; volta a ser pedida quando a sessão expirar.'
                do { $opcao = (Read-Host 'Guardar a palavra-passe neste computador? (s/n)').Trim().ToLowerInvariant() } until ($opcao -in @('s', 'n'))
                $guardarSenha = ($opcao -eq 's')
            }
            Write-Host 'A autenticar na Xiaomi...'
            $resultado = Invoke-Leitor @{ Account = $credencial.UserName; Password = $credencial.GetNetworkCredential().Password }
            $resultado = Concluir-Verificacao $resultado
        }
        if ($resultado.Codigo -ne 0) {
            $detalhe = ($resultado.Erro -split "`n" | Where-Object { $_ -and $_ -notmatch 'XIAOMI_VERIFICATION_URL' } | Select-Object -First 1)
            throw ('A autenticação ou a leitura Zepp falhou' + $(if ($detalhe) { ': ' + $detalhe.Trim() } else { '.' }) +
                ' Os dados anteriores foram preservados. Se mudou a palavra-passe, execute ESQUECER-CONTA.cmd.')
        }
        $resposta = $resultado.Saida | ConvertFrom-Json
        # Guardar já a sessão: é válida mesmo que a descarga venha a ser recusada mais abaixo.
        Guardar-Privado (ConvertTo-SecureString -String $resposta.token -AsPlainText -Force) $sessaoPath
        if ($null -ne $credencial -and $guardarSenha) {
            $pacote = @{ Account = $credencial.UserName; Password = $credencial.GetNetworkCredential().Password } | ConvertTo-Json -Compress
            Guardar-Privado (ConvertTo-SecureString $pacote -AsPlainText -Force) $contaPath
            $pacote = $null
        }
        $dados = @($resposta.weights)
        [IO.File]::WriteAllText($novoJson, (ConvertTo-Json -InputObject $dados -Depth 10), [Text.UTF8Encoding]::new($false))
        # Vazia, inválida, com duplicados ou com pesagens anteriores em falta (por instante UTC) -> recusada.
        $validar = @('validar-exportacao', '--nova', $novoJson, '--anterior', $exportJson)
        if ($PermitirRemocoes) { $validar += '--permitir-remocoes' }
        Invoke-Python $validar (Join-Path $stage 'validacao.log') 'Exportação recusada:' @(2)
        if ($codigoPython -eq 2) {
            # Só faltam pesagens que existiam antes. Em modo interativo, perguntar; senão, recusar como sempre.
            $motivo = (@(Get-Content -LiteralPath (Join-Path $stage 'validacao.log')) | Where-Object { $_ -match '^ERRO:' } |
                Select-Object -First 1) -replace '^ERRO:\s*', ''
            $aceitar = $false
            if (-not $SemPausa) {
                Write-Host $motivo -ForegroundColor Yellow
                $aceitar = ((Read-Host 'Apagou estas pesagens de propósito na Zepp Life? Escreva SIM para as remover também aqui') -ceq 'SIM')
            }
            if (-not $aceitar) { throw ('Exportação recusada: ' + $motivo) }
            Invoke-Python ($validar + '--permitir-remocoes') (Join-Path $stage 'validacao-2.log') 'Exportação recusada:'
        }
        $dados | Export-Csv -LiteralPath $novoCsv -NoTypeInformation -Encoding UTF8 -Delimiter ';'
        Write-Host "Exportação recebida: $($dados.Count) pesagens." -ForegroundColor Cyan
    } else {
        if (-not (Test-Path -LiteralPath $exportJson)) { throw 'Ainda não existe exportação local. Execute ATUALIZAR-EXCEL.cmd.' }
        Copy-Item -LiteralPath $exportJson -Destination $novoJson
    }

    Write-Host 'A gerar o Excel e o JSON e a preservar as medidas manuais...' -ForegroundColor Cyan
    # As medidas manuais são lidas daqui: se o livro mudar até à substituição, essas edições perdiam-se.
    $hashLivroLido = Get-HashOuVazio $livroPath
    $argumentos = @('gerar', '--origem', $novoJson, '--existente', $livroPath, '--excel', $novoLivro,
        '--json', $novoIa, '--config', $Config, '--json-resumo', $novoResumo,
        '--copia-manuais', $copiaManuaisPath, '--guardar-copia-manuais', $novaCopiaManuais)
    if ($SemExcelReal) { $argumentos += '--sem-excel-real' }
    if ($Hoje) { $argumentos += @('--hoje', $Hoje) }
    Invoke-Python $argumentos $logPath 'Falha ao gerar o Excel/JSON.'
    if (@($novoLivro, $novoIa, $novoResumo, $novaCopiaManuais | Where-Object { -not (Test-Path -LiteralPath $_) }).Count) {
        throw "Falha ao gerar o Excel/JSON. Registo completo: $logPath"
    }
    $ia = Get-Content -LiteralPath $novoIa -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($ia.metadados.sha256_excel -ne (Get-FileHash -LiteralPath $novoLivro -Algorithm SHA256).Hash.ToLowerInvariant()) { throw 'O Excel e o JSON não correspondem (hash diferente).' }

    if ((Get-HashOuVazio $livroPath) -ne $hashLivroLido) {
        throw 'O Excel foi alterado durante a atualização. Nada foi substituído e as suas alterações estão intactas. Feche o Excel e repita.'
    }
    $pares = @(@($novoLivro, $livroPath), @($novoIa, $iaPath), @($novoResumo, $resumoPath), @($novaCopiaManuais, $copiaManuaisPath))
    if (-not $SoExcel) { $pares = @(@($novoJson, $exportJson), @($novoCsv, $exportCsv)) + $pares }
    $copias = Join-Path $PastaDados ('historico\' + (Get-Date -Format 'yyyy-MM-dd_HH-mm-ss-fff'))
    [void](New-Item -ItemType Directory -Path $copias -Force)
    [void](New-Item -ItemType Directory -Path (Split-Path $exportJson) -Force)
    foreach ($par in $pares) {
        $copia = Join-Path $copias ([IO.Path]::GetFileName($par[1]))
        if (Test-Path -LiteralPath $par[1]) { [IO.File]::Replace($par[0], $par[1], $copia); $commitados += , @($par[1], $copia) }
        else { [IO.File]::Move($par[0], $par[1]); $commitados += , @($par[1], $null) }
    }
    if (@(Get-ChildItem -LiteralPath $copias).Count -eq 0) { [IO.Directory]::Delete($copias) }
    $sucesso = $true
    # A atualização já está feita: um problema na arrumação do histórico não pode desfazê-la.
    try { Limpar-Historico (Join-Path $PastaDados 'historico') $ManterHistoricoDias }
    catch { Write-Host ('Aviso: não foi possível arrumar o histórico: ' + $_.Exception.Message) -ForegroundColor Yellow }
    Write-Host 'Atualização concluída. Excel e JSON para IA validados; versões anteriores guardadas em privado\historico.' -ForegroundColor Green
    Write-Host $livroPath
    Write-Host $iaPath
    Write-Host $resumoPath
} catch {
    $falhou = $true
    $mensagem = $_.Exception.Message
    foreach ($par in $commitados) {
        try {
            if ($null -ne $par[1]) { Copy-Item -LiteralPath $par[1] -Destination $par[0] -Force }
            elseif (Test-Path -LiteralPath $par[0]) { Remove-Item -LiteralPath $par[0] -Force }
        } catch { $mensagem += "`nATENÇÃO: não foi possível repor $($par[0]); a cópia anterior está em $($par[1])." }
    }
    if ($commitados.Count) { $mensagem += "`nOs ficheiros anteriores foram repostos." }
} finally {
    foreach ($variavel in @('PYTHONIOENCODING')) { [Environment]::SetEnvironmentVariable($variavel, $null) }
    # Libertar o bloqueio ANTES de qualquer pausa: uma janela de erro aberta não pode bloquear a próxima atualização.
    if ($null -ne $lockStream) { $lockStream.Dispose() }
    if ($null -ne $stage -and (Test-Path -LiteralPath $stage)) {
        $html = Join-Path $stage 'verificacao.html'
        if (Test-Path -LiteralPath $html) { Remove-Item -LiteralPath $html -Force }
        if ($sucesso) { Remove-Item -LiteralPath $stage -Recurse -Force }
    }
    # Guardar só as 5 tentativas falhadas mais recentes e nenhuma com mais de 30 dias (contêm dados pessoais).
    if (Test-Path -LiteralPath $pastaTemporaria) {
        $limiteTentativas = (Get-Date).Date.AddDays(-30).ToString('yyyy-MM-dd')
        $tentativas = @(Get-ChildItem -LiteralPath $pastaTemporaria -Directory | Sort-Object Name -Descending)
        @($tentativas | Select-Object -Skip 5) + @($tentativas | Where-Object { $_.Name -match '^\d{4}-\d{2}-\d{2}_' -and $_.Name.Substring(0, 10) -lt $limiteTentativas }) |
            Sort-Object FullName -Unique | Where-Object { $_.FullName -ne $stage } |
            ForEach-Object { try { Remove-Item -LiteralPath $_.FullName -Recurse -Force } catch { } }
    }
    $credencial = $null; $resposta = $null; $resultado = $null
}
if ($falhou) {
    Write-Host $mensagem -ForegroundColor Red
    if ($null -ne $logPath -and (Test-Path -LiteralPath $logPath)) { Write-Host "Detalhes: $logPath" }
    if (-not $SemPausa) { [void](Read-Host 'Prima Enter para fechar') }
    exit 1
}
if (-not $SemPausa) { [void](Read-Host 'Prima Enter para fechar') }
exit 0
