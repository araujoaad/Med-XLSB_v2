<#
  Importar Medicoes e Solucoes
  Copia os dados do ficheiro de medições e/ou do ficheiro de soluções construtivas para a folha
  "Introdução de Dados" da folha de cálculo (.xlsb), numa CÓPIA. O original nunca é alterado.
  Usa o próprio Microsoft Excel, por isso macros, proteções e fórmulas mantêm-se.
#>
param(
    [string]$Medicoes,
    [string]$Solucoes,
    [string]$Folha,
    [switch]$SoFuncoes
)

$ErrorActionPreference = 'Stop'

# ------------------------------------------------------------------ utilidades
function Normalizar([object]$t) {
    if ($null -eq $t) { return '' }
    $d = ([string]$t).Normalize([Text.NormalizationForm]::FormD)
    $s = -join ($d.ToCharArray() | Where-Object { [Globalization.CharUnicodeInfo]::GetUnicodeCategory($_) -ne 'NonSpacingMark' })
    return (($s -replace '\s+', ' ').Trim().ToLowerInvariant())
}

function Numero([object]$v, [int]$linha, [string]$oque) {
    if ($v -is [double] -or $v -is [int] -or $v -is [decimal]) { return [double]$v }
    $n = 0.0
    $s = ([string]$v).Trim().Replace(',', '.')
    if ([double]::TryParse($s, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { return $n }
    throw "Ficheiro de medições, linha ${linha}: falta um número ou o valor não é válido ($oque): '$v'"
}

function Orientacao([object]$v, [int]$linha) {
    $mapa = @{ n='Norte'; s='Sul'; e='Este'; o='Oeste'; w='Oeste'; ne='Nordeste'; no='Noroeste'; nw='Noroeste'; se='Sudeste'; so='Sudoeste'; sw='Sudoeste'
               norte='Norte'; sul='Sul'; este='Este'; oeste='Oeste'; nordeste='Nordeste'; noroeste='Noroeste'; sudeste='Sudeste'; sudoeste='Sudoeste' }
    $k = Normalizar $v
    if (-not $mapa.ContainsKey($k)) { throw "Ficheiro de medições, linha ${linha}: orientação desconhecida '$v'" }
    return $mapa[$k]
}

function Ler-Configuracao([string]$caminho) {
    $c = @{}
    foreach ($l in (Get-Content -LiteralPath $caminho -Encoding UTF8)) {
        $t = $l.Trim()
        if ($t -eq '' -or $t.StartsWith('#')) { continue }
        $i = $t.IndexOf('=')
        if ($i -gt 0) { $c[$t.Substring(0, $i).Trim()] = $t.Substring($i + 1).Trim() }
    }
    return $c
}

# ------------------------------------------------------------ ler as medições
# $grelha: lista de linhas; cada linha é um array com as colunas A a F
function Ler-Seccoes($grelha) {
    $titulos = [ordered]@{
        'espacos'='espacos e pe-direito'; 'paredes'='paredes exteriores'; 'envidracados'='envidracados exteriores'
        'pavExt'='pavimentos exteriores'; 'cobExt'='coberturas exteriores'; 'portas'='portas exteriores'
        'terreos'='pavimentos terreos'; 'enterrados'='pavimentos enterrados'; 'paredesEnterradas'='paredes enterradas'
        'ptl'='ptl exteriores'; 'listaENU'="enu's"; 'paredesENU'='paredes enu'; 'portasENU'='portas enu'
        'pavimentosENU'='pavimentos enu'; 'coberturasENU'='coberturas enu'; 'envidracadosENU'='envidracados enu'; 'ptlENU'='ptl enu'
    }
    $sec = @{}; $avisos = New-Object System.Collections.ArrayList
    $atual = $null; $saltar = $false
    for ($i = 0; $i -lt $grelha.Count; $i++) {
        $linha = $grelha[$i]; $a = (Normalizar $linha[0]) -replace '^\d+\s*-\s*', ''
        if ($a -eq '') { $atual = $null; $saltar = $false; continue }
        if ($saltar) { $saltar = $false; continue }   # linha de cabeçalhos
        $titulo = $null
        if ((Normalizar $linha[1]) -eq '') { foreach ($k in $titulos.Keys) { if ($a.StartsWith($titulos[$k])) { $titulo = $k; break } } }
        if ($titulo) { $atual = $titulo; $sec[$atual] = New-Object System.Collections.ArrayList; $saltar = $true; continue }
        if ($atual) { [void]$sec[$atual].Add(@{ n = $i + 1; v = $linha }) }
        else { [void]$avisos.Add("Linha $($i+1) das medições foi ignorada (secção desconhecida): '$($linha[0])'") }
    }
    foreach ($k in $titulos.Keys) { if (-not $sec.ContainsKey($k)) { [void]$avisos.Add("Secção não encontrada nas medições: '$($titulos[$k])'") } }
    return @{ Seccoes = $sec; Avisos = $avisos }
}

# ------------------------------------------------------------ ler as soluções
# $grelha: colunas A a J. Cada solução começa numa linha com "Elemento|Localização" na coluna J.
# Descrição = coluna H da linha seguinte (ou coluna B, se não houver); U = coluna E.
function Ler-Solucoes($grelha) {
    $lista = New-Object System.Collections.ArrayList; $avisos = New-Object System.Collections.ArrayList; $vistas = @{}
    $elementos = @{ paredes='Parede'; parede='Parede'; portas='Porta'; porta='Porta'; envidracados='Envidracado'; envidracado='Envidracado'
                    pavimentos='Pavimento'; pavimento='Pavimento'; coberturas='Cobertura'; cobertura='Cobertura' }
    $locais = @{ exterior='Exterior'; enu='ENU'; solo='Solo' }
    for ($i = 0; $i -lt $grelha.Count; $i++) {
        $l = $grelha[$i]
        $cat = Normalizar $l[9]
        if (-not $cat.Contains('|')) { continue }
        $partes = $cat.Split('|')
        $nome = ([string]$l[0]).Trim()
        $ptp = ($cat -match 'ptp|ponte') -or ((Normalizar $nome) -match '^ptp')
        $el = $null; $lo = $null
        foreach ($p in $partes) { $p = $p.Trim(); if ($elementos.ContainsKey($p)) { $el = $elementos[$p] }; if ($locais.ContainsKey($p)) { $lo = $locais[$p] } }
        if (-not $el -and $ptp) { $el = 'Parede'; [void]$avisos.Add("Solução '$nome': PTP sem indicação do elemento; foi tratada como parede.") }
        if (-not $el -or -not $lo) { [void]$avisos.Add("Solução '$nome' (linha $($i+1)) não importada: categoria desconhecida '$($l[9])'."); continue }
        $desc = ''
        if ($i + 1 -lt $grelha.Count -and (Normalizar $grelha[$i+1][0]) -eq 'fonte') { $desc = ([string]$grelha[$i+1][7]).Trim() }
        if ($desc -eq '') {
            $desc = ([string]$l[7]).Trim()
            if ($desc -eq '') { $desc = ([string]$l[1]).Trim() }
        }
        $uExato = Numero $l[4] ($i+1) 'U'
        $u = [math]::Round($uExato, 2)
        $esp = $null; if ([string]$l[2] -ne '') { $esp = Numero $l[2] ($i+1) 'espessura' }
        $camadas = @()
        if ($i + 1 -lt $grelha.Count -and (Normalizar $grelha[$i+1][0]) -eq 'fonte') {
            for ($j = $i + 2; $j -lt $grelha.Count -and [string]$grelha[$j][1] -ne '' -and -not ([string]$grelha[$j][9]).Contains('|'); $j++) { $camadas += [string]$grelha[$j][1] }
        }
        $chave = "$el|$lo|$ptp|$u|$(Normalizar $desc)"
        if ($vistas.ContainsKey($chave)) { [void]$avisos.Add("Solução '$nome' (linha $($i+1)) está repetida; só foi inserida uma vez."); continue }
        $vistas[$chave] = $true
        $codigos = @()
        if ($el -eq 'Envidracado' -and $nome -match '^E\s*\d') { $codigos = @([regex]::Matches($nome, '\d+') | ForEach-Object { "E$($_.Value)" }) }
        [void]$lista.Add(@{ Nome = $nome; Elemento = $el; Local = $lo; PTP = $ptp; Desc = $desc; U = $u; UExato = $uExato; Esp = $esp; Camadas = $camadas; Codigos = $codigos })
    }
    return @{ Lista = $lista; Avisos = $avisos }
}

# ------------------------------------------------------------ plano de escrita
# Cada tabela: linhas disponíveis e colunas que o programa preenche
function Novo-Plano($grelha, $cfg, $solucoes) {
    $lido = Ler-Seccoes $grelha
    $s = $lido.Seccoes; $avisos = $lido.Avisos
    $tabelas = New-Object System.Collections.ArrayList
    function Sec($nome) { if ($s.ContainsKey($nome)) { return $s[$nome] } return @() }
    function Tabela($nome, [string[]]$colunas, [int]$primeira, [int]$ultima, $linhas) {
        if ($linhas.Count -eq 0) { return }
        $cap = $ultima - $primeira + 1
        if ($linhas.Count -gt $cap) { throw "$nome só tem $cap linhas e há $($linhas.Count) para importar." }
        [void]$tabelas.Add(@{ Nome = $nome; Colunas = $colunas; Primeira = $primeira; Ultima = $ultima; Linhas = $linhas })
    }
    function Lista { return ,(New-Object System.Collections.ArrayList) }

    # Tabela 1 - espaços (dois blocos de 30 linhas)
    $divisoes = @{}; $t1a = Lista; $t1b = Lista; $areaTotal = 0.0
    foreach ($r in (Sec 'espacos')) {
        $nome = ([string]$r.v[0]).Trim()
        $area = Numero $r.v[1] $r.n 'área'; $pd = Numero $r.v[2] $r.n 'pé-direito'
        $k = Normalizar $nome
        if ($divisoes.ContainsKey($k)) { [void]$avisos.Add("A divisão '$nome' aparece mais de uma vez; os vãos vão ficar associados à primeira.") } else { $divisoes[$k] = $nome }
        $areaTotal += $area
        if ($t1a.Count -lt 30) { [void]$t1a.Add(@($nome, $area, $pd)) } else { [void]$t1b.Add(@($nome, $area, $pd)) }
    }
    Tabela 'Tabela 1 (divisões)' @('B','C','D') 146 175 $t1a
    Tabela 'Tabela 1 (divisões, 2.ª coluna)' @('I','J','K') 146 175 $t1b

    # códigos das janelas (E1, E2...) para a solução respetiva
    $codigoVE = @{}; $nVE = 0; $temVE = $false
    foreach ($x in @($solucoes)) {
        if ($x -and $x.Elemento -eq 'Envidracado' -and $x.Local -eq 'Exterior') { $nVE++; $temVE = $true; foreach ($c in $x.Codigos) { $codigoVE[$c] = "VE$nVE" } }
    }

    # Tabela 4 - paredes exteriores
    $p = Lista; $deduzir = @{}
    foreach ($r in (Sec 'paredes')) {
        $o = Orientacao $r.v[1] $r.n
        $area = Numero $r.v[4] $r.n 'área da parede'; $ded = Numero $r.v[5] $r.n 'área a deduzir'
        if ($ded -gt $area) { [void]$avisos.Add("Linha $($r.n): a área a deduzir ($ded) é maior que a área da parede ($area).") }
        $deduzir[$o] = [double]$deduzir[$o] + $ded
        [void]$p.Add(@($cfg.SolucaoParede, $o, $area, $ded))
    }
    Tabela 'Tabela 4 (paredes exteriores)' @('B','C','E','F') 279 328 $p

    # Tabela 12 - envidraçados exteriores
    $v = Lista; $vaos = @{}
    foreach ($r in (Sec 'envidracados')) {
        $div = ([string]$r.v[0]).Trim(); $k = Normalizar $div
        if ($divisoes.ContainsKey($k)) { $div = $divisoes[$k] }
        else { [void]$avisos.Add("Linha $($r.n): o envidraçado está na divisão '$div', que NÃO existe na lista de espaços.") }
        $o = Orientacao $r.v[1] $r.n
        $cod = ([string]$r.v[2]).Trim().ToUpperInvariant()
        $area = Numero $r.v[3] $r.n 'área do envidraçado'
        $vaos[$o] = [double]$vaos[$o] + $area
        $ve = $cfg.SolucaoEnvidracado
        if ($temVE) {
            if ($codigoVE.ContainsKey($cod)) { $ve = $codigoVE[$cod] }
            else { [void]$avisos.Add("O envidraçado $cod não está em nenhuma solução; ficou com $ve.") }
        }
        [void]$v.Add(@($div, $ve, $o, $area))
    }
    Tabela 'Tabela 12 (envidraçados exteriores)' @('C','D','E','F') 760 809 $v

    # Tabela 15 - portas exteriores
    $t = Lista
    foreach ($r in (Sec 'portas')) {
        $o = Orientacao $r.v[0] $r.n
        $deducao = Numero $r.v[2] $r.n 'área a deduzir'
        $area = Numero $r.v[3] $r.n 'área da porta'
        $vaos[$o] = [double]$vaos[$o] + $deducao
        if ($area -gt 0) { [void]$t.Add(@($cfg.SolucaoPortaExterior, $o, $area)) }
    }
    Tabela 'Tabela 15 (portas exteriores)' @('B','C','E') 894 913 $t

    foreach ($o in (@($deduzir.Keys) + @($vaos.Keys) | Sort-Object -Unique)) {
        $a = [math]::Round([double]$deduzir[$o], 2); $b = [math]::Round([double]$vaos[$o], 2)
        if ([math]::Abs($a - $b) -gt 0.01) { [void]$avisos.Add("Orientação ${o}: as paredes deduzem $a m2, mas os envidraçados + portas somam $b m2. Confirme as medições.") }
    }

    # Pavimentos e coberturas exteriores (usa a linha "Total")
    function Total($nome) {
        $soma = 0.0; $total = $null
        foreach ($r in (Sec $nome)) {
            $area = Numero $r.v[1] $r.n 'área'
            if ((Normalizar $r.v[0]) -eq 'total') { $total = $area } else { $soma += $area }
        }
        if ($null -ne $total) { return [math]::Round($total, 2) }
        return [math]::Round($soma, 2)
    }
    $pav = Lista; $cob = Lista
    $x = Total 'pavExt'; if ($x -gt 0) { [void]$pav.Add(@($cfg.SolucaoPavimento, $x)) }
    $x = Total 'cobExt'; if ($x -gt 0) { [void]$cob.Add(@($cfg.SolucaoCobertura, $x)) }
    Tabela 'Tabela 6.1 (pavimentos exteriores)' @('B','D') 534 553 $pav
    Tabela 'Tabela 8.1 (coberturas exteriores)' @('B','D') 624 643 $cob

    # Envolvente interior (ENU)
    $enu = New-Object System.Collections.ArrayList
    function NomeENU($x) {
        $n = ([string]$x).Trim()
        if ((Normalizar $n) -eq 'adjacente') { return 'Edifício Adjacente' }   # já existe na Tabela 20
        foreach ($e in $enu) { if ((Normalizar $e) -eq (Normalizar $n)) { return $e } }
        [void]$enu.Add($n); return $n
    }

    $muito = New-Object System.Collections.ArrayList
    foreach ($r in (Sec 'listaENU')) {
        $e = NomeENU $r.v[0]
        if ((Normalizar $r.v[2]) -eq 'sim') { [void]$muito.Add($e) }
    }
    if ($muito.Count) { [void]$avisos.Add("ENU com ENU>0,7 (confirme o bztu na Tabela 20): $($muito -join ', ')") }

    $t23 = Lista; $dedENU = @{}; $vaoENU = @{}
    foreach ($r in (Sec 'paredesENU')) {
        $e = NomeENU $r.v[0]; $area = Numero $r.v[1] $r.n 'área'; $ded = Numero $r.v[2] $r.n 'área a deduzir'
        $dedENU[$e] = [double]$dedENU[$e] + $ded
        [void]$t23.Add(@($cfg.SolucaoParedeENU, $e, $area, $ded))
    }
    foreach ($r in (Sec 'portasENU')) {
        $e = NomeENU $r.v[0]; $area = Numero $r.v[2] $r.n 'área da porta'
        $vaoENU[$e] = [double]$vaoENU[$e] + $area
        if ($area -gt 0) { [void]$t23.Add(@($cfg.SolucaoPortaENU, $e, $area, 0.0)) }
    }
    Tabela 'Tabela 23 (paredes e portas para ENU)' @('B','C','E','F') 1196 1225 $t23
    foreach ($r in (Sec 'envidracadosENU')) { $e = NomeENU $r.v[0]; $vaoENU[$e] = [double]$vaoENU[$e] + (Numero $r.v[3] $r.n 'área') }
    foreach ($e in (@($dedENU.Keys) + @($vaoENU.Keys) | Sort-Object -Unique)) {
        $a = [math]::Round([double]$dedENU[$e], 2); $b = [math]::Round([double]$vaoENU[$e], 2)
        if ([math]::Abs($a - $b) -gt 0.01) { [void]$avisos.Add("ENU '$e': as paredes deduzem $a m2, mas as portas + envidraçados somam $b m2. Confirme as medições.") }
    }

    $t26 = Lista
    foreach ($r in (Sec 'pavimentosENU')) { $area = Numero $r.v[1] $r.n 'área'; if ($area -gt 0) { [void]$t26.Add(@($cfg.SolucaoPavimentoENU, (NomeENU $r.v[0]), $area)) } }
    Tabela 'Tabela 26 (pavimentos para ENU)' @('B','C','E') 1291 1305 $t26
    $t29 = Lista
    foreach ($r in (Sec 'coberturasENU')) { $area = Numero $r.v[1] $r.n 'área'; if ($area -gt 0) { [void]$t29.Add(@($cfg.SolucaoCoberturaENU, (NomeENU $r.v[0]), $area)) } }
    Tabela 'Tabela 29 (coberturas para ENU)' @('B','C','E') 1357 1371 $t29
    $t32 = Lista
    foreach ($r in (Sec 'envidracadosENU')) {
        $area = Numero $r.v[3] $r.n 'área'
        if ($area -le 0) { continue }
        $div = ([string]$r.v[1]).Trim(); $k = Normalizar $div
        if ($divisoes.ContainsKey($k)) { $div = $divisoes[$k] }
        [void]$t32.Add(@($cfg.LocalizacaoEnvidracadoENU, $cfg.SolucaoEnvidracadoENU, (NomeENU $r.v[0]), $area, $div))
    }
    Tabela 'Tabela 32 (envidraçados para ENU)' @('B','C','D','E','J') 1428 1457 $t32

    # Terreno
    $pt = Lista; $pe = Lista; $we = Lista
    $x = Total 'terreos'; if ($x -gt 0) { [void]$pt.Add(@($x)) }
    $x = Total 'enterrados'; if ($x -gt 0) { [void]$pe.Add(@($cfg.SolucaoPavimentoEnterrado, $x)) }
    $x = 0.0; foreach ($r in (Sec 'paredesEnterradas')) { $x += Numero $r.v[2] $r.n 'área' }
    if ($x -gt 0) { [void]$we.Add(@($cfg.SolucaoParedeEnterrada, [math]::Round($x, 2))) }
    Tabela 'Tabela 16.1 (pavimento térreo)' @('L') 973 977 $pt
    Tabela 'Tabela 17.2 (pavimento enterrado)' @('B','D') 1005 1009 $pe
    Tabela 'Tabela 18.2 (parede enterrada)' @('B','D') 1028 1032 $we

    # Pontes térmicas lineares: comprimentos por sigla (2PV, Caix, CE, Terr, Cob, Var, Int, Pav)
    function LerPTL($nome) {
        $h = @{}
        foreach ($r in (Sec $nome)) {
            $sigla = (([string]$r.v[0]) -split ' - ')[0].Trim()
            if ($script:SiglasPTL -notcontains $sigla) { [void]$avisos.Add("PTL '$sigla' desconhecida (linha $($r.n)): não importada."); continue }
            $h[$sigla] = [double]$h[$sigla] + (Numero $r.v[1] $r.n 'comprimento')
        }
        return $h
    }
    $ptlExt = LerPTL 'ptl'
    $ptlENU = LerPTL 'ptlENU'

    return @{ Tabelas = $tabelas; ENU = $enu; Avisos = $avisos; AreaTotal = [math]::Round($areaTotal, 2); PTL = $ptlExt; PTLENU = $ptlENU }
}

# ------------------------------------------------------------ escrever na folha
function Tem-Dados($ws, $plano) {
    $com = @()
    foreach ($t in $plano.Tabelas) {
        $achou = $false
        foreach ($col in $t.Colunas) {
            for ($r = $t.Primeira; $r -le $t.Ultima -and -not $achou; $r++) {
                if ([string]$ws.Range("$col$r").Value2 -ne '') { $achou = $true }
            }
        }
        if ($achou) { $com += $t.Nome }
    }
    return $com
}

# O PowerShell do Windows falha ao escrever texto e números pela mesma instrução
# ("System.Double" para "System.String"); por isso a escrita no Excel é feita assim.
function Definir-Valor($celula, $valor) {
    if ($null -ne $valor) { $valor = $valor.psobject.BaseObject }
    if ($celula.GetType().IsCOMObject) {
        [void]$celula.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $celula, [object[]]@(,$valor))
    }
    else { $celula.Value2 = $valor }
}

function Escrever-Celula($ws, [string]$end, $valor, $res) {
    $c = $ws.Range($end)
    if ($ws.ProtectContents -and $c.Locked) { [void]$res.Falhas.Add("$end está bloqueada; não foi escrito '$valor'"); return }
    try { Definir-Valor $c $valor }
    catch { throw "Não consegui escrever '$valor' na célula ${end}: $($_.Exception.Message)" }
    [void]$res.Escritas.Add($end)
}

function Aplicar-Plano($ws, $plano) {
    $res = @{ Escritas = New-Object System.Collections.ArrayList; Falhas = New-Object System.Collections.ArrayList; Resumo = New-Object System.Collections.ArrayList }

    # Tabela 20: acrescentar os nomes dos espaços não-úteis que ainda não existam
    foreach ($nome in $plano.ENU) {
        $livre = 0; $existe = $false
        for ($r = 1113; $r -le 1127; $r++) {
            $atual = [string]$ws.Range("B$r").Value2
            if ($atual -eq '') { if (-not $livre) { $livre = $r } }
            elseif ((Normalizar $atual) -eq (Normalizar $nome)) { $existe = $true }
        }
        if (-not $existe) {
            if ($livre) { Escrever-Celula $ws "B$livre" $nome $res } else { [void]$res.Falhas.Add("Tabela 20 cheia: não foi possível acrescentar o ENU '$nome'") }
        }
    }

    foreach ($t in $plano.Tabelas) {
        $i = 0
        for ($r = $t.Primeira; $r -le $t.Ultima; $r++) {
            for ($j = 0; $j -lt $t.Colunas.Count; $j++) {
                $end = "$($t.Colunas[$j])$r"
                if ($i -lt $t.Linhas.Count) { Escrever-Celula $ws $end $t.Linhas[$i][$j] $res }
                else {
                    # limpar restos de importações anteriores
                    $c = $ws.Range($end)
                    if ([string]$c.Value2 -ne '' -and -not ($ws.ProtectContents -and $c.Locked)) { Definir-Valor $c $null }
                }
            }
            $i++
        }
        [void]$res.Resumo.Add("$($t.Nome): $($t.Linhas.Count) linha(s)")
    }
    return $res
}

# ------------------------------------------------------------ soluções construtivas
# Gen = tabela do tipo genérico (criar linha); Lin = primeira linha da tabela de descrição
function Obter-Destino($sol) {
    $m = @{
      'Parede|Exterior'     = @{ Gen=185;  GenFim=224;  Lin=227;  Fim=276;  Rotulo='Parede Exterior';        ColU=@('L'); Tab='Tabela 3' }
      'Pavimento|Exterior'  = @{ Gen=490;  GenFim=509;  Lin=512;  Fim=531;  Rotulo='Pavimento Exterior';     ColU=@('L'); Tab='Tabela 6' }
      'Cobertura|Exterior'  = @{ Gen=580;  GenFim=599;  Lin=602;  Fim=621;  Rotulo='Cobertura Exterior';     ColU=@('K','L'); Tab='Tabela 8' }
      'Parede|Solo'         = @{ Gen=1014; GenFim=1018; Lin=1021; Fim=1025; Rotulo='Parede Enterrada';       ColU=@(); Tab='Tabela 18.1' }
      'Parede|ENU'          = @{ Gen=1132; GenFim=1161; Lin=1164; Fim=1193; Rotulo='Parede Interior';        ColU=@('L'); Tab='Tabela 22' }
      'Porta|ENU'           = @{ Gen=1132; GenFim=1161; Lin=1164; Fim=1193; Rotulo='Vão Opaco';              ColU=@('L'); Tab='Tabela 22' }
      'Pavimento|ENU'       = @{ Gen=1262; GenFim=1271; Lin=1274; Fim=1288; Rotulo='Pavimento Interior';     ColU=@('L'); Tab='Tabela 25' }
      'Cobertura|ENU'       = @{ Gen=1327; GenFim=1336; Lin=1339; Fim=1353; Rotulo='Cobertura Interior';     ColU=@('L'); Tab='Tabela 28' }
      'Envidracado|Exterior'= @{ Gen=672;  GenFim=691;  Lin=694;  Fim=723;  Rotulo='Envidraçado Exterior';   ColU=@(); Tab='Tabela 10' }
      'Envidracado|ENU'     = @{ Gen=1394; GenFim=1403; Lin=1406; Fim=1425; Rotulo='Envidraçado Interior';   ColU=@('L'); Tab='Tabela 31' }
      'Porta|Exterior'      = @{ Gen=0;    GenFim=0;    Lin=872;  Fim=891;  Rotulo='Vão Opaco Exterior';     ColU=@('L'); Tab='Tabela 14' }
    }
    return $m["$($sol.Elemento)|$($sol.Local)"]
}

# Escolhe na lista da célula um tipo genérico ainda não usado, o mais parecido com a descrição
function Escolher-Tipo($ws, [string]$end, $usados, [string]$desc) {
    $f = [string]$ws.Range($end).Validation.Formula1
    $opcoes = @()
    if ($f.StartsWith('=')) {
        $r = $ws.Evaluate($f.Substring(1))
        foreach ($c in $r.Cells) { $opcoes += [string]$c.Value2 }
    }
    else { $opcoes = $f -split '[;,]' }
    $palavras = @((Normalizar $desc) -split '[^a-z]+' | Where-Object { $_.Length -gt 3 } | Sort-Object -Unique)
    $melhor = $null; $pontos = -1
    foreach ($o in $opcoes) {
        if (-not $o -or ($usados -contains $o)) { continue }
        $n = 0; foreach ($p in $palavras) { if ((Normalizar $o).Contains($p)) { $n++ } }
        if ($n -gt $pontos) { $melhor = $o; $pontos = $n }
    }
    return $melhor
}

# Escreve numa célula com as macros ligadas, como se fosse escrito à mão
function Digitar($excel, $ws, [string]$end, $valor, $res) {
    if ($excel) {
        $excel.EnableEvents = $true
        $ws.Activate()
        [void]$ws.Range($end).Select()
    }
    if ([string]$ws.Range($end).Value2 -ceq [string]$valor) { return }
    Escrever-Celula $ws $end $valor $res
}

function Aplicar-Solucoes($excel, $ws, $lista, $res, $avisos) {
    $grupos = [ordered]@{}
    # paredes antes das portas; correntes antes das PTP
    foreach ($el in 'Parede','Pavimento','Cobertura','Envidracado','Porta') {
        foreach ($ptp in $false,$true) {
            foreach ($x in $lista) {
                if ($x.Elemento -ne $el -or $x.PTP -ne $ptp) { continue }
                $k = "$($x.Elemento)|$($x.Local)"
                if (-not $grupos.Contains($k)) { $grupos[$k] = New-Object System.Collections.ArrayList }
                [void]$grupos[$k].Add($x)
            }
        }
    }
    foreach ($k in $grupos.Keys) {
        if ($k -eq 'Pavimento|Solo') { Aplicar-PavimentoSolo $excel $ws $grupos[$k] $res $avisos; continue }
        $d = Obter-Destino $grupos[$k][0]
        if (-not $d) { foreach ($x in $grupos[$k]) { [void]$res.Falhas.Add("Não há tabela para a solução '$($x.Nome)' ($k)") }; continue }

        # linhas utilizáveis (na envolvente interior, paredes e vãos opacos partilham tabelas)
        $opaco = $k -eq 'Porta|ENU'
        $linhas = @(); $genericas = @()
        for ($r = $d.Lin; $r -le $d.Fim; $r++) {
            $e = ([string]$ws.Range("C$r").Value2).StartsWith('Vão Opaco')
            if ($k -eq 'Porta|Exterior' -or $e -eq $opaco -or ($opaco -and [string]$ws.Range("C$r").Value2 -eq '')) { $linhas += $r }
        }
        if ($d.Gen) {
            $colTipo = 'B'; if ($d.Rotulo.StartsWith('Envidraçado')) { $colTipo = 'C' }
            for ($r = $d.Gen; $r -le $d.GenFim; $r++) {
                $e = [string]$ws.Range("B$r").Value2 -eq 'Vão Opaco'
                if ($colTipo -eq 'C' -or $e -eq $opaco -or ($opaco -and [string]$ws.Range("B$r").Value2 -eq '')) { $genericas += $r }
            }
        }

        $i = 0; $nCorrente = 0; $nPtp = 0; $usados = @()
        foreach ($x in $grupos[$k]) {
            $prefixo = $d.Rotulo
            if ($x.PTP) { $nPtp++; $prefixo = 'Ponte Térmica Plana'; $n = $nPtp } else { $nCorrente++; $n = $nCorrente }
            if ($i -ge $linhas.Count -or ($d.Gen -and $i -ge $genericas.Count)) { [void]$res.Falhas.Add("$($d.Tab) cheia: '$($x.Nome)' não inserida"); continue }
            $lin = $linhas[$i]

            # linha no tipo genérico (a folha só tem a primeira criada)
            if ($d.Gen) {
                $g = $genericas[$i]
                if ($d.Rotulo.StartsWith('Envidraçado')) {
                    if ([string]$ws.Range("C$g").Value2 -eq '') { Digitar $excel $ws "C$g" 'Simples' $res }
                    $tipo = [string]$ws.Range("D$g").Value2
                    if ($tipo -eq '') {
                        $tipo = Escolher-Tipo $ws "D$g" $usados $x.Desc
                        if ($tipo) { Digitar $excel $ws "D$g" $tipo $res; [void]$avisos.Add("Confirme a caixilharia escolhida em D$g para '$($x.Nome)': $tipo") }
                        else { [void]$res.Falhas.Add("Escolha à mão a caixilharia em D$g ('$($x.Nome)')") }
                    }
                }
                else {
                    $classe = 'Solução Corrente'; if ($x.PTP) { $classe = 'Ponte Térmica Plana' }; if ($opaco) { $classe = 'Vão Opaco' }
                    Digitar $excel $ws "B$g" $classe $res
                    $tipo = [string]$ws.Range("D$g").Value2
                    if ($tipo -eq '') {
                        $tipo = Escolher-Tipo $ws "D$g" $usados $x.Desc
                        if ($tipo) { Digitar $excel $ws "D$g" $tipo $res; [void]$avisos.Add("Confirme o 'Tipo de Solução' escolhido em D$g para '$($x.Nome)': $tipo") }
                        else { [void]$res.Falhas.Add("Escolha à mão o Tipo de Solução em D$g ('$($x.Nome)')") }
                    }
                }
                if ($tipo) { $usados += $tipo }
            }

            # tabela de descrição
            if ($k -eq 'Porta|Exterior') {
                Digitar $excel $ws "D$lin" $x.Desc $res
                Digitar $excel $ws "K$lin" 'Não' $res
                if ((Normalizar $x.Desc).Contains('madeira')) { Digitar $excel $ws "M$lin" 'Madeira' $res }
            }
            else {
                if (-not $opaco -and [string]$ws.Range("C$lin").Value2 -eq '') { Digitar $excel $ws "C$lin" "$prefixo - Tipo $n" $res }
                Digitar $excel $ws "D$lin" $x.Desc $res
            }
            foreach ($col in $d.ColU) { Digitar $excel $ws "$col$lin" $x.U $res }
            if ($k -eq 'Envidracado|Exterior') { Digitar $excel $ws "C$(728 + $lin - 694)" $x.U $res }   # Tabela 11, Uwdn
            if ($k -eq 'Parede|Solo') { [void]$avisos.Add("'$($x.Nome)': a tabela das paredes enterradas não tem campo U; só foi inserida a descrição.") }
            [void]$res.Linhas.Add(@{ Chave = $k; Linha = $lin; Sol = $x })
            [void]$res.Resumo.Add("$($x.Nome) -> $($d.Tab), linha $lin (U = $($x.U))")
            $i++
        }
    }
}

function Aplicar-PavimentoSolo($excel, $ws, $lista, $res, $avisos) {
    $nt = 0; $ne = 0
    foreach ($x in $lista) {
        $enterrado = (Normalizar "$($x.Nome) $($x.Desc)").Contains('enterrad')
        if ($enterrado) { $g = 991 + $ne; $lin = 998 + $ne; $rot = 'Pavimento Enterrado'; $tab = 'Tabela 17.1'; $ne++; $n = $ne }
        else { $g = 966 + $nt; $lin = 973 + $nt; $rot = 'Pavimento Térreo'; $tab = 'Tabela 16.1'; $nt++; $n = $nt }
        if ($n -gt 5) { [void]$res.Falhas.Add("$tab cheia: '$($x.Nome)' não inserida"); continue }
        if ([string]$ws.Range("C$g").Value2 -eq '') {
            $usados = @(); for ($r = $g - $n + 1; $r -lt $g; $r++) { $usados += [string]$ws.Range("C$r").Value2 }
            $tipo = Escolher-Tipo $ws "C$g" $usados $x.Desc
            if ($tipo) { Digitar $excel $ws "C$g" $tipo $res; [void]$avisos.Add("Confirme o tipo escolhido em C$g para '$($x.Nome)': $tipo") }
            else { [void]$res.Falhas.Add("Escolha à mão o tipo em C$g ('$($x.Nome)')") }
        }
        Digitar $excel $ws "D$lin" $x.Desc $res
        $chave = 'Terreo'; if ($enterrado) { $chave = 'Enterrado' }
        [void]$res.Linhas.Add(@{ Chave = $chave; Linha = $lin; Sol = $x })
        [void]$res.Resumo.Add("$($x.Nome) -> $tab, linha $lin (descrição)")
    }
}

# ------------------------------------------------------------ preenchimentos complementares
$SiglasPTL = @('2PV','Caix','CE','Terr','Cob','Var','Int','Pav')   # pela ordem das linhas 1039-1046 e 1497-1504
$TiposPTL = @('Duas paredes verticais em ângulo saliente', 'Fachada com caixilharia', 'Zona da caixa de estores',
              'Fach. com pavimentos térreos', 'Fachada com cobertura', 'Fachada com varanda',
              'Fachada com pavimento intermédio', 'Fach. com pavimento sobre o exterior ou ENU')

function Valor($cfg, [string]$chave, $omissao) {
    if ($cfg -and $cfg[$chave]) { return $cfg[$chave] }
    return $omissao
}

# Onde está o isolamento (camadas escritas do interior para o exterior). Devolve '' se não houver.
function Posicao-Isolamento($sol) {
    if (-not $sol) { return '' }
    $c = @($sol.Camadas | ForEach-Object { Normalizar $_ } | Where-Object { $_ -notmatch 'resistencia termica superficial' })
    if ($c.Count -gt 1 -and (Normalizar $sol.Camadas[0]) -match 'exterior') { [array]::Reverse($c) }
    $iso = @(); $est = @()
    for ($i = 0; $i -lt $c.Count; $i++) {
        if ($c[$i] -match 'xps|eps|poliestireno|poliuretano|la mineral|la de rocha|la de vidro|cortica|isolamento|isolante') { $iso += $i }
        elseif ($c[$i] -match 'tijolo|betao armado|bloco|alvenaria|pedra|granito|xisto|calcario|taipa|adobe') { $est += $i }
    }
    if ($iso.Count -eq 0) { return '' }
    $depois = @($est | Where-Object { $_ -gt $iso[-1] }).Count
    $antes = @($est | Where-Object { $_ -lt $iso[0] }).Count
    if ($est.Count -gt 0 -and $depois -eq 0) { return 'Exterior' }
    if ($est.Count -gt 0 -and $antes -eq 0) { return 'Interior' }
    return 'Repartido ou na caixa-de-ar'
}

function Tipo-Vidro([string]$desc) {
    $d = Normalizar $desc
    if ($d -match 'vidros? (duplo|triplo)') { return 'Duplo' }
    if ($d -match 'vidros? simples') { return 'Simples' }
    return ''
}

function Linhas-Tabela($plano, [string]$inicio) {
    foreach ($t in @($plano.Tabelas)) {
        if ($t -and $t.Nome.StartsWith($inicio)) { for ($i = 0; $i -lt $t.Linhas.Count; $i++) { $t.Primeira + $i } }
    }
}

# $plano = $null se não houver medições; $res.Linhas está vazio se não houver soluções
function Aplicar-Complementos($ws, $plano, $solucoes, $res, $avisos, $cfg) {
    function W([string]$end, $valor) { Escrever-Celula $ws $end $valor $res }
    $temSol = @($solucoes).Count -gt 0
    $cor = Valor $cfg 'Cor' 'Clara'; $ventilada = Valor $cfg 'Ventilada' 'Não'
    $grau = Valor $cfg 'GrauVentilacao' 'Fracamente'; $emis = Valor $cfg 'Emissividade' 'Normal'

    $paredeExt = @($solucoes | Where-Object { $_.Elemento -eq 'Parede' -and $_.Local -eq 'Exterior' -and -not $_.PTP })[0]
    $paredeENU = @($solucoes | Where-Object { $_.Elemento -eq 'Parede' -and $_.Local -eq 'ENU' -and -not $_.PTP })[0]
    $paredeSolo = @($solucoes | Where-Object { $_.Elemento -eq 'Parede' -and $_.Local -eq 'Solo' -and -not $_.PTP })[0]
    $cobENU = @($solucoes | Where-Object { $_.Elemento -eq 'Cobertura' -and $_.Local -eq 'ENU' -and -not $_.PTP })[0]
    $haPTP = @($solucoes | Where-Object { $_.PTP }).Count -gt 0

    # linhas criadas pelas soluções
    foreach ($l in $res.Linhas.ToArray()) {
        $r = $l.Linha; $x = $l.Sol
        switch ($l.Chave) {
            'Parede|Exterior' { $v = 'Sim'; if ($haPTP) { $v = 'Não' }; W "O$r" $v }
            'Parede|ENU'      { W "O$r" 'Sim' }
            'Porta|ENU'       { W "O$r" 'Não' }
            'Envidracado|Exterior' {
                $t = 728 + $r - 694; $vidro = Tipo-Vidro $x.Desc
                if ($vidro) {
                    $g = [double]0.78; if ($vidro -eq 'Simples') { $g = [double]0.88 }
                    W "D$t" $g; W "F$t" $g; W "H$t" $vidro
                } else { [void]$avisos.Add("'$($x.Nome)': a descrição não diz se o vidro é simples ou duplo; preencha D, F e H na linha $t.") }
                W "G$t" 'Sem classificação'; W "I$t" ([double]0.70)
            }
            'Terreo' {
                $t = 982 + $r - 973
                $rf = 1 / $x.UExato - 0.26
                if ($rf -gt 0) { W "C$t" ([math]::Round($rf, 2)) }
                else { [void]$avisos.Add("Linha ${t}: com U = $($x.U) a fórmula do Rf não dá um valor positivo; preencha C à mão.") }
                $p = $paredeSolo
                if (-not $p) {
                    $p = $paredeExt
                    if ($p) { [void]$avisos.Add("Linha ${t}: não há solução de parede em contacto com o solo; a espessura e o isolamento perimetral vêm da parede exterior '$($p.Nome)'. Confirme.") }
                }
                if ($p) {
                    if ($null -ne $p.Esp) { W "E$t" $p.Esp }
                    $iso = 'Não'; if (Posicao-Isolamento $p) { $iso = 'Sim' }; W "F$t" $iso
                } else { [void]$avisos.Add("Linha ${t}: sem solução de parede; preencha E e F.") }
                [void]$avisos.Add("Linha ${t}: Rf calculado como 1/U-0,26. Confirme o valor.")
            }
        }
    }

    if (-not $plano) { return }

    foreach ($r in (Linhas-Tabela $plano 'Tabela 4 ')) { W "G$r" $cor; W "H$r" $ventilada; W "I$r" $grau; W "J$r" $emis }
    foreach ($r in (Linhas-Tabela $plano 'Tabela 8.1')) { W "E$r" $cor; W "F$r" $ventilada }
    foreach ($r in (Linhas-Tabela $plano 'Tabela 12 ')) { W "G$r" 'Não' }
    foreach ($r in (Linhas-Tabela $plano 'Tabela 15')) { W "D$r" $cor }
    foreach ($r in (Linhas-Tabela $plano 'Tabela 29')) {
        W "F$r" $cor; W "G$r" $grau; W "H$r" $emis
        if ($cobENU) { W "I$r" $cobENU.U }
    }

    # Pavimento térreo: perímetro exposto = PTL "Terr"
    if (@(Linhas-Tabela $plano 'Tabela 16.1').Count -gt 0) {
        $n = @($res.Linhas.ToArray() | Where-Object { $_.Chave -eq 'Terreo' }).Count
        if ($n -lt 1) { $n = 1 }
        for ($i = 0; $i -lt $n; $i++) { W "D$(982 + $i)" ([double]$plano.PTL['Terr']) }
    }

    # Tabela 20: espaços não-úteis
    foreach ($nome in @($plano.ENU)) {
        for ($r = 1113; $r -le 1127; $r++) {
            if ((Normalizar $ws.Range("B$r").Value2) -eq (Normalizar $nome)) { W "D$r" 'Não'; W "H$r" (Valor $cfg 'VentilacaoENU' 'Fraca (f)'); break }
        }
    }

    # Tabelas 19 (exterior, linhas 1039-1046) e 33 (ENU, linhas 1497-1504)
    $contacta = Valor $cfg 'Caixilharia' 'Não contacta'
    $cobertura = Valor $cfg 'IsolamentoCobertura' 'Sobre'
    $pavimento = Valor $cfg 'IsolamentoPavimento' 'Sobre'
    $teto = Valor $cfg 'TetoFalso' 's/ teto falso'
    foreach ($t in @(
        @{ Linha = 1039; Comp = 'C'; Calc = 'D'; Info1 = 'H'; Info2 = 'I'; Iso = 'J'; Dados = $plano.PTL;    Parede = $paredeExt; Nome = 'exterior' },
        @{ Linha = 1497; Comp = 'D'; Calc = 'E'; Info1 = 'I'; Info2 = 'J'; Iso = 'K'; Dados = $plano.PTLENU; Parede = $paredeENU; Nome = 'ENU' })) {
        $pos = Posicao-Isolamento $t.Parede
        if ($t.Parede -and -not $pos) { [void]$avisos.Add("A parede $($t.Nome) '$($t.Parede.Nome)' não tem isolamento identificado; preencha a coluna $($t.Iso) das PTL.") }
        for ($i = 0; $i -lt 8; $i++) {
            $r = $t.Linha + $i
            W "B$r" $TiposPTL[$i]
            W "$($t.Comp)$r" ([double]$t.Dados[$SiglasPTL[$i]])
            W "$($t.Calc)$r" 'Valores Tabelados'
            if ($i -eq 1) { W "$($t.Info1)$r" $contacta }
            if ($i -eq 4) { W "$($t.Info1)$r" $cobertura }
            if ($i -eq 6) { W "$($t.Info2)$r" $teto }
            if ($i -eq 7) { W "$($t.Info1)$r" $pavimento }
            if ($pos) { W "$($t.Iso)$r" $pos }
        }
        [void]$res.Resumo.Add("PTL $($t.Nome): linhas $($t.Linha) a $($t.Linha + 7)")
    }
    [void]$avisos.Add("Tabela 33: as medições não dizem a que ENU pertence cada PTL. Escolha o 'Espaço não útil' (coluna C) à mão.")
}

if ($SoFuncoes) { return }

# ------------------------------------------------------------ programa principal
Add-Type -AssemblyName System.Windows.Forms

function Escolher([string]$titulo, [string]$filtro, [switch]$Opcional) {
    $d = New-Object System.Windows.Forms.OpenFileDialog
    $d.Title = $titulo; $d.Filter = $filtro
    if ($d.ShowDialog() -ne 'OK') { if ($Opcional) { return '' } throw 'Operação cancelada.' }
    return $d.FileName
}

function Ler-Grelha($excel, [string]$caminho, [int]$colunas) {
    $wbm = $excel.Workbooks.Open($caminho, 0, $true)
    $wm = $wbm.Worksheets.Item(1)
    $ultima = $wm.UsedRange.Row + $wm.UsedRange.Rows.Count - 1
    $grelha = New-Object System.Collections.ArrayList
    for ($r = 1; $r -le $ultima; $r++) {
        $linha = @(); for ($c = 1; $c -le $colunas; $c++) { $linha += $wm.Cells.Item($r, $c).Value2 }
        [void]$grelha.Add($linha)
    }
    $wbm.Close($false)
    return ,$grelha
}

$excel = $null; $destino = $null; $sucesso = $false
try {
    $cfg = Ler-Configuracao (Join-Path $PSScriptRoot 'configuracao.ini')
    if (-not $Medicoes -and -not $Solucoes) {
        $Medicoes = Escolher '1 de 3 - MEDIÇÕES  (carregue em Cancelar para NÃO importar medições)' 'Excel (*.xls;*.xlsx)|*.xls;*.xlsx' -Opcional
        $Solucoes = Escolher '2 de 3 - SOLUÇÕES  (carregue em Cancelar para NÃO importar soluções)' 'Excel (*.xls;*.xlsx)|*.xls;*.xlsx' -Opcional
    }
    if (-not $Medicoes -and -not $Solucoes) { throw 'Não escolheu nenhum ficheiro para importar.' }
    if (-not $Folha) { $Folha = Escolher '3 de 3 - Escolha a FOLHA DE CÁLCULO (.xlsb)' 'Excel binário (*.xlsb)|*.xlsb' }
    if ($Medicoes) { $Medicoes = (Resolve-Path -LiteralPath $Medicoes).Path }
    if ($Solucoes) { $Solucoes = (Resolve-Path -LiteralPath $Solucoes).Path }
    $Folha = (Resolve-Path -LiteralPath $Folha).Path

    Write-Host 'A abrir o Excel...'
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3   # ficheiros de entrada: sem macros

    $lidas = @{ Lista = @(); Avisos = @() }
    if ($Solucoes) {
        Write-Host 'A ler as soluções...'
        $lidas = Ler-Solucoes (Ler-Grelha $excel $Solucoes 10)
        if ($lidas.Lista.Count -eq 0) { throw 'Não encontrei soluções no ficheiro (falta "Elemento|Localização" na coluna J?).' }
    }
    $plano = @{ Tabelas = @(); ENU = @(); Avisos = @(); AreaTotal = $null }
    if ($Medicoes) {
        Write-Host 'A ler as medições...'
        $plano = Novo-Plano (Ler-Grelha $excel $Medicoes 6) $cfg $lidas.Lista
        if ($plano.Tabelas.Count -eq 0) { throw 'Não encontrei dados para importar no ficheiro de medições.' }
    }

    $pasta = Split-Path -Parent $Folha
    $nome = [IO.Path]::GetFileNameWithoutExtension($Folha)
    $destino = Join-Path $pasta ("{0}_importado_{1}.xlsb" -f $nome, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    Copy-Item -LiteralPath $Folha -Destination $destino
    Set-ItemProperty -LiteralPath $destino -Name IsReadOnly -Value $false

    Write-Host 'A abrir a folha de cálculo (pode demorar um pouco)...'
    if ($lidas.Lista.Count) {
        # as soluções precisam das macros da folha (são elas que criam os códigos PDE2, etc.)
        Write-Host 'O Excel vai ficar visível. Não lhe toque; se aparecer uma mensagem, carregue em OK.' -ForegroundColor Yellow
        $excel.AutomationSecurity = 1
        $excel.EnableEvents = $true
        $excel.Visible = $true
    }
    $wb = $excel.Workbooks.Open($destino, 0, $false)
    $ws = $null
    foreach ($s in $wb.Worksheets) { if ((Normalizar $s.Name) -eq 'introducao de dados') { $ws = $s } }
    if (-not $ws) { throw "A folha 'Introdução de Dados' não existe neste ficheiro." }
    if ((Normalizar $ws.Range('B145').Value2) -ne 'divisao' -or (Normalizar $ws.Range('A278').Value2) -ne 'tabela 4' -or (Normalizar $ws.Range('A759').Value2) -ne 'tabela 12') {
        throw 'Esta folha de cálculo tem uma estrutura diferente da versão para a qual o programa foi feito. Nada foi alterado.'
    }

    $ocupadas = @(Tem-Dados $ws $plano)
    if ($ocupadas.Count -gt 0) {
        $msg = "Estas tabelas já têm dados, que vão ser SUBSTITUÍDOS na cópia:`n`n" + ($ocupadas -join "`n") + "`n`nContinuar?"
        if ([System.Windows.Forms.MessageBox]::Show($msg, 'Importar medições', 'YesNo', 'Warning') -ne 'Yes') { throw 'Operação cancelada.' }
    }

    Write-Host 'A escrever os dados...'
    $res = @{ Escritas = New-Object System.Collections.ArrayList; Falhas = New-Object System.Collections.ArrayList; Resumo = New-Object System.Collections.ArrayList; Linhas = New-Object System.Collections.ArrayList }
    $avisos = New-Object System.Collections.ArrayList
    foreach ($a in @($lidas.Avisos) + @($plano.Avisos)) { [void]$avisos.Add($a) }
    if ($lidas.Lista.Count) { Aplicar-Solucoes $excel $ws $lidas.Lista $res $avisos }
    $excel.EnableEvents = $false
    if ($Medicoes) {
        $calculo = $excel.Calculation
        $excel.Calculation = -4135
        $m = Aplicar-Plano $ws $plano
        $excel.Calculation = $calculo
        foreach ($x in $m.Escritas) { [void]$res.Escritas.Add($x) }
        foreach ($x in $m.Falhas) { [void]$res.Falhas.Add($x) }
        foreach ($x in $m.Resumo) { [void]$res.Resumo.Add($x) }
    }
    Write-Host 'A preencher os restantes campos...'
    $planoComp = $null; if ($Medicoes) { $planoComp = $plano }
    Aplicar-Complementos $ws $planoComp $lidas.Lista $res $avisos $cfg
    $excel.Calculation = -4105
    $excel.Calculate()

    $invalidas = @()
    foreach ($end in $res.Escritas) {
        try { if (-not $ws.Range($end).Validation.Value) { $invalidas += "$end = '$($ws.Range($end).Value2)'" } } catch { }
    }

    $wb.Save()
    $wb.Close($false)
    $sucesso = $true

    $rel = @("IMPORTAÇÃO - $(Get-Date -Format 'dd/MM/yyyy HH:mm')", "Ficheiro criado: $destino", '')
    $rel += 'O QUE FOI IMPORTADO'; $rel += $res.Resumo
    if ($Medicoes) { $rel += "Área total das divisões: $($plano.AreaTotal) m2" } else { $rel += 'Medições NÃO importadas: esses campos ficam por preencher.' }
    if (-not $Solucoes) { $rel += 'Soluções NÃO importadas: esses campos ficam por preencher.' }
    $rel += ''; $rel += 'AVISOS (verifique)'
    if ($avisos.Count) { $rel += $avisos } else { $rel += 'Nenhum.' }
    if ($res.Falhas.Count) { $rel += ''; $rel += 'NÃO FOI ESCRITO'; $rel += $res.Falhas }
    if ($invalidas.Count) { $rel += ''; $rel += 'VALORES QUE O EXCEL NÃO ACEITA NA LISTA DA CÉLULA (escolha à mão)'; $rel += $invalidas }
    $rel += ''; $rel += 'Abra o ficheiro, confirme os dados e complete o que os ficheiros não têm (cores, tipo de vidro, etc.).'
    $relatorio = [IO.Path]::ChangeExtension($destino, '.txt')
    Set-Content -LiteralPath $relatorio -Value $rel -Encoding UTF8
    Write-Host 'Concluído.' -ForegroundColor Green
    Start-Process notepad.exe -ArgumentList "`"$relatorio`""
}
catch {
    Write-Host ''
    Write-Host "ERRO: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "(linha $($_.InvocationInfo.ScriptLineNumber) do programa)"
    exit 1
}
finally {
    if ($excel) {
        try { $excel.EnableEvents = $false } catch { }
        try { foreach ($w in @($excel.Workbooks)) { $w.Close($false) } } catch { }
        $excel.Quit()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    if (-not $sucesso -and $destino -and (Test-Path -LiteralPath $destino)) { Remove-Item -LiteralPath $destino -Force -ErrorAction SilentlyContinue }
}
