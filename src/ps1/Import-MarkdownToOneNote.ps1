<#
.SYNOPSIS
    指定したMarkdownファイル(.md)をOneNoteの指定ノートブック内「md」セクションへ転記します。

.DESCRIPTION
    Windows PowerShell 5.1 + OneNoteデスクトップアプリ (COM API / 2013スキーマ) 向けスクリプトです。
    Markdownの見出し・装飾・表・ネストした箇条書き/番号付きリスト・コードブロック・引用・リンク・区切り線を
    OneNoteネイティブXMLに変換して新規ページとして登録します。
    見出し2以降は階層に応じてインデントを1ずつ下げ、箇条書き・番号付きリストはさらに1つインデントを下げます。
    また、Get-ChildItem 等のパイプライン入力（FileInfo / 文字列パス）にも対応しています。

.PARAMETER Path
    転記対象のMarkdownファイル(.md)のパス。パイプラインからの直接入力にも対応します。

.PARAMETER NotebookName
    転記先のOneNoteノートブック名。ワイルドカード（例: "*test*"）による部分一致に対応します。
    複数ヒットした場合はエラー終了します。

.EXAMPLE
    .\Import-MarkdownToOneNote.ps1 -Path "C:\work\sample.md" -NotebookName "ナレッジ"

.EXAMPLE
    Get-ChildItem "C:\work" -Filter "*SKILL*.md" -Recurse | Select-Object -First 1 | .\Import-MarkdownToOneNote.ps1 -NotebookName "*test*"
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0, ValueFromPipeline = $true, ValueFromPipelineByPropertyName = $true)]
    [Alias('FullName')]
    [string]$Path,

    [Parameter(Position = 1)]
    [string]$NotebookName
)

begin {
    Set-StrictMode -Version Latest
    $ErrorActionPreference = 'Stop'

    # ==============================================================================
    # 定数・スタイル設定
    # ==============================================================================
    $script:OneNoteNs       = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
    $script:TargetSection   = 'md'
    $script:HeadingColor    = '#1F4E79'
    $script:TableHeaderBg   = '#D9E1F2'
    $script:CodeBg          = '#F2F2F2'
    $script:QuoteColor      = '#595959'
    $script:HrColor         = '#BFBFBF'
    $script:WarnedSyntax    = New-Object 'System.Collections.Generic.HashSet[string]'
    $script:PipelinePaths   = New-Object 'System.Collections.Generic.List[string]'

    # ==============================================================================
    # ログ・エラー終了ヘルパー
    # ==============================================================================
    function Write-InfoLog {
        param([string]$Message)
        Write-Host "[INFO] $Message"
    }

    function Write-WarnLog {
        param([string]$Key, [string]$Message)
        if ($script:WarnedSyntax.Add($Key)) {
            Write-Host "[WARN] $Message" -ForegroundColor Yellow
        }
    }

    function Write-SuccessLog {
        param([string]$Message)
        Write-Host "[SUCCESS] $Message" -ForegroundColor Green
    }

    function Exit-WithError {
        param(
            [string]$Code,
            [string]$Message,
            [hashtable]$Details = @{}
        )
        Write-Host "[ERROR][$Code] $Message" -ForegroundColor Red
        foreach ($key in $Details.Keys) {
            Write-Host ("{0,-10}: {1}" -f $key, $Details[$key]) -ForegroundColor Red
        }
        exit 1
    }

    # ==============================================================================
    # エスケープ・文字幅計算ヘルパー
    # ==============================================================================
    function Escape-HtmlText {
        param([string]$Text)
        if ($null -eq $Text) { return '' }
        $escaped = $Text.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;')
        # CDATA終端文字の安全なエスケープ
        return $escaped.Replace(']]>', ']]]]><![CDATA[>')
    }

    function Escape-XmlAttr {
        param([string]$Text)
        if ($null -eq $Text) { return '' }
        return [System.Security.SecurityElement]::Escape($Text)
    }

    function Get-DisplayWidth {
        param([string]$Text)
        if ([string]::IsNullOrEmpty($Text)) { return 0 }
        # Markdown記号を除いた概算表示幅（全角=2, 半角=1）
        $plain = $Text -replace '\*\*\*|\*\*|\*|~~|`', ''
        $plain = $plain -replace '\[([^\]]+)\]\([^\)]+\)', '$1'
        $width = 0
        foreach ($ch in $plain.ToCharArray()) {
            if ([int]$ch -gt 0x7F) { $width += 2 } else { $width += 1 }
        }
        return $width
    }

    # ==============================================================================
    # インラインMarkdownパーサー (OneNote CDATA内HTML変換)
    # ==============================================================================
    function Convert-InlineTextSegment {
        param([string]$Text)
        if ([string]::IsNullOrEmpty($Text)) { return '' }

        $sb = New-Object System.Text.StringBuilder
        $len = $Text.Length
        $pos = 0

        while ($pos -lt $len) {
            $rest = $Text.Substring($pos)

            # 1. 画像構文 ![alt](url) -> 非対応のため警告＋プレーンテキスト化
            if ($rest -match '^!\[([^\]]*)\]\(([^\)]+)\)') {
                Write-WarnLog -Key 'image' -Message 'Markdown画像構文が含まれています。画像は埋め込まずテキストとして転記します。'
                $alt = $Matches[1]
                $url = $Matches[2]
                $label = if ([string]::IsNullOrWhiteSpace($alt)) { "[画像: $url]" } else { "[画像: $alt ($url)]" }
                [void]$sb.Append((Escape-HtmlText $label))
                $pos += $Matches[0].Length
                continue
            }

            # 2. リンク [text](url)
            if ($rest -match '^\[([^\]]+)\]\(([^\)\s]+)(?:\s+"[^"]*")?\)') {
                $linkText = Convert-InlineTextSegment -Text $Matches[1]
                $linkUrl  = Escape-HtmlText $Matches[2]
                [void]$sb.Append("<a href=""$linkUrl"">$linkText</a>")
                $pos += $Matches[0].Length
                continue
            }

            # 3. 太字+斜体 ***text***
            if ($rest -match '^\*\*\*(.+?)\*\*\*') {
                $inner = Convert-InlineTextSegment -Text $Matches[1]
                [void]$sb.Append("<span style='font-weight:bold;font-style:italic'>$inner</span>")
                $pos += $Matches[0].Length
                continue
            }

            # 4. 太字 **text**
            if ($rest -match '^\*\*(.+?)\*\*') {
                $inner = Convert-InlineTextSegment -Text $Matches[1]
                [void]$sb.Append("<span style='font-weight:bold'>$inner</span>")
                $pos += $Matches[0].Length
                continue
            }

            # 5. 取り消し線 ~~text~~
            if ($rest -match '^~~(.+?)~~') {
                $inner = Convert-InlineTextSegment -Text $Matches[1]
                [void]$sb.Append("<span style='text-decoration:line-through'>$inner</span>")
                $pos += $Matches[0].Length
                continue
            }

            # 6. 斜体 *text* (先頭・末尾の空白を除外)
            if ($rest -match '^\*(?!\s)(.+?)(?<!\s)\*') {
                $inner = Convert-InlineTextSegment -Text $Matches[1]
                [void]$sb.Append("<span style='font-style:italic'>$inner</span>")
                $pos += $Matches[0].Length
                continue
            }

            # 7. 生HTMLタグの検出（警告のみ出し、文字としてはエスケープして保持）
            if ($rest -match '^</?[a-zA-Z][a-zA-Z0-9]*(\s+[^>]*)?>') {
                Write-WarnLog -Key 'html' -Message '生HTMLタグが含まれています。プレーンテキストとして転記します。'
                [void]$sb.Append((Escape-HtmlText $Matches[0]))
                $pos += $Matches[0].Length
                continue
            }

            # 8. エスケープ文字 (\*, \[, \\ など)
            if ($rest -match '^\\([\\`*_{}\[\]()#+\-.!~|])') {
                [void]$sb.Append((Escape-HtmlText $Matches[1]))
                $pos += 2
                continue
            }

            # 9. 通常文字
            [void]$sb.Append((Escape-HtmlText $Text[$pos].ToString()))
            $pos++
        }

        return $sb.ToString()
    }

    function Convert-InlineMarkdown {
        param([string]$Text)
        if ([string]::IsNullOrEmpty($Text)) { return '' }

        # インラインコード (`...`) を最優先で分離し、コード内の装飾記号が誤変換されないようにする
        $sb = New-Object System.Text.StringBuilder
        $pattern = '(`+)([^`]+?)\1'
        $lastIndex = 0

        foreach ($m in [regex]::Matches($Text, $pattern)) {
            if ($m.Index -gt $lastIndex) {
                $before = $Text.Substring($lastIndex, $m.Index - $lastIndex)
                [void]$sb.Append((Convert-InlineTextSegment -Text $before))
            }
            $codeHtml = Escape-HtmlText $m.Groups[2].Value
            [void]$sb.Append("<span style='font-family:Consolas;font-size:10.0pt;background:$($script:CodeBg)'>$codeHtml</span>")
            $lastIndex = $m.Index + $m.Length
        }

        if ($lastIndex -lt $Text.Length) {
            [void]$sb.Append((Convert-InlineTextSegment -Text $Text.Substring($lastIndex)))
        }

        return $sb.ToString()
    }

    # ==============================================================================
    # ブロックレベルMarkdownパーサー (構文木生成)
    # ==============================================================================
    function Split-TableRow {
        param([string]$Line)
        $trimmed = $Line.Trim()
        if ($trimmed.StartsWith('|')) { $trimmed = $trimmed.Substring(1) }
        if ($trimmed.EndsWith('|'))   { $trimmed = $trimmed.Substring(0, $trimmed.Length - 1) }

        # エスケープされた \| を保護して分割
        $placeholder = [string][char]0xE000
        $safe = $trimmed.Replace('\|', $placeholder)
        $cells = @($safe.Split('|') | ForEach-Object { $_.Replace($placeholder, '|').Trim() })
        return ,$cells
    }

    function Test-TableSeparator {
        param([string]$Line)
        return ($Line -match '^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)*\|?\s*$')
    }

    function Parse-MarkdownBlocks {
        param([string]$Content)

        $blocks = New-Object 'System.Collections.Generic.List[object]'
        if ([string]::IsNullOrWhiteSpace($Content)) {
            return ,$blocks
        }

        $normalized = $Content -replace "`r`n", "`n" -replace "`r", "`n"
        $lines = $normalized.Split("`n")
        $count = $lines.Length
        $i = 0

        while ($i -lt $count) {
            $line = $lines[$i]

            # 1. 空行
            if ([string]::IsNullOrWhiteSpace($line)) {
                $i++
                continue
            }

            # 2. フェンスコードブロック (``` または ~~~)
            if ($line -match '^\s*(`{3,}|~{3,})\s*(.*)$') {
                $fenceChar = $Matches[1].Substring(0, 1)
                $fenceLen  = $Matches[1].Length
                $lang      = $Matches[2].Trim()
                if ($lang -ieq 'mermaid') {
                    Write-WarnLog -Key 'mermaid' -Message 'Mermaid図が含まれています。コードブロックとして転記します。'
                }

                $codeLines = New-Object 'System.Collections.Generic.List[string]'
                $i++
                $closePattern = "^\s*$([regex]::Escape($fenceChar)){$fenceLen,}\s*$"
                while ($i -lt $count -and $lines[$i] -notmatch $closePattern) {
                    $codeLines.Add($lines[$i])
                    $i++
                }
                if ($i -lt $count) { $i++ } # 閉じフェンスをスキップ

                $blocks.Add([pscustomobject]@{
                    Type  = 'CodeBlock'
                    Lang  = $lang
                    Lines = $codeLines.ToArray()
                })
                continue
            }

            # 3. LaTeX数式ブロック ($$ ... $$) -> 非対応警告＋テキスト化
            if ($line -match '^\s*\$\$') {
                Write-WarnLog -Key 'latex' -Message 'LaTeX数式が含まれています。プレーンテキストとして転記します。'
                $mathLines = New-Object 'System.Collections.Generic.List[string]'
                $mathLines.Add($line)
                $i++
                if ($line -notmatch '^\s*\$\$.+\$\$\s*$') {
                    while ($i -lt $count) {
                        $mathLines.Add($lines[$i])
                        if ($lines[$i] -match '\$\$\s*$') { $i++; break }
                        $i++
                    }
                }
                $blocks.Add([pscustomobject]@{
                    Type = 'Paragraph'
                    Text = ($mathLines -join "`n")
                })
                continue
            }

            # 4. 見出し (# ～ ######)
            if ($line -match '^\s*(#{1,6})\s+(.+?)\s*#*\s*$') {
                $blocks.Add([pscustomobject]@{
                    Type  = 'Heading'
                    Level = $Matches[1].Length
                    Text  = $Matches[2].Trim()
                })
                $i++
                continue
            }

            # 5. 区切り線 (---, ***, ___)
            if ($line -match '^\s*([-*_])\s*\1\s*\1[\s\1]*$') {
                $blocks.Add([pscustomobject]@{ Type = 'HorizontalRule' })
                $i++
                continue
            }

            # 6. 表 (ヘッダー行 + 区切り行)
            if ($line.Contains('|') -and ($i + 1) -lt $count -and (Test-TableSeparator -Line $lines[$i + 1])) {
                $headers = Split-TableRow -Line $line
                $colCount = $headers.Length
                $rows = New-Object 'System.Collections.Generic.List[object]'
                $i += 2

                while ($i -lt $count -and -not [string]::IsNullOrWhiteSpace($lines[$i]) -and $lines[$i].Contains('|')) {
                    $rowCells = Split-TableRow -Line $lines[$i]
                    # 列数をヘッダーに合わせる
                    $adjusted = New-Object string[] $colCount
                    for ($c = 0; $c -lt $colCount; $c++) {
                        if ($c -lt $rowCells.Length) { $adjusted[$c] = $rowCells[$c] } else { $adjusted[$c] = '' }
                    }
                    $rows.Add($adjusted)
                    $i++
                }

                $blocks.Add([pscustomobject]@{
                    Type    = 'Table'
                    Headers = $headers
                    Rows    = $rows.ToArray()
                })
                continue
            }

            # 7. 引用 (> ...)
            if ($line -match '^\s*(>+)\s?(.*)$') {
                $quoteItems = New-Object 'System.Collections.Generic.List[object]'
                while ($i -lt $count -and $lines[$i] -match '^\s*(>+)\s?(.*)$') {
                    $quoteItems.Add([pscustomobject]@{
                        Depth = $Matches[1].Length
                        Text  = $Matches[2]
                    })
                    $i++
                }
                $blocks.Add([pscustomobject]@{
                    Type  = 'Blockquote'
                    Items = $quoteItems.ToArray()
                })
                continue
            }

            # 8. 箇条書き / 番号付きリスト
            if ($line -match '^(\s*)([-*+]|\d+\.)\s+(.+)$') {
                $listItems = New-Object 'System.Collections.Generic.List[object]'
                while ($i -lt $count -and $lines[$i] -match '^(\s*)([-*+]|\d+\.)\s+(.+)$') {
                    $indentStr = $Matches[1].Replace("`t", '    ')
                    $marker    = $Matches[2]
                    $itemText  = $Matches[3].Trim()
                    $isOrdered = ($marker -match '^\d+\.$')

                    $listItems.Add([pscustomobject]@{
                        Indent    = $indentStr.Length
                        IsOrdered = $isOrdered
                        Marker    = $marker
                        Text      = $itemText
                    })
                    $i++
                }
                $blocks.Add([pscustomobject]@{
                    Type  = 'List'
                    Items = $listItems.ToArray()
                })
                continue
            }

            # 9. 通常段落（次のブロック開始まで結合）
            $paraLines = New-Object 'System.Collections.Generic.List[string]'
            while ($i -lt $count) {
                $curr = $lines[$i]
                if ([string]::IsNullOrWhiteSpace($curr)) { break }
                if ($curr -match '^\s*(`{3,}|~{3,})') { break }
                if ($curr -match '^\s*#{1,6}\s+') { break }
                if ($curr -match '^\s*([-*_])\s*\1\s*\1[\s\1]*$') { break }
                if ($curr -match '^\s*>+') { break }
                if ($curr -match '^\s*([-*+]|\d+\.)\s+') { break }
                if ($curr.Contains('|') -and ($i + 1) -lt $count -and (Test-TableSeparator -Line $lines[$i + 1])) { break }

                $paraLines.Add($curr.TrimEnd())
                $i++
            }

            if ($paraLines.Count -gt 0) {
                $blocks.Add([pscustomobject]@{
                    Type = 'Paragraph'
                    Text = ($paraLines -join "`n")
                })
            }
        }

        return ,$blocks
    }

    # ==============================================================================
    # OneNote XML ジェネレーター（階層インデント対応）
    # ==============================================================================
    function New-OutlineNode {
        param(
            [string]$OpenTag,
            [string]$InnerXml = '',
            [bool]$CanHaveChildren = $false
        )
        return [pscustomobject]@{
            OpenTag         = $OpenTag
            InnerXml        = $InnerXml
            CanHaveChildren = $CanHaveChildren
            Children        = (New-Object 'System.Collections.Generic.List[object]')
        }
    }

    function Add-OutlineNodeAtIndent {
        param(
            [System.Collections.Generic.List[object]]$RootChildren,
            [object]$Node,
            [int]$IndentLevel
        )
        $currentList = $RootChildren
        for ($d = 0; $d -lt $IndentLevel; $d++) {
            if ($currentList.Count -gt 0 -and $currentList[$currentList.Count - 1].CanHaveChildren) {
                $currentList = $currentList[$currentList.Count - 1].Children
            } else {
                $wrapper = New-OutlineNode -OpenTag '<one:OE>' -InnerXml '' -CanHaveChildren $true
                $currentList.Add($wrapper)
                $currentList = $wrapper.Children
            }
        }
        $currentList.Add($Node)
    }

    function Render-OutlineNodes {
        param([System.Collections.Generic.List[object]]$Nodes)
        $sb = New-Object System.Text.StringBuilder
        foreach ($n in $Nodes) {
            [void]$sb.Append($n.OpenTag)
            if (-not [string]::IsNullOrEmpty($n.InnerXml)) {
                [void]$sb.Append($n.InnerXml)
            }
            if ($n.Children.Count -gt 0) {
                [void]$sb.Append('<one:OEChildren>')
                [void]$sb.Append((Render-OutlineNodes -Nodes $n.Children))
                [void]$sb.Append('</one:OEChildren>')
            }
            [void]$sb.Append('</one:OE>')
        }
        return $sb.ToString()
    }

    function Build-ListOutlineNodes {
        param([object[]]$Items)

        # インデント幅から階層ツリーを構築
        $rootChildren = New-Object 'System.Collections.Generic.List[object]'
        $stack = New-Object 'System.Collections.Generic.List[object]'

        foreach ($item in $Items) {
            $node = [pscustomobject]@{
                Indent    = $item.Indent
                IsOrdered = $item.IsOrdered
                Marker    = $item.Marker
                Text      = $item.Text
                Children  = New-Object 'System.Collections.Generic.List[object]'
            }

            while ($stack.Count -gt 0 -and $stack[$stack.Count - 1].Indent -ge $node.Indent) {
                $stack.RemoveAt($stack.Count - 1)
            }

            if ($stack.Count -eq 0) {
                $rootChildren.Add($node)
            } else {
                $stack[$stack.Count - 1].Children.Add($node)
            }
            $stack.Add($node)
        }

        function Convert-ListNodesToOutlineNodes {
            param([System.Collections.Generic.List[object]]$Nodes)
            $result = New-Object 'System.Collections.Generic.List[object]'
            $orderIdx = 1
            foreach ($n in $Nodes) {
                $html = Convert-InlineMarkdown -Text $n.Text
                if ($n.IsOrdered) {
                    $numText = "$orderIdx."
                    $listTag = "<one:List><one:Number numberSequence=""0"" numberFormat=""##."" fontSize=""11.0"" text=""$numText"" /></one:List>"
                    $orderIdx++
                } else {
                    $orderIdx = 1
                    $listTag = '<one:List><one:Bullet bullet="2" fontSize="11.0" /></one:List>'
                }
                $inner = "$listTag<one:T><![CDATA[$html]]></one:T>"
                $outlineNode = New-OutlineNode -OpenTag '<one:OE style="font-size:11.0pt">' -InnerXml $inner -CanHaveChildren $false
                if ($n.Children.Count -gt 0) {
                    $childNodes = Convert-ListNodesToOutlineNodes -Nodes $n.Children
                    foreach ($cn in $childNodes) {
                        $outlineNode.Children.Add($cn)
                    }
                }
                $result.Add($outlineNode)
            }
            return ,$result
        }

        return ,(Convert-ListNodesToOutlineNodes -Nodes $rootChildren)
    }

    function Build-TableInnerXml {
        param([object]$Block)

        $headers  = $Block.Headers
        $rows     = $Block.Rows
        $colCount = $headers.Length

        # 各列の推奨幅を算出 (pt)
        $colWidths = New-Object double[] $colCount
        for ($c = 0; $c -lt $colCount; $c++) {
            $maxW = Get-DisplayWidth -Text $headers[$c]
            foreach ($r in $rows) {
                $w = Get-DisplayWidth -Text $r[$c]
                if ($w -gt $maxW) { $maxW = $w }
            }
            # 1文字約6.5pt + 余白24pt、最小65pt・最大260ptに収める
            $pt = [Math]::Max(65.0, [Math]::Min(260.0, ($maxW * 6.5) + 24.0))
            $colWidths[$c] = [Math]::Round($pt, 1)
        }

        # 表全体の幅が広すぎる場合はスケーリング（上限600pt）
        $totalWidth = 0.0
        foreach ($w in $colWidths) { $totalWidth += $w }
        if ($totalWidth -gt 600.0) {
            $ratio = 600.0 / $totalWidth
            for ($c = 0; $c -lt $colCount; $c++) {
                $colWidths[$c] = [Math]::Round([Math]::Max(55.0, $colWidths[$c] * $ratio), 1)
            }
        }

        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('<one:Table bordersVisible="true" hasHeaderRow="true">')

        # 列定義
        [void]$sb.Append('<one:Columns>')
        for ($c = 0; $c -lt $colCount; $c++) {
            [void]$sb.Append("<one:Column index=""$c"" width=""$($colWidths[$c])"" isLocked=""true"" />")
        }
        [void]$sb.Append('</one:Columns>')

        # ヘッダー行
        [void]$sb.Append('<one:Row>')
        for ($c = 0; $c -lt $colCount; $c++) {
            $cellHtml = Convert-InlineMarkdown -Text $headers[$c]
            [void]$sb.Append("<one:Cell shadingColor=""$($script:TableHeaderBg)""><one:OEChildren><one:OE style=""font-size:11.0pt;font-weight:bold""><one:T><![CDATA[$cellHtml]]></one:T></one:OE></one:OEChildren></one:Cell>")
        }
        [void]$sb.Append('</one:Row>')

        # データ行
        foreach ($r in $rows) {
            [void]$sb.Append('<one:Row>')
            for ($c = 0; $c -lt $colCount; $c++) {
                $cellHtml = Convert-InlineMarkdown -Text $r[$c]
                [void]$sb.Append("<one:Cell><one:OEChildren><one:OE style=""font-size:11.0pt""><one:T><![CDATA[$cellHtml]]></one:T></one:OE></one:OEChildren></one:Cell>")
            }
            [void]$sb.Append('</one:Row>')
        }

        [void]$sb.Append('</one:Table>')
        return $sb.ToString()
    }

    function Build-CodeBlockInnerXml {
        param(
            [object]$Block,
            [int]$IndentLevel = 0
        )

        $boxWidth = [Math]::Round([Math]::Max(340.0, 540.0 - ($IndentLevel * 24.0)), 1)

        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('<one:Table bordersVisible="true" hasHeaderRow="false">')
        [void]$sb.Append("<one:Columns><one:Column index=""0"" width=""$boxWidth"" isLocked=""true"" /></one:Columns>")
        [void]$sb.Append("<one:Row><one:Cell shadingColor=""$($script:CodeBg)""><one:OEChildren>")

        if ($Block.Lines.Length -eq 0) {
            [void]$sb.Append('<one:OE style="font-family:Consolas;font-size:10.0pt"><one:T><![CDATA[ ]]></one:T></one:OE>')
        } else {
            foreach ($codeLine in $Block.Lines) {
                # タブを4スペース化し、先頭・連続スペースを &nbsp; で維持
                $expanded = $codeLine.Replace("`t", '    ')
                $escaped  = Escape-HtmlText $expanded
                $escaped  = [regex]::Replace($escaped, '^( +)', { param($m) '&nbsp;' * $m.Groups[1].Value.Length })
                $escaped  = $escaped.Replace('  ', '&nbsp; ')
                if ([string]::IsNullOrEmpty($escaped)) { $escaped = '&nbsp;' }
                [void]$sb.Append("<one:OE style=""font-family:Consolas;font-size:10.0pt""><one:T><![CDATA[$escaped]]></one:T></one:OE>")
            }
        }

        [void]$sb.Append('</one:OEChildren></one:Cell></one:Row></one:Table>')
        return $sb.ToString()
    }

    function Build-OneNotePageXml {
        param(
            [string]$PageIdPlaceholder,
            [string]$PageTitle,
            [System.Collections.Generic.List[object]]$Blocks
        )

        $headingSpecs = @{
            1 = @{ Size = '20.0pt'; Color = $script:HeadingColor; Before = '12.0'; After = '6.0' }
            2 = @{ Size = '17.0pt'; Color = $script:HeadingColor; Before = '10.0'; After = '4.0' }
            3 = @{ Size = '15.0pt'; Color = $script:HeadingColor; Before = '8.0';  After = '4.0' }
            4 = @{ Size = '13.0pt'; Color = '';                   Before = '6.0';  After = '3.0' }
            5 = @{ Size = '12.0pt'; Color = '';                   Before = '6.0';  After = '2.0' }
            6 = @{ Size = '11.0pt'; Color = '';                   Before = '4.0';  After = '2.0' }
        }

        $titleHtml = Escape-HtmlText $PageTitle
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append("<?xml version=""1.0"" encoding=""utf-8""?>")
        [void]$sb.Append("<one:Page xmlns:one=""$($script:OneNoteNs)"" ID=""$(Escape-XmlAttr $PageIdPlaceholder)"">")
        [void]$sb.Append("<one:Title><one:OE><one:T><![CDATA[$titleHtml]]></one:T></one:OE></one:Title>")

        # 空ファイル(T014)の場合はタイトルのみのページとする
        if ($Blocks.Count -gt 0) {
            $rootChildren  = New-Object 'System.Collections.Generic.List[object]'
            $currentIndent = 0

            foreach ($blk in $Blocks) {
                switch ($blk.Type) {
                    'Heading' {
                        # 見出し1=インデント0, 見出し2=1, 見出し3=2, ..., 見出し6=5
                        $currentIndent = $blk.Level - 1
                        $spec = $headingSpecs[$blk.Level]
                        $style = "font-size:$($spec.Size);font-weight:bold"
                        if ($spec.Color) { $style += ";color:$($spec.Color)" }
                        $html = Convert-InlineMarkdown -Text $blk.Text
                        $node = New-OutlineNode -OpenTag "<one:OE spaceBefore=""$($spec.Before)"" spaceAfter=""$($spec.After)"" style=""$style"">" -InnerXml "<one:T><![CDATA[$html]]></one:T>" -CanHaveChildren $true
                        Add-OutlineNodeAtIndent -RootChildren $rootChildren -Node $node -IndentLevel $currentIndent
                    }
                    'Paragraph' {
                        $paraLines = $blk.Text.Split("`n")
                        $converted = ($paraLines | ForEach-Object { Convert-InlineMarkdown -Text $_ }) -join '<br/>'
                        $node = New-OutlineNode -OpenTag '<one:OE spaceAfter="6.0" style="font-size:11.0pt">' -InnerXml "<one:T><![CDATA[$converted]]></one:T>" -CanHaveChildren $false
                        Add-OutlineNodeAtIndent -RootChildren $rootChildren -Node $node -IndentLevel $currentIndent
                    }
                    'List' {
                        # 箇条書き・番号付きリストは現在の見出し階層からさらに1つインデントを下げる
                        $listIndent = $currentIndent + 1
                        $listNodes  = Build-ListOutlineNodes -Items $blk.Items
                        foreach ($ln in $listNodes) {
                            Add-OutlineNodeAtIndent -RootChildren $rootChildren -Node $ln -IndentLevel $listIndent
                        }
                    }
                    'Table' {
                        $tableInner = Build-TableInnerXml -Block $blk
                        $node = New-OutlineNode -OpenTag '<one:OE spaceBefore="4.0" spaceAfter="8.0">' -InnerXml $tableInner -CanHaveChildren $false
                        Add-OutlineNodeAtIndent -RootChildren $rootChildren -Node $node -IndentLevel $currentIndent
                    }
                    'CodeBlock' {
                        $codeInner = Build-CodeBlockInnerXml -Block $blk -IndentLevel $currentIndent
                        $node = New-OutlineNode -OpenTag '<one:OE spaceBefore="4.0" spaceAfter="8.0">' -InnerXml $codeInner -CanHaveChildren $false
                        Add-OutlineNodeAtIndent -RootChildren $rootChildren -Node $node -IndentLevel $currentIndent
                    }
                    'Blockquote' {
                        foreach ($q in $blk.Items) {
                            $prefix = ('│ ' * $q.Depth)
                            $html   = (Escape-HtmlText $prefix) + (Convert-InlineMarkdown -Text $q.Text)
                            $node = New-OutlineNode -OpenTag "<one:OE spaceAfter=""3.0"" style=""font-size:11.0pt;color:$($script:QuoteColor)"">" -InnerXml "<one:T><![CDATA[$html]]></one:T>" -CanHaveChildren $false
                            Add-OutlineNodeAtIndent -RootChildren $rootChildren -Node $node -IndentLevel $currentIndent
                        }
                    }
                    'HorizontalRule' {
                        $hr = '─' * 55
                        $node = New-OutlineNode -OpenTag "<one:OE spaceBefore=""4.0"" spaceAfter=""4.0"" style=""font-size:10.0pt;color:$($script:HrColor)"">" -InnerXml "<one:T><![CDATA[$hr]]></one:T>" -CanHaveChildren $false
                        Add-OutlineNodeAtIndent -RootChildren $rootChildren -Node $node -IndentLevel $currentIndent
                    }
                }
            }

            [void]$sb.Append('<one:Outline>')
            [void]$sb.Append('<one:Position x="36.0" y="86.4" z="0" />')
            [void]$sb.Append('<one:Size width="576.0" height="100.0" />')
            [void]$sb.Append('<one:OEChildren>')
            [void]$sb.Append((Render-OutlineNodes -Nodes $rootChildren))
            [void]$sb.Append('</one:OEChildren>')
            [void]$sb.Append('</one:Outline>')
        }

        [void]$sb.Append('</one:Page>')
        return $sb.ToString()
    }
}

process {
    # パイプラインから FileInfo / FileSystemInfo が渡された場合は確実に FullName を採用する
    if ($null -ne $PSItem -and $PSItem -is [System.IO.FileSystemInfo]) {
        $script:PipelinePaths.Add($PSItem.FullName)
    } elseif (-not [string]::IsNullOrEmpty($Path)) {
        $script:PipelinePaths.Add($Path)
    } elseif ($null -ne $PSItem) {
        $script:PipelinePaths.Add($PSItem.ToString())
    }
}

end {
    # ==============================================================================
    # メイン処理
    # ==============================================================================

    # 1. 引数検証
    if ($script:PipelinePaths.Count -eq 0) {
        Exit-WithError -Code 'E001' -Message '引数 -Path が指定されていないか、パイプラインからファイルが渡されませんでした。'
    }
    if ($script:PipelinePaths.Count -gt 1) {
        Exit-WithError -Code 'E001' -Message '複数ファイルの一括転記は非対応です。Select-Object -First 1 等で1ファイルに絞って指定してください。' -Details @{
            Count = $script:PipelinePaths.Count
            Files = ($script:PipelinePaths -join ', ')
        }
    }

    $targetPath = $script:PipelinePaths[0]

    if ([string]::IsNullOrWhiteSpace($targetPath)) {
        Exit-WithError -Code 'E001' -Message '引数 -Path が指定されていません。'
    }
    if ([string]::IsNullOrWhiteSpace($NotebookName)) {
        Exit-WithError -Code 'E002' -Message '引数 -NotebookName が指定されていません。'
    }
    if (-not (Test-Path -LiteralPath $targetPath -PathType Leaf)) {
        Exit-WithError -Code 'E003' -Message '指定されたファイルが存在しません。' -Details @{ Path = $targetPath }
    }

    $resolvedPath = (Resolve-Path -LiteralPath $targetPath).ProviderPath
    $extension    = [System.IO.Path]::GetExtension($resolvedPath)
    if ($extension -ine '.md') {
        Exit-WithError -Code 'E004' -Message '指定されたファイルの拡張子が .md ではありません。' -Details @{ Path = $resolvedPath }
    }

    $pageName = [System.IO.Path]::GetFileNameWithoutExtension($resolvedPath)
    if ([string]::IsNullOrWhiteSpace($pageName)) {
        Exit-WithError -Code 'E001' -Message 'ファイル名から有効なページ名を生成できません。' -Details @{ Path = $resolvedPath }
    }

    # 2. ファイル読込 (UTF-8)
    try {
        $markdownContent = [System.IO.File]::ReadAllText($resolvedPath, [System.Text.Encoding]::UTF8)
        Write-InfoLog 'Markdownファイルを読み込みました。'
    } catch {
        Exit-WithError -Code 'E005' -Message "Markdownファイルの読み込みに失敗しました: $($_.Exception.Message)" -Details @{ Path = $resolvedPath }
    }

    # 3. Markdown解析（ページ作成前に完了させる）
    try {
        $blocks = Parse-MarkdownBlocks -Content $markdownContent
    } catch {
        Exit-WithError -Code 'E011' -Message "Markdownの解析に失敗しました: $($_.Exception.Message)" -Details @{ Path = $resolvedPath }
    }

    # 4. XML生成および構文検証（ページ作成前に完了させる）
    $pageIdPlaceholder = '__ONENOTE_PAGE_ID_PLACEHOLDER__'
    try {
        $templateXml = Build-OneNotePageXml -PageIdPlaceholder $pageIdPlaceholder -PageTitle $pageName -Blocks $blocks
        $xmlCheck = New-Object System.Xml.XmlDocument
        $xmlCheck.LoadXml($templateXml)
    } catch {
        Exit-WithError -Code 'E012' -Message "OneNote用XMLの生成または構文検証に失敗しました: $($_.Exception.Message)"
    }

    # 5. OneNote COM接続・階層取得・登録
    $oneNote       = $null
    $createdPageId = $null

    try {
        try {
            $oneNote = New-Object -ComObject OneNote.Application
        } catch {
            Exit-WithError -Code 'E006' -Message "OneNote COMオブジェクトへの接続に失敗しました。OneNoteデスクトップアプリが起動・インストールされているか確認してください。詳細: $($_.Exception.Message)"
        }

        # 階層情報取得 (hsPages = 4)
        $hierarchyXmlStr = ''
        try {
            $oneNote.GetHierarchy('', 4, [ref]$hierarchyXmlStr)
            [xml]$hierarchyXml = $hierarchyXmlStr
        } catch {
            Exit-WithError -Code 'E006' -Message "OneNoteの階層情報取得に失敗しました: $($_.Exception.Message)"
        }

        $nsMgr = New-Object System.Xml.XmlNamespaceManager($hierarchyXml.NameTable)
        $nsMgr.AddNamespace('one', $script:OneNoteNs)

        # 6. ノートブック検索（ワイルドカード対応・複数一致はエラー）
        $allNotebooks = @($hierarchyXml.SelectNodes('//one:Notebook', $nsMgr))
        $matchedNotebooks = @($allNotebooks | Where-Object { $_.name -like $NotebookName })

        if ($matchedNotebooks.Count -eq 0) {
            Exit-WithError -Code 'E007' -Message '指定されたノートブックが見つかりません。OneNote上で開かれているか確認してください。' -Details @{ Notebook = $NotebookName }
        }
        if ($matchedNotebooks.Count -gt 1) {
            $names = ($matchedNotebooks | ForEach-Object { $_.name }) -join ', '
            Exit-WithError -Code 'E007' -Message '指定条件に一致するノートブックが複数存在します。一意になるよう指定してください。' -Details @{
                Query   = $NotebookName
                Matched = $names
            }
        }

        $targetNotebook     = $matchedNotebooks[0]
        $actualNotebookName = $targetNotebook.name
        Write-InfoLog "ノートブック「$actualNotebookName」を検出しました。"

        # 7. セクション検索（指定ノートブック直下の「md」のみ完全一致・ごみ箱除外）
        $directSections = @($targetNotebook.SelectNodes('./one:Section', $nsMgr) | Where-Object {
            $_.GetAttribute('isInRecycleBin') -ne 'true' -and $_.name -ceq $script:TargetSection
        })

        if ($directSections.Count -eq 0) {
            Exit-WithError -Code 'E008' -Message "セクション「$($script:TargetSection)」が存在しません。" -Details @{
                Notebook = $actualNotebookName
                Section  = $script:TargetSection
            }
        }
        if ($directSections.Count -gt 1) {
            Exit-WithError -Code 'E009' -Message "セクション「$($script:TargetSection)」が複数存在します。" -Details @{
                Notebook = $actualNotebookName
                Section  = $script:TargetSection
            }
        }

        $targetSectionNode = $directSections[0]
        $sectionId         = $targetSectionNode.ID
        Write-InfoLog "セクション「$($script:TargetSection)」を検出しました。"

        # 8. 同名ページ重複確認（ごみ箱除外）
        $existingPages = @($targetSectionNode.SelectNodes('./one:Page', $nsMgr) | Where-Object {
            $_.GetAttribute('isInRecycleBin') -ne 'true' -and $_.name -eq $pageName
        })

        if ($existingPages.Count -ge 1) {
            Exit-WithError -Code 'E010' -Message '同名ページが存在します。' -Details @{
                Notebook = $actualNotebookName
                Section  = $script:TargetSection
                Page     = $pageName
            }
        }

        # 9. ページ作成 (npsDefault = 0)
        $newPageId = ''
        try {
            $oneNote.CreateNewPage($sectionId, [ref]$newPageId, 0)
            $createdPageId = $newPageId
        } catch {
            Exit-WithError -Code 'E013' -Message "新規ページの作成に失敗しました: $($_.Exception.Message)" -Details @{
                Notebook = $actualNotebookName
                Section  = $script:TargetSection
                Page     = $pageName
            }
        }

        # 10. コンテンツ登録
        try {
            $finalXml = $templateXml.Replace($pageIdPlaceholder, (Escape-XmlAttr $createdPageId))
            $oneNote.UpdatePageContent($finalXml)
        } catch {
            $updateErr = $_.Exception.Message
            # ロールバック
            try {
                $oneNote.DeleteHierarchy($createdPageId)
                $createdPageId = $null
            } catch {
                Write-Host "[ERROR][ROLLBACK] 作成ページの削除（ロールバック）に失敗しました。" -ForegroundColor Red
                Write-Host "PageID   : $createdPageId" -ForegroundColor Red
                Write-Host "Reason   : $($_.Exception.Message)" -ForegroundColor Red
            }
            Exit-WithError -Code 'E014' -Message "ページコンテンツの登録に失敗しました: $updateErr" -Details @{
                Notebook = $actualNotebookName
                Section  = $script:TargetSection
                Page     = $pageName
            }
        }

        # 11. 登録結果確認 (piBasic = 0)
        try {
            $verifyXmlStr = ''
            $oneNote.GetPageContent($createdPageId, [ref]$verifyXmlStr, 0)
            [xml]$verifyDoc = $verifyXmlStr

            $vNsMgr = New-Object System.Xml.XmlNamespaceManager($verifyDoc.NameTable)
            $vNsMgr.AddNamespace('one', $script:OneNoteNs)

            $verifiedTitleNode = $verifyDoc.SelectSingleNode('//one:Title/one:OE/one:T', $vNsMgr)
            if ($null -eq $verifiedTitleNode -or $verifiedTitleNode.InnerText -ne $pageName) {
                throw '登録されたページタイトルが一致しません。'
            }
            if ($blocks.Count -gt 0) {
                $verifiedOutline = $verifyDoc.SelectSingleNode('//one:Outline', $vNsMgr)
                if ($null -eq $verifiedOutline) {
                    throw '登録されたページ本文（Outline）が見つかりません。'
                }
            }
        } catch {
            $verifyErr = $_.Exception.Message
            # ロールバック
            try {
                $oneNote.DeleteHierarchy($createdPageId)
                $createdPageId = $null
            } catch {
                Write-Host "[ERROR][ROLLBACK] 検証失敗後のロールバックに失敗しました。" -ForegroundColor Red
                Write-Host "PageID   : $createdPageId" -ForegroundColor Red
                Write-Host "Reason   : $($_.Exception.Message)" -ForegroundColor Red
            }
            Exit-WithError -Code 'E015' -Message "登録結果の検証に失敗しました: $verifyErr" -Details @{
                Notebook = $actualNotebookName
                Section  = $script:TargetSection
                Page     = $pageName
            }
        }

        Write-InfoLog "ページ「$pageName」を作成しました。"
        Write-SuccessLog '転記が完了しました。'
        exit 0
    }
    finally {
        if ($null -ne $oneNote) {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($oneNote)
        }
    }
}
