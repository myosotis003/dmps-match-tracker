@echo off
setlocal
set "DMPS_TRACKER_SCRIPT=%~f0"
set "DMPS_TRACKER_ARGS=%*"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$path=$env:DMPS_TRACKER_SCRIPT; $raw=Get-Content -Raw -Encoding UTF8 -LiteralPath $path; $marker='### POWERSHELL ###'; $index=$raw.LastIndexOf($marker); if ($index -lt 0) { throw 'PowerShell payload not found.' }; $code=$raw.Substring($index + $marker.Length); Invoke-Expression $code"
exit /b %ERRORLEVEL%
### POWERSHELL ###

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:AppName = "DMPS Match Tracker"
$script:StateDir = Join-Path $env:APPDATA "DMPSMatchTracker"
$script:StateFile = Join-Path $script:StateDir "state.json"
$script:State = $null
$script:Controls = @{}
$script:DeckButtons = @()

$script:Text = @{
    ko = @{
        app_title = "전적 기록기"
        language = "언어"
        today = "오늘"
        win_rate = "승률"
        total = "전체"
        entry_title = "수동 기록"
        win = "승"
        loss = "패"
        my_deck = "내 덱"
        no_my_deck_button = "내 덱 미선택"
        my_deck_buttons = "내 덱 선택"
        clear_my_decks = "내 덱 초기화"
        opponent_deck = "상대 덱"
        no_deck_button = "상대 덱 미선택"
        opponent_deck_buttons = "상대 덱 선택"
        deck_placeholder = "예: 사무라이, 아폴로누스"
        add_deck = "추가"
        clear_decks = "상대 덱 초기화"
        history_title = "기록"
        export_csv = "CSV 저장"
        delete_selected = "선택 삭제"
        clear_records = "모두 삭제"
        time = "시간"
        result = "결과"
        format = "포맷"
        turns = "턴"
        manual_format = "포맷"
        manual_turns = "턴 수"
        casual_format = "솔로/캐주얼"
        empty_deck = "미입력"
        confirm_clear_records = "모든 기록을 삭제할까요?"
        confirm_clear_decks = "등록한 덱 버튼을 모두 삭제할까요?"
        csv_saved = "CSV 파일을 저장했습니다."
        csv_error = "CSV 저장에 실패했습니다."
    }
    ja = @{
        app_title = "戦績レコーダー"
        language = "言語"
        today = "今日"
        win_rate = "勝率"
        total = "合計"
        entry_title = "手動記録"
        win = "勝"
        loss = "敗"
        my_deck = "自分デッキ"
        no_my_deck_button = "自分デッキ未選択"
        my_deck_buttons = "自分デッキ選択"
        clear_my_decks = "自分デッキリセット"
        opponent_deck = "相手デッキ"
        no_deck_button = "相手デッキ未選択"
        opponent_deck_buttons = "相手デッキ選択"
        deck_placeholder = "例: サムライ、アポロヌス"
        add_deck = "追加"
        clear_decks = "相手デッキリセット"
        history_title = "記録"
        export_csv = "CSV保存"
        delete_selected = "選択削除"
        clear_records = "すべて削除"
        time = "時刻"
        result = "結果"
        format = "フォーマット"
        turns = "ターン"
        manual_format = "フォーマット"
        manual_turns = "ターン数"
        casual_format = "ソロ/カジュアル"
        empty_deck = "未入力"
        confirm_clear_records = "すべての記録を削除しますか？"
        confirm_clear_decks = "登録したデッキボタンをすべて削除しますか？"
        csv_saved = "CSVファイルを保存しました。"
        csv_error = "CSV保存に失敗しました。"
    }
    en = @{
        app_title = "Match Tracker"
        language = "Language"
        today = "Today"
        win_rate = "Win rate"
        total = "Total"
        entry_title = "Manual Record"
        win = "Win"
        loss = "Loss"
        my_deck = "My deck"
        no_my_deck_button = "No my deck"
        my_deck_buttons = "My deck selection"
        clear_my_decks = "Clear my decks"
        opponent_deck = "Opponent deck"
        no_deck_button = "No opponent deck"
        opponent_deck_buttons = "Opponent deck selection"
        deck_placeholder = "e.g. Samurai, Apollonus"
        add_deck = "Add"
        clear_decks = "Clear opponent decks"
        history_title = "Records"
        export_csv = "Save CSV"
        delete_selected = "Delete selected"
        clear_records = "Delete all"
        time = "Time"
        result = "Result"
        format = "Format"
        turns = "Turns"
        manual_format = "Format"
        manual_turns = "Turns"
        casual_format = "Solo/Casual"
        empty_deck = "None"
        confirm_clear_records = "Delete all records?"
        confirm_clear_decks = "Delete all deck buttons?"
        csv_saved = "CSV saved."
        csv_error = "Could not save CSV."
    }
}

function New-DefaultState {
    [ordered]@{
        language = "ko"
        selected_result = "win"
        selected_format = ""
        manual_turns = ""
        selected_my_deck = ""
        selected_opponent_deck = ""
        my_decks = @()
        opponent_decks = @()
        records = @()
    }
}

function ConvertTo-Array($Value) {
    if ($null -eq $Value) {
        return @()
    }
    if ($Value -is [System.Array]) {
        return @($Value)
    }
    return @($Value)
}

function Load-State {
    $state = New-DefaultState
    if (Test-Path -LiteralPath $script:StateFile) {
        try {
            $saved = Get-Content -Raw -Encoding UTF8 -LiteralPath $script:StateFile | ConvertFrom-Json
            foreach ($key in @("language", "selected_result", "selected_format", "manual_turns", "selected_my_deck", "selected_opponent_deck", "my_decks", "opponent_decks", "records")) {
                if ($null -ne $saved.$key) {
                    $state[$key] = $saved.$key
                }
            }

            if ($null -ne $saved.decks -and @(ConvertTo-Array $state["opponent_decks"]).Count -eq 0) {
                $state["opponent_decks"] = @(ConvertTo-Array $saved.decks)
            }
            if ($null -ne $saved.selected_deck -and [string]::IsNullOrWhiteSpace([string]$state["selected_opponent_deck"])) {
                $state["selected_opponent_deck"] = [string]$saved.selected_deck
            }

            $state["my_decks"] = @(ConvertTo-Array $state["my_decks"])
            $state["opponent_decks"] = @(ConvertTo-Array $state["opponent_decks"])
            $state["records"] = @(ConvertTo-Array $state["records"])
        }
        catch {
            $state = New-DefaultState
        }
    }
    return $state
}

function Save-State {
    if (-not (Test-Path -LiteralPath $script:StateDir)) {
        New-Item -ItemType Directory -Path $script:StateDir -Force | Out-Null
    }
    ([pscustomobject]$script:State) | ConvertTo-Json -Depth 8 | Set-Content -Encoding UTF8 -LiteralPath $script:StateFile
}

function Get-Translation([string]$Key) {
    $language = $script:State["language"]
    if (-not $script:Text.ContainsKey($language)) {
        $language = "ko"
    }
    if ($script:Text[$language].ContainsKey($Key)) {
        return $script:Text[$language][$Key]
    }
    if ($script:Text["ko"].ContainsKey($Key)) {
        return $script:Text["ko"][$Key]
    }
    return $Key
}

function Normalize-DeckName([string]$Value) {
    return (($Value.Trim() -replace "\s+", " "))
}

function New-Record([string]$Result, [string]$Format, [string]$Turns) {
    if ([string]::IsNullOrWhiteSpace($Result)) {
        $Result = $script:State["selected_result"]
    }
    if ($null -eq $Format) {
        $Format = ""
    }
    if ($null -eq $Turns) {
        $Turns = ""
    }

    [pscustomobject]@{
        id = [guid]::NewGuid().ToString()
        created_at = (Get-Date).ToString("o")
        result = $Result
        format = $Format
        turns = $Turns
        my_deck = $script:State["selected_my_deck"]
        opponent_deck = $script:State["selected_opponent_deck"]
    }
}

function New-Label([string]$Text, [int]$X, [int]$Y, [int]$Width, [int]$Height, [System.Drawing.Font]$Font, [System.Drawing.Color]$ForeColor, [System.Drawing.Color]$BackColor) {
    $label = New-Object System.Windows.Forms.Label
    $label.Text = $Text
    $label.Location = New-Object System.Drawing.Point($X, $Y)
    $label.Size = New-Object System.Drawing.Size($Width, $Height)
    $label.Font = $Font
    $label.ForeColor = $ForeColor
    $label.BackColor = $BackColor
    $label.AutoEllipsis = $true
    return $label
}

function New-Button([string]$Text, [int]$X, [int]$Y, [int]$Width, [int]$Height) {
    $button = New-Object System.Windows.Forms.Button
    $button.Text = $Text
    $button.Location = New-Object System.Drawing.Point($X, $Y)
    $button.Size = New-Object System.Drawing.Size($Width, $Height)
    $button.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
    $button.Font = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
    return $button
}

function Set-ButtonColors($Button, [bool]$Active) {
    if ($Active) {
        $Button.BackColor = [System.Drawing.Color]::FromArgb(15, 107, 99)
        $Button.ForeColor = [System.Drawing.Color]::White
        $Button.FlatAppearance.BorderColor = $Button.BackColor
    }
    else {
        $Button.BackColor = [System.Drawing.Color]::White
        $Button.ForeColor = [System.Drawing.Color]::FromArgb(32, 36, 33)
        $Button.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(216, 221, 215)
    }
}

function Set-ResultButtonColors {
    if ($script:Controls.ContainsKey("WinButton")) {
        $script:Controls["WinButton"].BackColor = [System.Drawing.Color]::FromArgb(37, 99, 235)
        $script:Controls["WinButton"].ForeColor = [System.Drawing.Color]::White
        $script:Controls["WinButton"].FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(37, 99, 235)
    }
    if ($script:Controls.ContainsKey("LossButton")) {
        $script:Controls["LossButton"].BackColor = [System.Drawing.Color]::FromArgb(169, 61, 54)
        $script:Controls["LossButton"].ForeColor = [System.Drawing.Color]::White
        $script:Controls["LossButton"].FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(169, 61, 54)
    }
}

function Format-DisplayTime($Value) {
    return ([datetime]$Value).ToString("MM/dd HH:mm")
}

function Format-CsvTime($Value) {
    return ([datetime]$Value).ToString("yyyy-MM-dd HH:mm:ss")
}

function Format-FormatValue($Value) {
    if ([string]::IsNullOrWhiteSpace([string]$Value)) {
        return ""
    }
    if ([string]$Value -eq "Solo/Casual") {
        return Get-Translation "casual_format"
    }
    return [string]$Value
}

function Refresh-Text {
    $script:Controls["Form"].Text = "$script:AppName - $(Get-Translation "app_title")"
    foreach ($entry in $script:Controls.GetEnumerator()) {
        if ($entry.Key.StartsWith("text:")) {
            $key = $entry.Key.Substring(5)
            if ($entry.Value.Tag -is [string] -and -not [string]::IsNullOrWhiteSpace([string]$entry.Value.Tag)) {
                $key = [string]$entry.Value.Tag
            }
            $entry.Value.Text = Get-Translation $key
        }
    }
    foreach ($deckInputKey in "MyDeckInput","OpponentDeckInput") {
        if ($script:Controls.ContainsKey($deckInputKey)) {
            $placeholderProperty = $script:Controls[$deckInputKey].GetType().GetProperty("PlaceholderText")
            if ($null -ne $placeholderProperty) {
                $script:Controls[$deckInputKey].PlaceholderText = Get-Translation "deck_placeholder"
            }
        }
    }
    if ($script:Controls.ContainsKey("FormatBox")) {
        $script:Controls["FormatBox"].SelectedItem = $script:State["selected_format"]
    }
    if ($script:Controls.ContainsKey("TurnsInput")) {
        $script:Controls["TurnsInput"].Text = $script:State["manual_turns"]
    }

    $grid = $script:Controls["RecordGrid"]
    $grid.Columns[0].HeaderText = Get-Translation "time"
    $grid.Columns[1].HeaderText = Get-Translation "result"
    $grid.Columns[2].HeaderText = Get-Translation "format"
    $grid.Columns[3].HeaderText = Get-Translation "turns"
    $grid.Columns[4].HeaderText = Get-Translation "my_deck"
    $grid.Columns[5].HeaderText = Get-Translation "opponent_deck"
}

function Refresh-ResultButtons {
    Set-ResultButtonColors
}

function Refresh-DeckButtons {
    $script:DeckButtons = @()
    Refresh-DeckButtonGroup -Panel $script:Controls["MyDeckFlow"] -NoDeckKey "no_my_deck_button" -DecksKey "my_decks" -SelectedKey "selected_my_deck"
    Refresh-DeckButtonGroup -Panel $script:Controls["OpponentDeckFlow"] -NoDeckKey "no_deck_button" -DecksKey "opponent_decks" -SelectedKey "selected_opponent_deck"
}

function Refresh-DeckButtonGroup($Panel, [string]$NoDeckKey, [string]$DecksKey, [string]$SelectedKey) {
    $Panel.Controls.Clear()
    $choices = @([pscustomobject]@{ value = ""; label = Get-Translation $NoDeckKey })
    foreach ($deck in @(ConvertTo-Array $script:State[$DecksKey])) {
        $choices += [pscustomobject]@{ value = [string]$deck; label = [string]$deck }
    }
    foreach ($choice in $choices) {
        $button = New-Object System.Windows.Forms.Button
        $button.Text = $choice.label
        $button.Tag = [pscustomobject]@{ value = $choice.value; selectedKey = $SelectedKey }
        $button.Size = New-Object System.Drawing.Size(238, 36)
        $button.Margin = New-Object System.Windows.Forms.Padding(4)
        $button.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $button.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
        Set-ButtonColors $button ($script:State[$SelectedKey] -eq $choice.value)
        $button.Add_Click({
            $script:State[$this.Tag.selectedKey] = [string]$this.Tag.value
            Save-State
            Refresh-DeckButtons
        })
        [void]$Panel.Controls.Add($button)
        $script:DeckButtons += $button
    }
}

function Refresh-Stats {
    $records = @(ConvertTo-Array $script:State["records"])
    $todayKey = (Get-Date).ToString("yyyy-MM-dd")
    $todayWins = 0
    $todayLosses = 0
    $wins = 0
    foreach ($record in $records) {
        if ($record.result -eq "win") {
            $wins += 1
        }
        if (([datetime]$record.created_at).ToString("yyyy-MM-dd") -eq $todayKey) {
            if ($record.result -eq "win") {
                $todayWins += 1
            }
            elseif ($record.result -eq "loss") {
                $todayLosses += 1
            }
        }
    }

    $rate = if ($records.Count -eq 0) { 0 } else { [math]::Round(($wins / $records.Count) * 100) }
    $script:Controls["TodayValue"].Text = "$todayWins-$todayLosses"
    $script:Controls["RateValue"].Text = "$rate%"
    $script:Controls["TotalValue"].Text = [string]$records.Count
}

function Refresh-Records {
    $grid = $script:Controls["RecordGrid"]
    $grid.Rows.Clear()
    foreach ($record in @(ConvertTo-Array $script:State["records"])) {
        $myDeckLabel = if ([string]::IsNullOrWhiteSpace([string]$record.my_deck)) { Get-Translation "empty_deck" } else { [string]$record.my_deck }
        $opponentDeck = if ([string]::IsNullOrWhiteSpace([string]$record.opponent_deck)) { [string]$record.deck } else { [string]$record.opponent_deck }
        $opponentDeckLabel = if ([string]::IsNullOrWhiteSpace($opponentDeck)) { Get-Translation "empty_deck" } else { $opponentDeck }
        $formatLabel = Format-FormatValue $record.format
        $turnLabel = if ([string]::IsNullOrWhiteSpace([string]$record.turns)) { "" } else { [string]$record.turns }
        $rowIndex = $grid.Rows.Add(
            (Format-DisplayTime $record.created_at),
            (Get-Translation $record.result),
            $formatLabel,
            $turnLabel,
            $myDeckLabel,
            $opponentDeckLabel
        )
        $grid.Rows[$rowIndex].Tag = $record.id
    }
}

function Refresh-All {
    Refresh-Text
    Refresh-ResultButtons
    Refresh-DeckButtons
    Refresh-Stats
    Refresh-Records
}

function Set-Result([string]$Result) {
    $script:State["selected_result"] = $Result
    Save-State
    Refresh-ResultButtons
}

function Add-DeckName([string]$Kind) {
    if ($Kind -eq "my") {
        $inputKey = "MyDeckInput"
        $decksKey = "my_decks"
        $selectedKey = "selected_my_deck"
    }
    else {
        $inputKey = "OpponentDeckInput"
        $decksKey = "opponent_decks"
        $selectedKey = "selected_opponent_deck"
    }

    $deck = Normalize-DeckName $script:Controls[$inputKey].Text
    if ([string]::IsNullOrWhiteSpace($deck)) {
        return
    }

    $exists = $false
    foreach ($item in @(ConvertTo-Array $script:State[$decksKey])) {
        if ([string]::Equals([string]$item, $deck, [System.StringComparison]::OrdinalIgnoreCase)) {
            $exists = $true
            break
        }
    }
    if (-not $exists) {
        $script:State[$decksKey] = @($deck) + @(ConvertTo-Array $script:State[$decksKey])
    }
    $script:State[$selectedKey] = $deck
    $script:Controls[$inputKey].Text = ""
    Save-State
    Refresh-DeckButtons
}

function Add-Record([string]$Result) {
    if (-not [string]::IsNullOrWhiteSpace($Result)) {
        $script:State["selected_result"] = $Result
    }
    if ($script:Controls.ContainsKey("FormatBox") -and $null -ne $script:Controls["FormatBox"].SelectedItem) {
        $script:State["selected_format"] = [string]$script:Controls["FormatBox"].SelectedItem
    }
    if ($script:Controls.ContainsKey("TurnsInput")) {
        $script:State["manual_turns"] = ($script:Controls["TurnsInput"].Text -replace "[^\d]", "")
    }

    $record = New-Record -Result $script:State["selected_result"] -Format $script:State["selected_format"] -Turns $script:State["manual_turns"]
    $script:State["records"] = @($record) + @(ConvertTo-Array $script:State["records"])
    $script:State["manual_turns"] = ""
    if ($script:Controls.ContainsKey("TurnsInput")) {
        $script:Controls["TurnsInput"].Text = ""
    }
    Save-State
    Refresh-ResultButtons
    Refresh-Stats
    Refresh-Records
}

function Delete-SelectedRecord {
    $grid = $script:Controls["RecordGrid"]
    if ($grid.SelectedRows.Count -eq 0) {
        return
    }
    $recordId = [string]$grid.SelectedRows[0].Tag
    $script:State["records"] = @(ConvertTo-Array $script:State["records"] | Where-Object { $_.id -ne $recordId })
    Save-State
    Refresh-Stats
    Refresh-Records
}

function Clear-Records {
    if (@(ConvertTo-Array $script:State["records"]).Count -eq 0) {
        return
    }
    $answer = [System.Windows.Forms.MessageBox]::Show((Get-Translation "confirm_clear_records"), $script:AppName, "YesNo", "Question")
    if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) {
        return
    }
    $script:State["records"] = @()
    Save-State
    Refresh-Stats
    Refresh-Records
}

function Clear-MyDecks {
    Clear-DeckGroup -DecksKey "my_decks" -SelectedKey "selected_my_deck"
}

function Clear-Decks {
    Clear-DeckGroup -DecksKey "opponent_decks" -SelectedKey "selected_opponent_deck"
}

function Clear-DeckGroup([string]$DecksKey, [string]$SelectedKey) {
    if (@(ConvertTo-Array $script:State[$DecksKey]).Count -eq 0) {
        return
    }
    $answer = [System.Windows.Forms.MessageBox]::Show((Get-Translation "confirm_clear_decks"), $script:AppName, "YesNo", "Question")
    if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) {
        return
    }
    $script:State[$DecksKey] = @()
    $script:State[$SelectedKey] = ""
    Save-State
    Refresh-DeckButtons
}

function Escape-CsvValue([string]$Value) {
    if ($Value -match "[`",`r`n]") {
        return '"' + ($Value -replace '"', '""') + '"'
    }
    return $Value
}

function Export-CsvFile {
    $dialog = New-Object System.Windows.Forms.SaveFileDialog
    $dialog.Filter = "CSV (*.csv)|*.csv|All files (*.*)|*.*"
    $dialog.FileName = "dmps-results-$(Get-Date -Format yyyy-MM-dd).csv"
    $dialog.Title = Get-Translation "export_csv"
    if ($dialog.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        return
    }
    try {
        $encoding = New-Object System.Text.UTF8Encoding($true)
        $writer = New-Object System.IO.StreamWriter($dialog.FileName, $false, $encoding)
        try {
            $headers = @((Get-Translation "time"), (Get-Translation "result"), (Get-Translation "format"), (Get-Translation "turns"), (Get-Translation "my_deck"), (Get-Translation "opponent_deck"))
            $writer.WriteLine(($headers | ForEach-Object { Escape-CsvValue $_ }) -join ",")
            $records = @(ConvertTo-Array $script:State["records"])
            [array]::Reverse($records)
            foreach ($record in $records) {
                $myDeckLabel = if ([string]::IsNullOrWhiteSpace([string]$record.my_deck)) { Get-Translation "empty_deck" } else { [string]$record.my_deck }
                $opponentDeck = if ([string]::IsNullOrWhiteSpace([string]$record.opponent_deck)) { [string]$record.deck } else { [string]$record.opponent_deck }
                $opponentDeckLabel = if ([string]::IsNullOrWhiteSpace($opponentDeck)) { Get-Translation "empty_deck" } else { $opponentDeck }
                $formatLabel = Format-FormatValue $record.format
                $turnLabel = if ([string]::IsNullOrWhiteSpace([string]$record.turns)) { "" } else { [string]$record.turns }
                $row = @((Format-CsvTime $record.created_at), (Get-Translation $record.result), $formatLabel, $turnLabel, $myDeckLabel, $opponentDeckLabel)
                $writer.WriteLine(($row | ForEach-Object { Escape-CsvValue $_ }) -join ",")
            }
        }
        finally {
            $writer.Close()
        }
        [System.Windows.Forms.MessageBox]::Show((Get-Translation "csv_saved"), $script:AppName, "OK", "Information") | Out-Null
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show((Get-Translation "csv_error"), $script:AppName, "OK", "Error") | Out-Null
    }
}

function Build-App {
    $bg = [System.Drawing.Color]::FromArgb(244, 245, 242)
    $surface = [System.Drawing.Color]::White
    $soft = [System.Drawing.Color]::FromArgb(238, 241, 237)
    $muted = [System.Drawing.Color]::FromArgb(104, 112, 105)
    $accent = [System.Drawing.Color]::FromArgb(15, 107, 99)
    $text = [System.Drawing.Color]::FromArgb(32, 36, 33)
    $titleFont = New-Object System.Drawing.Font("Segoe UI", 27, [System.Drawing.FontStyle]::Bold)
    $headingFont = New-Object System.Drawing.Font("Segoe UI", 14, [System.Drawing.FontStyle]::Bold)
    $labelFont = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Bold)
    $valueFont = New-Object System.Drawing.Font("Segoe UI", 22, [System.Drawing.FontStyle]::Bold)

    $form = New-Object System.Windows.Forms.Form
    $form.StartPosition = "CenterScreen"
    $form.Size = New-Object System.Drawing.Size(1260, 760)
    $form.MinimumSize = New-Object System.Drawing.Size(1120, 720)
    $form.BackColor = $bg
    $form.Font = New-Object System.Drawing.Font("Segoe UI", 10)
    $script:Controls["Form"] = $form

    $brand = New-Label "DUEL MASTERS PLAYS" 24 18 260 22 $labelFont $accent $bg
    $form.Controls.Add($brand)
    $title = New-Label "" 24 40 520 48 $titleFont $text $bg
    $script:Controls["text:app_title"] = $title
    $form.Controls.Add($title)

    $languageLabel = New-Label "" 1040 38 60 24 $labelFont $muted $bg
    $script:Controls["text:language"] = $languageLabel
    $form.Controls.Add($languageLabel)
    $languageBox = New-Object System.Windows.Forms.ComboBox
    $languageBox.DropDownStyle = "DropDownList"
    $languageBox.Items.AddRange(@("ko", "ja", "en"))
    $languageBox.SelectedItem = $script:State["language"]
    $languageBox.Location = New-Object System.Drawing.Point(1100, 34)
    $languageBox.Size = New-Object System.Drawing.Size(120, 30)
    $languageBox.Add_SelectedIndexChanged({
        if ($null -eq $this.SelectedItem) {
            return
        }
        $script:State["language"] = [string]$this.SelectedItem
        Save-State
        Refresh-All
    })
    $script:Controls["LanguageBox"] = $languageBox
    $form.Controls.Add($languageBox)

    $statKeys = @(
        @{ key = "today"; value = "TodayValue"; x = 24 },
        @{ key = "win_rate"; value = "RateValue"; x = 330 },
        @{ key = "total"; value = "TotalValue"; x = 636 }
    )
    foreach ($item in $statKeys) {
        $panel = New-Object System.Windows.Forms.Panel
        $panel.Location = New-Object System.Drawing.Point($item.x, 104)
        $panel.Size = New-Object System.Drawing.Size(290, 78)
        $panel.BackColor = $surface
        $form.Controls.Add($panel)
        $label = New-Label "" 14 10 200 22 $labelFont $muted $surface
        $script:Controls["text:$($item.key)"] = $label
        $panel.Controls.Add($label)
        $value = New-Label "" 14 32 190 38 $valueFont $text $surface
        $script:Controls[$item.value] = $value
        $panel.Controls.Add($value)
    }

    $entryPanel = New-Object System.Windows.Forms.Panel
    $entryPanel.Location = New-Object System.Drawing.Point(24, 202)
    $entryPanel.Size = New-Object System.Drawing.Size(560, 500)
    $entryPanel.BackColor = $surface
    $script:Controls["EntryPanel"] = $entryPanel
    $form.Controls.Add($entryPanel)
    $entryTitle = New-Label "" 16 16 180 30 $headingFont $text $surface
    $script:Controls["text:entry_title"] = $entryTitle
    $entryPanel.Controls.Add($entryTitle)

    $winButton = New-Button "" 368 14 84 36
    $winButton.Add_Click({ Add-Record "win" })
    $script:Controls["WinButton"] = $winButton
    $script:Controls["text:win"] = $winButton
    $entryPanel.Controls.Add($winButton)
    $lossButton = New-Button "" 460 14 84 36
    $lossButton.Add_Click({ Add-Record "loss" })
    $script:Controls["LossButton"] = $lossButton
    $script:Controls["text:loss"] = $lossButton
    $entryPanel.Controls.Add($lossButton)

    $formatLabel = New-Label "" 16 64 110 22 $labelFont $muted $surface
    $script:Controls["text:manual_format"] = $formatLabel
    $entryPanel.Controls.Add($formatLabel)
    $formatBox = New-Object System.Windows.Forms.ComboBox
    $formatBox.DropDownStyle = "DropDownList"
    $formatBox.Items.AddRange(@("", "ND", "AD", "Solo/Casual"))
    $formatBox.SelectedItem = $script:State["selected_format"]
    $formatBox.Location = New-Object System.Drawing.Point(16, 88)
    $formatBox.Size = New-Object System.Drawing.Size(116, 30)
    $formatBox.Add_SelectedIndexChanged({
        $script:State["selected_format"] = [string]$this.SelectedItem
        Save-State
    })
    $script:Controls["FormatBox"] = $formatBox
    $entryPanel.Controls.Add($formatBox)

    $turnsLabel = New-Label "" 150 64 110 22 $labelFont $muted $surface
    $script:Controls["text:manual_turns"] = $turnsLabel
    $entryPanel.Controls.Add($turnsLabel)
    $turnsInput = New-Object System.Windows.Forms.TextBox
    $turnsInput.Location = New-Object System.Drawing.Point(150, 90)
    $turnsInput.Size = New-Object System.Drawing.Size(86, 28)
    $script:Controls["TurnsInput"] = $turnsInput
    $entryPanel.Controls.Add($turnsInput)

    $myDeckLabel = New-Label "" 16 126 180 22 $labelFont $muted $surface
    $script:Controls["text:my_deck"] = $myDeckLabel
    $entryPanel.Controls.Add($myDeckLabel)
    $myDeckInput = New-Object System.Windows.Forms.TextBox
    $myDeckInput.Location = New-Object System.Drawing.Point(16, 150)
    $myDeckInput.Size = New-Object System.Drawing.Size(372, 28)
    $myDeckInput.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
            Add-DeckName "my"
            $_.SuppressKeyPress = $true
        }
    })
    $script:Controls["MyDeckInput"] = $myDeckInput
    $entryPanel.Controls.Add($myDeckInput)
    $addMyDeckButton = New-Button "" 398 148 146 32
    $addMyDeckButton.Add_Click({ Add-DeckName "my" })
    $addMyDeckButton.Tag = "add_deck"
    $script:Controls["text:add_deck_my"] = $addMyDeckButton
    $entryPanel.Controls.Add($addMyDeckButton)
    $myDeckButtonsLabel = New-Label "" 16 190 160 22 $labelFont $muted $surface
    $script:Controls["text:my_deck_buttons"] = $myDeckButtonsLabel
    $entryPanel.Controls.Add($myDeckButtonsLabel)
    $clearMyDecksButton = New-Button "" 398 184 146 32
    $clearMyDecksButton.Add_Click({ Clear-MyDecks })
    $clearMyDecksButton.ForeColor = [System.Drawing.Color]::FromArgb(169, 61, 54)
    $script:Controls["text:clear_my_decks"] = $clearMyDecksButton
    $entryPanel.Controls.Add($clearMyDecksButton)
    $myDeckFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $myDeckFlow.Location = New-Object System.Drawing.Point(16, 222)
    $myDeckFlow.Size = New-Object System.Drawing.Size(528, 84)
    $myDeckFlow.BackColor = $soft
    $myDeckFlow.AutoScroll = $true
    $script:Controls["MyDeckFlow"] = $myDeckFlow
    $entryPanel.Controls.Add($myDeckFlow)

    $opponentDeckLabel = New-Label "" 16 318 180 22 $labelFont $muted $surface
    $script:Controls["text:opponent_deck"] = $opponentDeckLabel
    $entryPanel.Controls.Add($opponentDeckLabel)
    $opponentDeckInput = New-Object System.Windows.Forms.TextBox
    $opponentDeckInput.Location = New-Object System.Drawing.Point(16, 342)
    $opponentDeckInput.Size = New-Object System.Drawing.Size(372, 28)
    $opponentDeckInput.Add_KeyDown({
        if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter) {
            Add-DeckName "opponent"
            $_.SuppressKeyPress = $true
        }
    })
    $script:Controls["OpponentDeckInput"] = $opponentDeckInput
    $entryPanel.Controls.Add($opponentDeckInput)
    $addOpponentDeckButton = New-Button "" 398 340 146 32
    $addOpponentDeckButton.Add_Click({ Add-DeckName "opponent" })
    $addOpponentDeckButton.Tag = "add_deck"
    $script:Controls["text:add_deck_opponent"] = $addOpponentDeckButton
    $entryPanel.Controls.Add($addOpponentDeckButton)
    $opponentDeckButtonsLabel = New-Label "" 16 382 180 22 $labelFont $muted $surface
    $script:Controls["text:opponent_deck_buttons"] = $opponentDeckButtonsLabel
    $entryPanel.Controls.Add($opponentDeckButtonsLabel)
    $clearOpponentDecksButton = New-Button "" 398 376 146 32
    $clearOpponentDecksButton.Add_Click({ Clear-Decks })
    $clearOpponentDecksButton.ForeColor = [System.Drawing.Color]::FromArgb(169, 61, 54)
    $script:Controls["text:clear_decks"] = $clearOpponentDecksButton
    $entryPanel.Controls.Add($clearOpponentDecksButton)
    $opponentDeckFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $opponentDeckFlow.Location = New-Object System.Drawing.Point(16, 414)
    $opponentDeckFlow.Size = New-Object System.Drawing.Size(528, 68)
    $opponentDeckFlow.BackColor = $soft
    $opponentDeckFlow.AutoScroll = $true
    $script:Controls["OpponentDeckFlow"] = $opponentDeckFlow
    $entryPanel.Controls.Add($opponentDeckFlow)

    $historyPanel = New-Object System.Windows.Forms.Panel
    $historyPanel.Location = New-Object System.Drawing.Point(604, 202)
    $historyPanel.Size = New-Object System.Drawing.Size(616, 500)
    $historyPanel.BackColor = $surface
    $form.Controls.Add($historyPanel)
    $historyTitle = New-Label "" 16 16 150 30 $headingFont $text $surface
    $script:Controls["text:history_title"] = $historyTitle
    $historyPanel.Controls.Add($historyTitle)
    $exportButton = New-Button "" 278 14 94 34
    $exportButton.Add_Click({ Export-CsvFile })
    $script:Controls["text:export_csv"] = $exportButton
    $historyPanel.Controls.Add($exportButton)
    $deleteButton = New-Button "" 378 14 106 34
    $deleteButton.Add_Click({ Delete-SelectedRecord })
    $deleteButton.ForeColor = [System.Drawing.Color]::FromArgb(169, 61, 54)
    $script:Controls["text:delete_selected"] = $deleteButton
    $historyPanel.Controls.Add($deleteButton)
    $clearButton = New-Button "" 490 14 110 34
    $clearButton.Add_Click({ Clear-Records })
    $clearButton.ForeColor = [System.Drawing.Color]::FromArgb(169, 61, 54)
    $script:Controls["text:clear_records"] = $clearButton
    $historyPanel.Controls.Add($clearButton)

    $grid = New-Object System.Windows.Forms.DataGridView
    $grid.Location = New-Object System.Drawing.Point(16, 60)
    $grid.Size = New-Object System.Drawing.Size(584, 424)
    $grid.ReadOnly = $true
    $grid.AllowUserToAddRows = $false
    $grid.AllowUserToDeleteRows = $false
    $grid.AllowUserToResizeRows = $false
    $grid.RowHeadersVisible = $false
    $grid.SelectionMode = [System.Windows.Forms.DataGridViewSelectionMode]::FullRowSelect
    $grid.MultiSelect = $false
    $grid.BackgroundColor = $surface
    $grid.BorderStyle = "None"
    [void]$grid.Columns.Add("time", "")
    [void]$grid.Columns.Add("result", "")
    [void]$grid.Columns.Add("format", "")
    [void]$grid.Columns.Add("turns", "")
    [void]$grid.Columns.Add("my_deck", "")
    [void]$grid.Columns.Add("opponent_deck", "")
    $grid.Columns[0].Width = 92
    $grid.Columns[1].Width = 58
    $grid.Columns[2].Width = 86
    $grid.Columns[3].Width = 48
    $grid.Columns[4].Width = 146
    $grid.Columns[5].Width = 146
    $script:Controls["RecordGrid"] = $grid
    $historyPanel.Controls.Add($grid)
}

function Run-SelfTest {
    $script:State = New-DefaultState
    $script:State["selected_my_deck"] = Normalize-DeckName "  Nature   Snow "
    $script:State["selected_opponent_deck"] = Normalize-DeckName "  Samurai   Dragon "
    $record = New-Record -Result "loss" -Format "ND" -Turns "7"
    if ($record.result -ne "loss" -or $record.format -ne "ND" -or $record.turns -ne "7") {
        throw "Record field test failed."
    }
    if ($record.my_deck -ne "Nature Snow" -or $record.opponent_deck -ne "Samurai Dragon") {
        throw "Deck normalization test failed."
    }
    if ((Get-Translation "clear_records") -ne "모두 삭제") {
        throw "Translation test failed."
    }
    Write-Host "self-test ok"
}

function Run-UiSmokeTest {
    $script:StateDir = Join-Path ([System.IO.Path]::GetTempPath()) ("DMPSMatchTrackerSmoke_" + [guid]::NewGuid().ToString("N"))
    $script:StateFile = Join-Path $script:StateDir "state.json"
    $script:State = New-DefaultState
    Build-App
    Refresh-All
    $script:Controls["MyDeckInput"].Text = "Nature"
    Add-DeckName "my"
    $script:Controls["OpponentDeckInput"].Text = "Samurai"
    Add-DeckName "opponent"
    $script:Controls["TurnsInput"].Text = "7"
    Add-Record "loss"
    if (@(ConvertTo-Array $script:State["records"]).Count -ne 1) {
        throw "Record creation failed."
    }
    if ($script:State["records"][0].my_deck -ne "Nature" -or $script:State["records"][0].opponent_deck -ne "Samurai") {
        throw "Selected deck was not recorded."
    }
    if ($script:State["records"][0].turns -ne "7" -or $script:Controls["TurnsInput"].Text -ne "") {
        throw "Turn reset failed."
    }
    $script:State["language"] = "ja"
    Refresh-All
    if ($script:Controls["Form"].Text -notmatch "戦績") {
        throw "Language refresh failed."
    }
    $script:Controls["Form"].Dispose()
    Write-Host "ui-smoke ok"
}

if ($env:DMPS_TRACKER_ARGS -match "--self-test") {
    Run-SelfTest
    exit 0
}

if ($env:DMPS_TRACKER_ARGS -match "--ui-smoke") {
    Run-UiSmokeTest
    exit 0
}

$script:State = Load-State
Build-App
Refresh-All
[System.Windows.Forms.Application]::Run($script:Controls["Form"])
