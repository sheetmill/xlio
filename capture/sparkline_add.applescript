-- Open a workbook (argument 1), insert sparkline groups on its sheet "Data", save it as argument 2
-- and close it. The rest come in threes, one group each: the route and kind ("Sparklines" for the
-- menu's Insert > Sparklines..., or the button of the ribbon's Insert tab, "Line", "Column" or
-- "Win/Loss"), the location range (selected first) and the data range (typed into the dialog's
-- first box, then Return), as a person inserts one. Needs
-- Accessibility for System Events. Alerts are off while it runs and restored on every exit path.
-- Touches no other open workbook. Returns the dialog's title for each group, joined by " | ".
on run argv
	set xlPath to item 1 of argv
	set xlCopy to item 2 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	set xlCopyName to do shell script "basename " & quoted form of xlCopy
	tell application "Microsoft Excel"
		if exists workbook xlName then error "already open in Excel, close it first: " & xlName
		if exists workbook xlCopyName then error "already open in Excel, close it first: " & xlCopyName
		set display alerts to false
		try
			open workbook workbook file name xlPath update links do not update links
			set xlWb to workbook xlName
			activate object xlWb
			activate object worksheet "Data" of xlWb
			activate
		on error errMsg number errNum
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	set titles to {}
	try
		repeat with k from 3 to (count of argv) by 3
			set sparkKind to item k of argv
			set locRange to item (k + 1) of argv
			set dataRange to item (k + 2) of argv
			tell application "Microsoft Excel" to select range locRange of worksheet "Data" of xlWb
			delay 1
			tell application "System Events" to tell process "Microsoft Excel"
				set frontmost to true
				if sparkKind is "Sparklines" then
					-- Insert > Sparklines... (the menu's one dialog)
					click menu item "Sparklines..." of menu "Insert" of menu bar 1
				else
					-- the ribbon's Insert tab, its Sparklines group's button
					set tabButton to my findIn(window 1, "AXRadioButton", "Insert", 5)
					if tabButton is missing value then error "no ribbon tab Insert"
					click tabButton
					delay 1
					set grp to my findIn(window 1, "", "Sparklines", 10)
					if grp is missing value then error "nothing labeled Sparklines on the ribbon's Insert tab"
					set grpRole to (role of grp) as text
					if grpRole is not "AXGroup" then
						-- a button opening the kinds' menu
						click grp
						delay 1
						set grp to menu 1 of grp
					end if
					set found to missing value
					set seen to {grpRole}
					repeat with e in (UI elements of grp)
						set n to my label(e)
						set end of seen to ((role of e) as text) & "=" & n
						if n starts with sparkKind then set found to e
					end repeat
					if found is missing value then
						set AppleScript's text item delimiters to ", "
						error "Sparklines: " & (seen as text)
					end if
					click found
				end if
				delay 2
				set end of titles to (name of window 1) as text
				keystroke dataRange
				delay 1
				keystroke return
			end tell
			delay 2
		end repeat
		tell application "Microsoft Excel"
			save workbook as xlWb filename xlCopy file format workbook normal file format
			close workbook xlCopyName saving no
			set display alerts to true
		end tell
	on error errMsg number errNum
		try
			tell application "System Events" to key code 53
			delay 0.5
			tell application "System Events" to key code 53
		end try
		tell application "Microsoft Excel"
			try
				close workbook xlName saving no
			end try
			try
				close workbook xlCopyName saving no
			end try
			set display alerts to true
		end tell
		error errMsg number errNum
	end try
	set AppleScript's text item delimiters to " | "
	return titles as text
end run

-- An element's name, else its description, else "".
on label(e)
	tell application "System Events"
		try
			set n to name of e
			if n is not missing value then return n as text
		end try
		try
			set n to description of e
			if n is not missing value then return n as text
		end try
	end tell
	return ""
end label

-- The first element under root (breadth first, at most depth levels down) of the role and label.
on findIn(root, wantRole, wantName, depth)
	tell application "System Events"
		set level to {root}
		repeat depth times
			set nextLevel to {}
			repeat with p in level
				try
					set kids to UI elements of p
				on error
					set kids to {}
				end try
				repeat with e in kids
					try
						if (wantRole is "" or (role of e) as text is wantRole) and my label(e) is wantName then return e
					end try
					set end of nextLevel to e
				end repeat
			end repeat
			set level to nextLevel
		end repeat
	end tell
	return missing value
end findIn
