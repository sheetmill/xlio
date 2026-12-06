-- Open a workbook (argument 1), make changes on its sheet "Data", save it as argument 2 and close
-- it. The rest come in threes: "link", a cell, "" (a hyperlink to https://example.com/a added
-- to the cell, make new hyperlink); "border", a cell, "" (a thin bottom border); "ostyle", a
-- cell, a style's name (the object model's route: the range's style object set to the workbook's
-- style of that name); or "style", a
-- cell, a style's name (the cell selected, then as a person picks a style: the ribbon's Home
-- tab, Cell Styles, the style's item, by System Events). Needs Accessibility for System Events.
-- Alerts are off while it runs and restored on every exit path. Touches no other open workbook.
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
	try
		repeat with k from 3 to (count of argv) by 3
			set what to item k of argv
			set xlCell to item (k + 1) of argv
			set styleName to item (k + 2) of argv
			if what is "link" then
				tell application "Microsoft Excel"
					make new hyperlink at worksheet "Data" of xlWb with properties {address:"https://example.com/a", range object:range xlCell of worksheet "Data" of xlWb}
				end tell
			else if what is "ostyle" then
				-- the object model's route: the range's style set to the workbook's style
				tell application "Microsoft Excel"
					set style object of range xlCell of worksheet "Data" of xlWb to style styleName of xlWb
				end tell
			else if what is "border" then
				tell application "Microsoft Excel"
					set weight of (get border (range xlCell of worksheet "Data" of xlWb) which border edge bottom) to border weight thin
				end tell
			else
				tell application "Microsoft Excel" to select range xlCell of worksheet "Data" of xlWb
				delay 1
				tell application "System Events" to tell process "Microsoft Excel"
					set frontmost to true
					set tabButton to my findIn(window 1, "AXRadioButton", "Home", 5)
					if tabButton is missing value then error "no ribbon tab Home"
					-- clicking the tab already selected folds the ribbon away
					set chosen to false
					try
						set chosen to ((value of tabButton) as integer) is 1
					end try
					if not chosen then
						click tabButton
						delay 1
					end if
					set opener to my findIn(window 1, "", "Cell Styles", 10)
					if opener is missing value then error "nothing labeled Cell Styles on the Home tab"
					click opener
					delay 2
					-- the gallery: the ancestors of its "Neutral" item, searched nearest first
					set found to missing value
					set anchor to missing value
					repeat with w in windows
						set anchor to my findIn(w, "", "Neutral", 14)
						if anchor is not missing value then exit repeat
					end repeat
					if anchor is not missing value then
						set here to anchor
						repeat 4 times
							try
								set here to value of attribute "AXParent" of here
							on error
								exit repeat
							end try
							set found to my findIn(here, "", styleName, 4)
							if found is missing value then set found to my findSquashed(here, styleName, 4)
							if found is not missing value then exit repeat
						end repeat
					end if
					if found is missing value then
						set seen to {}
						repeat with w in windows
							set end of seen to ((name of w) as text)
						end repeat
						set seen to seen & my labels(window 1, 6)
						set AppleScript's text item delimiters to ", "
						error "no gallery item " & styleName & ": " & (seen as text)
					end if
					click found
				end tell
				delay 2
			end if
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
	return "ok"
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

-- The roles and labels under root, at most depth levels down, for an error.
on labels(root, depth)
	set out to {}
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
						set n to my label(e)
						if n is not "" then set end of out to ((role of e) as text) & "=" & n
					end try
					set end of nextLevel to e
				end repeat
			end repeat
			set level to nextLevel
		end repeat
	end tell
	return out
end labels

-- A label without spaces and dashes (the Mac's gallery may label "20% - Accent1" otherwise).
on squash(t)
	set out to t
	repeat with d in {" ", "-", "–", "—"}
		set AppleScript's text item delimiters to (d as text)
		set parts to text items of out
		set AppleScript's text item delimiters to ""
		set out to parts as text
	end repeat
	return out
end squash

-- findIn's search by label alone, the labels compared squashed (case aside, as "is" compares).
on findSquashed(root, wantName, depth)
	set want to my squash(wantName)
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
						if my squash(my label(e)) is want then return e
					end try
					set end of nextLevel to e
				end repeat
			end repeat
			set level to nextLevel
		end repeat
	end tell
	return missing value
end findSquashed
