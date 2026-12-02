on run argv
	set htmlPath to item 1 of argv
	set toAddr to item 2 of argv
	set subj to item 3 of argv
	set doSend to item 4 of argv
	set acctEmail to item 5 of argv
	set attList to {}
	if (count of argv) > 5 then set attList to items 6 thru -1 of argv
	set htmlBody to read (POSIX file htmlPath) as «class utf8»
	tell application "Microsoft Outlook"
		set found to missing value
		if acctEmail is not "" then
			repeat with a in ((every exchange account) & (every imap account) & (every pop account))
				if (email address of a as text) is acctEmail then set found to contents of a
			end repeat
			if found is missing value then error "Account not found in Outlook: " & acctEmail
		end if
		set msg to make new outgoing message with properties {subject:subj, content:htmlBody}
		try
			if found is not missing value then set account of msg to found
			make new to recipient at msg with properties {email address:{address:toAddr}}
		on error errMsg
			delete msg
			error errMsg
		end try
		try
			repeat with p in attList
				make new attachment at msg with properties {file:(POSIX file (p as text))}
			end repeat
		on error errMsg
			delete msg
			error errMsg
		end try
		if doSend is "1" then
			send msg
			return "sent"
		end if
		return "draft " & (id of msg as text)
	end tell
end run
