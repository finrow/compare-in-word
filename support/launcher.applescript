-- launcher.applescript
--
-- install.sh compiles this into "Compare in Word.app". It does two things: asks
-- macOS whether it may use the accessibility API, and runs
-- compare-in-word.applescript with the arguments it was launched with.
--
-- Why an app at all, when the Quick Action could call osascript directly:
--
--   macOS grants Automation and Accessibility to the RESPONSIBLE process, not
--   to osascript. For a Finder Quick Action that process is Apple's own
--   WorkflowServiceRunner (an XPC service inside AppKit). It is a platform
--   binary, and tccd refuses to prompt for those — "Platform binary prompting
--   is 'Deny'" — so the Accessibility request is denied without a word, the
--   dialog opens with both fields empty, and nothing in System Settings names
--   anything you could switch on. Proven from the tccd log on macOS 27.2
--   (2026-12-02): AUTHREQ_SUBJECT was com.apple.automator.xpc.workflowServiceRunner.
--
--   An app started through LaunchServices (`open`) is its own responsible
--   process. So the prompts name "Compare in Word", it gets its own row under
--   Privacy & Security > Accessibility, and the grant no longer depends on
--   which Apple process happens to run Quick Actions in this release.
--
-- Keep this file tiny and stable. The app is ad-hoc signed, so macOS ties the
-- grants to its exact contents; install.sh rebuilds it only when THIS file
-- changes. All real logic lives in the scripts beside it, which can be edited
-- freely without touching the app or its permissions.

use framework "Foundation"
use framework "ApplicationServices"
use scripting additions

on run
	-- Everything happens in handlers with local variables. Top-level variables
	-- of a run handler are globals, which an applet tries to save back into
	-- itself on quit — and a rewritten applet is a different app to TCC.
	my main()
end run

on main()
	local supportDir, argv, cmd, a
	set supportDir to (POSIX path of (path to application support from user domain)) & "CompareInWord/"
	set argv to (current application's NSProcessInfo's processInfo()'s arguments()) as list
	-- The child cannot ask this question itself: it is osascript, and the
	-- answer that matters is the one for this app.
	set cmd to "CIW_AX=" & (my accessibilityState()) & " /usr/bin/osascript " & ¬
		quoted form of (supportDir & "compare-in-word.applescript")
	-- Item 1 is this app's own executable.
	repeat with i from 2 to (count of argv)
		set a to (item i of argv) as text
		if a does not start with "-psn_" then set cmd to cmd & " " & quoted form of a
	end repeat
	try
		-- The script reports its own failures in a dialog; nothing to add here.
		do shell script cmd
	end try
end main

-- "1" = may use the accessibility API, "0" = may not, "" = could not tell.
on accessibilityState()
	local opts
	try
		if (current application's AXIsProcessTrusted()) as boolean then return "1"
		-- Not trusted. Asking again WITH the prompt option is what makes macOS
		-- add this app to the Accessibility list (switched off) and show its
		-- own dialog pointing there. Without it there is no row to switch on.
		set opts to current application's NSDictionary's dictionaryWithObject:true forKey:"AXTrustedCheckOptionPrompt"
		current application's AXIsProcessTrustedWithOptions(opts)
		return "0"
	on error
		return ""
	end try
end accessibilityState
