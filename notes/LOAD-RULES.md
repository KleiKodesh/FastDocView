# Machine and queue rules (coordinator, 2026-12-23) - until page breaks, Layout and Replace All have landed
Machine: 4 cores, load was 57. Priority: a85804745460d942b (breaks), a0b817a185914ad3a (Layout), aa7b4d5dec99de2cb (Replace All).
Everyone else:
1. Every build, test, type check, browser or soffice run through /tmp/claude-0/s/404248298098/scratchpad/heavy.sh <command> (two at a time for all, low
   priority). It may wait: run it in the background and read or write meanwhile. Never start a second one beside it.
2. No compiler or server left running: dotnet with -p:UseSharedCompilation=false -nodeReuse:false; stop your own dev servers, browsers and
   VBCSCompiler when a step is done (only ones you started, by pid).
3. Prefer reading source, designs and code now; builds only when there is something to prove.
GitHub: a push that needs no page checks ends its commit subject with [skip ci]; runs are then started by hand, only for a tip you mean to land or a
probe you need. Cancel your own runs when a newer commit replaces them. One Word probe run with all your cases, not several.
Priority agents: at most two heavy local runs at once each; close the servers and compilers you no longer use.
