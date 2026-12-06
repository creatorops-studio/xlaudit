# vhs tape: record demo/demo.gif from this file with `vhs demo/demo.tape`.
# Runs the real demo script in a clean terminal, no music, no voiceover.
Output demo/demo.gif
Set Shell "bash"
Set FontSize 18
Set Width 900
Set Height 560
Set TypingSpeed 0.05

Type "cd xlaudit"
Enter
Sleep 500ms
Type "./demo/demo.sh"
Enter
Sleep 7s
