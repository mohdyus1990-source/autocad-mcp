;;; AutoCAD-MCP.lsp - the MCP tab commands for AutoCAD-MCP v1.0 (26 Nov 2026)
;;; Created by Mohd Yusuf. MIT License.
;;;
;;; These commands run inside AutoCAD, by your click only. Claude cannot run them.
;;;   MCPALLOW    allow Claude to connect to THIS drawing (valid 10 minutes, one connection)
;;;   MCPPAUSE    pause / resume AutoCAD-MCP (while paused, every command except status is refused)
;;;   MCPPRIVATE  privacy mode on / off (no screenshots to Claude, drawing text hidden)
;;;   MCPSTATUS   show what AutoCAD-MCP is doing (connected drawing, paused, last call)
;;;   MCPLOG      open the log of every call
;;;   MCPBACKUPS  open the _mcp_backups folder of this drawing
;;;   MCPFOLDER   open the AutoCAD-MCP folder
;;;
;;; install.ps1 sets MCP-HOME to your install folder. Keep the double backslashes if you edit it.

(vl-load-com)
(setq MCP-HOME "C:\\Users\\YOURNAME\\mcp\\autocad-mcp\\")  ; MCP-HOME-LINE

(defun mcp-file (name) (strcat MCP-HOME name))

(defun mcp-open (target)
  ;; opens a file or folder with its normal Windows program
  (if (or (findfile target) (vl-file-directory-p target))
    (startapp "explorer.exe" (strcat "\"" target "\""))
    (alert (strcat "Not found:\n" target)))
  (princ))

(defun c:MCPALLOW (/ path guid f)
  (setq path (strcat (getvar "DWGPREFIX") (getvar "DWGNAME")))
  ;; some AutoCAD builds return nothing for FINGERGUID; then the path alone identifies the drawing
  (setq guid (vl-catch-all-apply 'getvar (list "FINGERGUID")))
  (if (/= (type guid) 'STR) (setq guid ""))
  (cond
    ((= (getvar "DWGTITLED") 0)
     (alert "Save this drawing first. AutoCAD-MCP only connects to a saved drawing."))
    ((not (vl-file-directory-p MCP-HOME))
     (alert (strcat "AutoCAD-MCP folder not found:\n" MCP-HOME "\nEdit MCP-HOME in AutoCAD-MCP.lsp.")))
    ((setq f (open (mcp-file "autocad_mcp_allow.txt") "w"))
     (write-line (strcat "path=" path) f)
     (write-line (strcat "guid=" guid) f)
     (close f)
     (prompt (strcat "\nAutoCAD-MCP: Claude may connect to " (getvar "DWGNAME")
                     " in the next 10 minutes (one connection).")))
    (t (alert "Could not write the allow file. Check the AutoCAD-MCP folder.")))
  (princ))

(defun c:MCPPAUSE (/ p f)
  (setq p (mcp-file "MCP_PAUSED"))
  (if (findfile p)
    (progn (vl-file-delete p)
           (alert "AutoCAD-MCP RESUMED.\nClaude can use its commands again."))
    (progn (setq f (open p "w"))
           (write-line "Paused from AutoCAD. Run MCPPAUSE again to resume." f)
           (close f)
           (alert "AutoCAD-MCP PAUSED.\nEvery command except status is refused until you click Pause again.")))
  (princ))

(defun c:MCPPRIVATE (/ p f)
  (setq p (mcp-file "MCP_PRIVATE"))
  (if (findfile p)
    (progn (vl-file-delete p)
           (alert "Privacy mode OFF.\nClaude can take screenshots and read drawing text again."))
    (progn (setq f (open p "w"))
           (write-line "Privacy mode from AutoCAD. Run MCPPRIVATE again to turn it off." f)
           (close f)
           (alert "Privacy mode ON.\nNo screenshots to Claude. Drawing text is hidden from Claude.\nLayer names, counts and positions are still sent.")))
  (princ))

(defun c:MCPSTATUS (/ p f line txt)
  (setq p (mcp-file "autocad_mcp_status.txt") txt "")
  (if (setq f (open p "r"))
    (progn
      (while (setq line (read-line f)) (setq txt (strcat txt line "\n")))
      (close f))
    (setq txt "No status yet. AutoCAD-MCP writes it after Claude's first call.\n"))
  (if (findfile (mcp-file "MCP_PAUSED"))
    (setq txt (strcat txt "\nPAUSE IS ON (pause file present).")))
  (if (findfile (mcp-file "MCP_PRIVATE"))
    (setq txt (strcat txt "\nPRIVACY MODE IS ON.")))
  (alert (strcat "AutoCAD-MCP status\n\n" txt))
  (princ))

(defun c:MCPLOG () (mcp-open (mcp-file "autocad_mcp_log.txt")))
(defun c:MCPFOLDER () (mcp-open MCP-HOME))
(defun c:MCPBACKUPS () (mcp-open (strcat (getvar "DWGPREFIX") "_mcp_backups")))

(prompt "\nAutoCAD-MCP v1.0 by Mohd Yusuf - commands loaded: MCPALLOW MCPPAUSE MCPPRIVATE MCPSTATUS MCPLOG MCPBACKUPS MCPFOLDER")
(princ)
