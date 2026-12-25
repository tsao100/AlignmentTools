;;; ===========================================================================
;;; I18n.lsp  -  Language engine for AlignmentTools (AutoLISP)
;;;
;;;   (AL:T  "key")     UI text in the current language
;;;   (AL:TO "key")     OUTPUT text (written into drawings / Excel); follows the UI
;;;                     language unless "OutputLanguage" is pinned in the registry
;;;   ALLANG            command: choose the language (also reloads the toolbar)
;;;   (AL:LoadToolbar)  load ALToolBar.<lang>.cuix (falls back to ALToolBar.cuix)
;;;
;;;   Tables : <Program>\Lang\lisp_<code>.lsp   (see AL:Register)
;;;   Setting: HKCU\SOFTWARE\VB and VBA Program Settings\AlignmentTools\AppData
;;;            Language / OutputLanguage        (shared with the VBA part)
;;;   This file is pure ASCII.
;;; ===========================================================================
(vl-load-com)

(setq AL:*REG* "HKEY_CURRENT_USER\\SOFTWARE\\VB and VBA Program Settings\\AlignmentTools\\AppData")
(setq AL:*TABLES* nil)          ; ((code . alist) ...)

(defun AL:Root ()                       ; <Path>\AlignmentTools   (registry Path, default D:)
  (strcat (cond ((vl-registry-read AL:*REG* "Path")) ("D:")) "\\AlignmentTools"))

(defun AL:Base () (strcat (AL:Root) "\\Program\\"))

(defun AL:Reg (name def / v)
  (setq v (vl-registry-read AL:*REG* name))
  (if (and v (/= v "")) v def))

(defun AL:Lang    () (AL:Reg "Language" "en"))
(defun AL:OutLang () (AL:Reg "OutputLanguage" (AL:Lang)))

(defun AL:Register (code lst)
  (setq AL:*TABLES* (cons (cons code lst) (vl-remove (assoc code AL:*TABLES*) AL:*TABLES*))))

(defun AL:LoadTable (code / f)
  (if (not (assoc code AL:*TABLES*))
    (if (setq f (findfile (strcat (AL:Base) "Lang\\lisp_" code ".lsp")))
      (load f nil)))
  (assoc code AL:*TABLES*))

(defun AL:Get (code key / tb s)
  (if (setq tb (if (= code "boot") (assoc code AL:*TABLES*) (AL:LoadTable code))) (cdr (assoc key (cdr tb)))))

(defun AL:T (key / s)
  (cond ((AL:Get (AL:Lang) key))
        ((AL:Get "en" key))
        ((AL:Get "boot" key))
        (T (strcat "[" key "]"))))

(defun AL:TO (key / s)
  (cond ((AL:Get (AL:OutLang) key))
        ((AL:Get "en" key))
        ((AL:Get "boot" key))
        (T (strcat "[" key "]"))))

;;; ---- toolbar -------------------------------------------------------------
(defun AL:CuixFile (code / f)
  (cond ((findfile (strcat (AL:Base) "ALToolBar." code ".cuix")))
        ((findfile (strcat (AL:Base) "ALToolBar.cuix")))))

(defun AL:CuixLoaded (/ r)
  (vlax-for g (vla-get-menugroups (vlax-get-acad-object))
    (if (= (strcase (vla-get-name g)) "ALTOOLBAR") (setq r T)))
  r)

(defun AL:LoadToolbar (/ f)
  (if (and (not (AL:CuixLoaded)) (setq f (AL:CuixFile (AL:Lang))))
    (command "_.cuiload" (vl-string-translate "\\" "/" f)))
  (princ))

(defun AL:ReloadToolbar (/ f)
  (if (AL:CuixLoaded) (command "_.cuiunload" "ALTOOLBAR"))
  (if (setq f (AL:CuixFile (AL:Lang)))
    (command "_.cuiload" (vl-string-translate "\\" "/" f)))
  (princ))

;;; ---- language chooser ----------------------------------------------------
(defun AL:Languages (/ files r)
  (setq files (vl-directory-files (strcat (AL:Base) "Lang") "lisp_*.lsp" 1))
  (foreach f files
    (setq r (cons (substr f 6 (- (strlen f) 9)) r)))
  (reverse r))

(defun AL:SetLang (code)
  (vl-registry-write AL:*REG* "Language" code)
  (AL:ReloadToolbar)
  (princ (strcat "\n" (AL:T "sys.languageSet") " " code))
  (princ))

(defun c:ALLANG (/ langs kw ans)
  (setq langs (AL:Languages))
  (if langs
    (progn
      (setq kw (apply 'strcat (mapcar '(lambda (x) (strcat x " ")) langs)))
      (initget 128 kw)
      (setq ans (getkword (strcat "\n" (AL:T "sys.pickLanguage") " [" (vl-string-translate " " "/" (vl-string-right-trim " " kw)) "] <" (AL:Lang) ">: ")))
      (if (and ans (member ans langs)) (AL:SetLang ans))))
  (princ))
(defun c:ALLANGEN () (AL:SetLang "en"))
(defun c:ALLANGTW () (AL:SetLang "zh-TW"))

;;; ---- help ----------------------------------------------------------------------
;;; ALHELP : opens the help contents of the current language (Program\ACADTOOLBAR\html\<lang>\index.html).
;;; The same pages open with F1 while the tooltip of a ribbon / toolbar button is shown
;;; (HelpSource in ALToolBar*.xaml).
(defun c:ALHELP (/ f)
  (setq f (strcat (AL:Base) "ACADTOOLBAR\\html\\" (AL:Lang) "\\index.html"))
  (if (not (findfile f)) (setq f (strcat (AL:Base) "ACADTOOLBAR\\html\\en\\index.html")))
  (if (setq f (findfile f))
    (command "_.browser" (strcat "file:///" (vl-string-translate "\\" "/" f)))
    (princ "\nHelp pages not found."))
  (princ))

;;; ---- FuLisp ------------------------------------------------------------------
;;; The commands of the ribbon tab "FU Tools" live in Program\SuperTools\FuLisp.lsp (3.6 MB).  They are only
;;; registered as autoload stubs here: the file is loaded the first time one of the commands is used.
;;; A command that is already defined (FuLisp loaded by your own start-up) is left alone.
(defun AL:AutoloadFu (/ f)
  (setq f (strcat (AL:Base) "SuperTools\\FuLisp"))
  (if (findfile (strcat f ".lsp"))
    (foreach c '("ADDD" "MDIM20" "TXED" "CT2" "TXBB" "TBSET" "TBSET2" "EX2TB" "LYVO" "LYVN1" "LYVN2" "LYOC" "LYRN" "LYEN" "LYRB" "LYADD" "LYDEL" "LYPT" "LYMV" "SFALL" "SFRP" "SFADD" "SFDEL" "SFPT" "SFXR" "SFAM" "SFOP" "SFOT" "SFIP" "BKATPT" "BKATPT2" "MMB" "MLen" "LDIV" "LMRK" "IBCH" "IBCC" "IMCC" "IBSS" "IMRR" "IMAA" "LAYBT" "BKCB" "BKMM" "BKAL" "ATTED" "ATT2T")
      (if (not (boundp (read (strcat "c:" c)))) (autoload f (list c))))))
(AL:AutoloadFu)

;;; fall-back strings so that the engine itself never shows "[key]"
(AL:Register "boot"
 '(("sys.pickLanguage" . "Select language")
   ("sys.languageSet" . "Language set to")))
(princ)
