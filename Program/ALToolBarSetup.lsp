;;; ALToolBarSetup.lsp - load ALToolBar on first start and place its toolbars
;;; Command ALTBRESET: re-apply the default layout
(vl-load-com)

;; Increase after editing the layout table; users get it once on next start
(setq *altb-layout-ver* "4")

;; (group names position "column,row")   position: _Left _Right _Top _Bottom _Hide
;; group "AL": "main" / "rail" = 1st / 2nd ALTOOLBAR toolbar that is not ALDTool* or 2DTOOLS
;; group "ACAD": built-in toolbars, English then Chinese name
(setq *altb-layout*
  '(("ACAD" ("Draw" "繪製")                  "_Left"   "0,0")
    ("ACAD" ("Modify" "修改")                "_Left"   "1,0")
    ("ACAD" ("Object Snap" "物件鎖點")    "_Right"  "0,0")
    ("ACAD" ("Dimension" "標註")             "_Right"  "1,0")
    ("ACAD" ("Text" "文字")                  "_Right"  "2,0")
    ("AL"   ("2DTOOLS")                      "_Right"  "2,1")
    ("AL"   ("main")                         "_Bottom" "0,0")
    ("AL"   ("rail")                         "_Hide"   nil)
    ("AL"   ("ALDTool1")                     "_Hide"   nil)
    ("AL"   ("ALDTool2")                     "_Hide"   nil)))

(setq *altb-reg* "HKEY_CURRENT_USER\\Software\\AlignmentTools\\Cad")

(defun altb:root (/ p)
  (setq p (vl-registry-read
            "HKEY_CURRENT_USER\\Software\\VB and VBA Program Settings\\AlignmentTools\\AppData" "Path"))
  (strcat (if p p "D:") "\\AlignmentTools"))

(defun altb:cuix (/ lang)
  (setq lang (vl-registry-read
               "HKEY_CURRENT_USER\\Software\\VB and VBA Program Settings\\AlignmentTools\\AppData" "Language"))
  (strcat (altb:root) "\\Program\\ALToolBar"
          (if (and lang (wcmatch (strcase lang) "ZH*")) ".zh-TW" "")
          ".cuix"))

(defun altb:groups () (vla-get-menugroups (vlax-get-acad-object)))

(defun altb:group (/ r)
  (setq r (vl-catch-all-apply 'vla-item (list (altb:groups) "ALTOOLBAR")))
  (if (vl-catch-all-error-p r) nil r))

;; Never call vla-item with a localized name: walk the collection instead.
;; Returns ((key . real-toolbar-name) ...)
(defun altb:names (grp / name up others out)
  (vlax-for tb (vla-get-toolbars grp)
    (setq name (vla-get-name tb) up (strcase name))
    (setq out (cons (cons up name) out))
    (if (not (or (wcmatch up "ALDTOOL*") (= up "2DTOOLS")))
      (setq others (append others (list name)))))
  (if (car others) (setq out (cons (cons "MAIN" (car others)) out)))
  (if (cadr others) (setq out (cons (cons "RAIL" (cadr others)) out)))
  out)

(defun altb:cancel ()
  (while (> (getvar "CMDACTIVE") 0) (command)))

(defun altb:toolbar (full pos at)
  (command "_.-TOOLBAR" full (if (= pos "_Hide") "_Hide" "_Show"))
  (altb:cancel)
  (if (/= pos "_Hide")
    (progn
      (command "_.-TOOLBAR" full pos at)
      (altb:cancel))))

;; Uses the -TOOLBAR command, so it must not run while a LISP file is loading.
(defun altb:dock (/ al acad echo names name group)
  (setq al (altb:group))
  (setq acad (vl-catch-all-apply 'vla-item (list (altb:groups) "ACAD")))
  (setq echo (getvar "CMDECHO"))
  (setvar "CMDECHO" 0)
  (foreach item *altb-layout*
    (setq group (car item)
          names (if (= group "AL")
                  (if al (altb:names al))
                  (if (not (vl-catch-all-error-p acad)) (altb:names acad)))
          name nil)
    (foreach n (cadr item)
      (if (not name) (setq name (cdr (assoc (strcase n) names)))))
    (if name
      (altb:toolbar (strcat (if (= group "AL") "ALTOOLBAR" "ACAD") "." name) (caddr item) (cadddr item))
      (princ (strcat "\nALToolBar: toolbar not found: " (car (cadr item))))))
  (setvar "CMDECHO" echo)
  (vl-registry-write *altb-reg* "LayoutVer" *altb-layout-ver*)
  (princ))

(defun altb:init (/ grp fresh file)
  (setq grp (altb:group)
        file (altb:cuix))
  (if (and (not grp) (findfile file))
    (progn
      (vla-load (altb:groups) file)
      (setq grp (altb:group)
            fresh T)))
  ;; Apply only on first load or new layout version; keep the user's own changes
  (if (and grp (or fresh (/= (vl-registry-read *altb-reg* "LayoutVer") *altb-layout-ver*)))
    (setq *altb-pending* T)))

(defun c:ALTBRESET (/ grp)
  (if (not (altb:group)) (altb:init))
  (altb:dock))

;; Load the ribbon plug-in once per AutoCAD session
(defun altb:netload (/ dll)
  (setq dll (strcat (altb:root) "\\Program\\ALRibbon.dll"))
  (if (and (findfile dll) (not (vl-bb-ref 'altb-netload)))
    (progn
      (vl-bb-set 'altb-netload T)
      (vla-sendcommand
        (vla-get-activedocument (vlax-get-acad-object))
        (strcat "(progn (setq altbfd (getvar \"FILEDIA\")) (setvar \"FILEDIA\" 0) "
                "(command \"_.NETLOAD\" \"" (vl-string-translate "\\" "/" dll) "\") "
                "(setvar \"FILEDIA\" altbfd) (princ)) ")))))

(vl-catch-all-apply 'altb:init nil)
(vl-catch-all-apply 'altb:netload nil)
;; Dock after loading has finished
(if *altb-pending*
  (progn
    (setq *altb-pending* nil)
    (vla-sendcommand (vla-get-activedocument (vlax-get-acad-object)) "(altb:dock) ")))
(princ)
