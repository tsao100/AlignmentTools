;;; ALToolBarSetup.lsp - load ALToolBar on first start and place its toolbars
;;; Command ALTBRESET: re-apply the default layout
(vl-load-com)

;; Increase after editing the layout table; users get it once on next start
(setq *altb-layout-ver* "3")

;; (key show position top left)   position: top bottom left right float
;; "main" / "rail" = 1st / 2nd toolbar in the cuix that is not ALDTool*
(setq *altb-layout*
  '(("main"     T   "bottom" 0   0)
    ("rail"     nil "left"   0   0)
    ("ALDTool1" nil "float"  200 200)
    ("ALDTool2" nil "float"  200 200)))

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

;; Never look up toolbars by (localized) name: walk the collection instead,
;; so the result does not depend on the language or code page.
(defun altb:toolbars (grp / name others out)
  (vlax-for tb (vla-get-toolbars grp)
    (setq name (vla-get-name tb))
    (if (wcmatch (strcase name) "ALDTOOL*")
      (setq out (cons (cons name tb) out))
      (setq others (append others (list tb)))))
  (if (car others) (setq out (cons (cons "main" (car others)) out)))
  (if (cadr others) (setq out (cons (cons "rail" (cadr others)) out)))
  out)

;; AutoCAD raises an error when docking to the side the toolbar is already on,
;; so check DockStatus first.
(defun altb:place (tb show pos top left / now side)
  (if show
    (progn
      (vla-put-visible tb :vlax-true)
      (setq now (vla-get-dockstatus tb))
      (if (= pos "float")
        (if (= now acToolbarFloating)
          (progn (vla-put-top tb top) (vla-put-left tb left))
          (vla-float tb top left 1))
        (progn
          (setq side (cond ((= pos "top") acToolbarDockTop)
                           ((= pos "bottom") acToolbarDockBottom)
                           ((= pos "left") acToolbarDockLeft)
                           (T acToolbarDockRight)))
          (if (/= now side) (vla-dock tb side)))))
    (vla-put-visible tb :vlax-false)))

(defun altb:apply (grp / all tb r)
  (setq all (altb:toolbars grp))
  (foreach item *altb-layout*
    (if (setq tb (cdr (assoc (car item) all)))
      (progn
        (setq r (vl-catch-all-apply 'altb:place (cons tb (cdr item))))
        (if (vl-catch-all-error-p r)
          (princ (strcat "\nALToolBar: " (vl-catch-all-error-message r)))))))
  (vl-registry-write *altb-reg* "LayoutVer" *altb-layout-ver*))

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
    (altb:apply grp)))

(defun c:ALTBRESET (/ grp)
  (if (setq grp (altb:group))
    (altb:apply grp)
    (altb:init))
  (princ))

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
(princ)