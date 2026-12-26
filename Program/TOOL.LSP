(if (not AL:T)
  (load (strcat (cond ((vl-registry-read "HKEY_CURRENT_USER\\SOFTWARE\\VB and VBA Program Settings\\AlignmentTools\\AppData" "Path")) ("D:")) "\\AlignmentTools\\Program\\I18n\\I18n.lsp") "")
) ;i18n: language engine (AL:T)
(defun getActiveProfile	()
  (vla-get-activeprofile
    (vla-get-profiles
      (vla-get-preferences (vlax-get-acad-object))
    )
  )
)

(defun Get2StartUpSuite(Profile FilesList / Item Count AppList Reg SNum)
	(setq Reg (strcat	"HKEY_CURRENT_USER\\" (vlax-product-key) "\\Profiles\\" Profile "\\Dialogs\\Appload\\Startup"))       
  (cond
    ((and
       (= (type Profile) 'STR)
       (= (type FilesList) 'LIST)
       )					;end and
     (setq SNum (1+ (atoi (vl-registry-read Reg "NumStartup"))))
     (repeat (setq Count (1- SNum))
       (setq AppList
	      (cons (strcase (findfile (vl-registry-read
					 Reg
					 (strcat (itoa Count)
						 "Startup"
					 )
				       )
			     )
		    )
		    AppList
	      )
       )
       (setq Count (1- Count))
     )					;end repeat

     (foreach Item FilesList
       (cond
          ((and (= (type Item) 'STR)
                (findfile Item)
                (/= "" (vl-filename-directory Item))
                (not (member (strcase (findfile Item)) AppList))
                (member (strcase (vl-filename-extension Item))
                  '(".LSP" ".ARX" ".FAS" ".VLX" ".DVB" ".DVX")
                )
            )				;end and
            (vl-registry-write Reg "NumStartup" (itoa SNum))
            (vl-registry-write Reg (strcat (itoa SNum) "Startup") Item)
            (setq SNum (1+ SNum))
          )
          (T
            (prompt
              "\nUncorrect file or file was added earlier to StartUpSuite. "
            )
          )
       )				;end cond
     )					;end foreach
    )
    (T (prompt "\nUncorrect data. "))
  )					;end cond
  (princ)
)					;end Get2StartUpSuite

;| 
(Get2StartUpSuite
  (getActiveProfile)
  '("D:\\AlignmentTools\\Program\\TOOL.LSP" "D:\\AlignmentTools\\Program\\AutoCAD 2014\\AlignmentTools.DVB")
) 
|;

;; Add Support File Search Paths  -  Lee Mac
;; Adds a list of Support File Search Paths, excluding duplicates and invalid paths.
;; lst - [lst] list of paths to add, e.g. '("C:\\Folder1" "C:\\Folder2" ... )
;; Returns: [str] "ACAD" Environment String following modification

(defun LM:sfsp+ ( lst )
    (   (lambda ( str lst )
            (if (setq lst
                    (vl-remove-if
                       '(lambda ( x )
                            (or (vl-string-search (strcase x) (strcase str))
                                (not (findfile x))
                            )
                        )
                        lst
                    )
                )
                (setenv "ACAD" (strcat str ";" (apply 'strcat (mapcar '(lambda ( x ) (strcat x ";")) lst))))
            )
        )
        (vl-string-right-trim ";" (getenv "ACAD"))
        (mapcar '(lambda ( x ) (vl-string-right-trim "\\" (vl-string-translate "/" "\\" x))) lst)
    )
)

(defun IsCUIXLoaded (cuiname / acad ui result)
  ;; cuiname = CUI name (NOT filename), e.g. "ALToolBar"
  (setq result nil)
  (setq acad (vlax-get-acad-object))
  (setq ui   (vla-get-menugroups acad))

  (vlax-for g ui
    (if (= (strcase (vla-get-name g))
           (strcase cuiname))
      (setq result T)
    )
  )
  result
)

(LM:SFSP+ (list (strcat (AL:Root) "\\Fonts"))) ;add font path
(if (= (getvar 'TRUSTEDPATHS) "")
  (setvar 'TRUSTEDPATHS (strcat (AL:Root) "\\Program;" (AL:Root) "\\Program\\SuperTools;" (AL:Root) "\\Program\\AutoCAD 2014"))) ;add trusted path
(command "-vbarun" "CheckGitHubUpdate")
(if (and (= (substr (getvar "ACADVER") 1 4) "19.1") (/= (getenv "USERNAME") "jack.tsao"))
	;(command "-vbarun" "setup")
  (princ "Ribbon Tools instead")
  (princ "Ribbon Tools instead")
)
;(command "-qnew")
(if (/= (getvar "acadver") "19.1s (LMS Tech)") (setvar "startmode" '0))
(setvar "startup" 0)
(setenv "Background" "0") ;Setup the color of drawing area Model space as black.
(setenv "Layout background" "0") ;Setup the color of drawing area Layout as black.
(setenv "DefaultFormatForSave" "60") ;Setup the file save format as AutoCAD 2013.
(setvar "shortcutmenu" '3) ;Set the mouse right-click as Enter when in draw mode.
(if (not (IsCUIXLoaded "ALToolBar")) (command "_.cuiload" (strcat (AL:Root) "/Program/ALToolBar.cuix")) ) ;Load ALToolBar.cuix
(princ)

;;; PURGE
(DEFUN c:ppu()
(COMMAND "-purge" "A" "" "N")
)

;;; Get setting from Registry
(defun GetSetting(appName Section key Default)
	(setq retVal (vl-registry-read (strcat "HKEY_CURRENT_USER\\SOFTWARE\\VB and VBA Program Settings\\" appName "\\" Section) key))
	(if retVal retval Default)
)

;;; Save setting to Registry
(defun SaveSetting(appName Section key keyValue)
	(vl-registry-write (strcat "HKEY_CURRENT_USER\\SOFTWARE\\VB and VBA Program Settings\\" appName "\\" Section) key keyValue)
)
;;;Example
;;;(SaveSetting "AlignmentTools" "PpData" "PaperNo" "4")
;;;(GetSetting "AlignmentTools" "PpData" "CtbNo" "1")

;(command "cuiload" (strcat (vl-string-subst "/" "\\" (GetSetting "AlignmentTools" "AppData" "Path" "D:")) "/AlignmentTools/Program/AlignmentTools.cuix"))


;;; 標座標
(DEFUN C:CO()
(setq pt1 (getpoint "Input the POINT: "))
(setq pt2 (getpoint "Input the TEXT position:"))
(setq b (getvar "dimdec"))
(COMMAND "leader" pt1 pt2 
	"A" (strcat "(" 
(rtos (car pt1) 2 b)
", "
(rtos (cadr pt1) 2 b)
")") ""
)
)

;;;  標日期
(defun c:sdate()
(setq pt1 (getpoint "Input insertion point: "))
(setq r (getvar "cdate"))
(setq s (rtos (fix r) 2 0))
(command "text" pt1 "" "" 
(strcat (substr s 1 4)
"/"
(substr s 5 2)
"/"
(substr s 7 2))))

;;;標時間
(defun c:stime()
(setq pt1 (getpoint "Input insertion point: "))
(setq r (getvar "cdate"))
(setq s (rtos (- r (fix r)) 2 6))
(command "text" pt1 "" "" 
(strcat (substr s 3 2)
":"
(substr s 5 2)
":"
(substr s 7 2))))

;;;標檔名
(defun c:sfile()
(setq pt1 (getpoint "Input insertion point: "))
(command "text" pt1 "" ""
(getvar "dwgname")))

;;;取座標
(DEFUN C:READCO()
(vl-file-delete (strcat (getenv "TEMP") "/co.txt"))
  (setvar "CMDECHO" '0) 
  (setq b '15)
  (setq c (getdist "Input the circle radius: \n"))
(setq a (open (strcat (getenv "TEMP") "/co.txt") "a"))
  (setq pt1 (getpoint "Input the POINT: \n"))
  (while pt1
  (command "circle" pt1 c)
  (write-line (strcat (rtos (car pt1) 2 b) (chr 9)
	(rtos (cadr pt1) 2 b)) a)
  (setq pt1 (getpoint "Input the POINT: \n")))
(close a)
(command "start" (strcat "notepad " (getenv "TEMP") "/co.txt"))

  (setvar "CMDECHO" '1) )
  
;;;取坡度
(defun c:getg()
(setq tellfrom (entsel))
(setq a (open (strcat (getenv "TEMP") "/co.txt") "a"))
  (while tellfrom
 (setq lineent (entget (car tellfrom))) 
(write-line (rtos (* (/ (- (caddr (assoc '10 lineent))
(caddr (assoc '11 lineent)))
(- (cadr (assoc '10 lineent))
(cadr (assoc '11 lineent)))) '100.0) 2 7) a)
(write-line (rtos (* (/ (- (caddr (assoc '10 lineent))
(caddr (assoc '11 lineent)))
(- (cadr (assoc '10 lineent))
(cadr (assoc '11 lineent)))) '100.0) 2 7) a)
(write-char '10 a)
(setq tellfrom (entsel))
)
(close a)
)

;;;取字串
(DEFUN C:READTEXT()
  (setvar "CMDECHO" '0) 
  (setq b 0)
(setq a (open (strcat (getenv "TEMP") "/co.txt") "a"))
  (setq ss (ssget))
  (while (< b (sslength ss))
  (if (assoc '1 (entget (ssname ss b)))
  	(progn
  		(write-line 
  			(strcat
;  			(rtos (caddr (assoc '10 (entget (ssname ss b)))) '2 '10) ;Y
;  			(chr 9)
  			(cdr (assoc '1 (entget (ssname ss b)))) ;TEXT 
  			)
  		a)
  	)
  )
  (setq b (1+ b)))
(close a)
(command "start" (strcat "notepad " (getenv "TEMP") "/co.txt"))
  (setvar "CMDECHO" '1) 
)

;;;取字串
(DEFUN C:RT()
  (setvar "CMDECHO" '0) 
  (setq b 0)
  (setq strTemp "")
(setq a (open (strcat (getenv "TEMP") "/co.txt") "a"))
  (setq ss (ssget))
  (while (< b (sslength ss))
  (if (assoc '1 (entget (ssname ss b)))
  	(progn
   			(setq strTemp (strcat
  			strTemp
  			(cdr (assoc '1 (entget (ssname ss b)))) ;TEXT 
  			))
  	)
  )
  (setq b (1+ b)))
  		(write-line 
  			(strcat
  			(getvar "dwgname") 
  			(chr 9)
  			strTemp)
  		a)
  
(close a)
;(command "start" "notepad c:/windows/temp/co.txt")
  (setvar "CMDECHO" '1) 
)

;;;標基鈑
(defun c:baseplate()
	(setq pt1 (getpoint (AL:T "prm.selectTheFirstPoint")))
	(setq pt2 (getpoint pt1 (AL:T "prm.selectTheSecondPoint")))
	(setq ang1 (angle pt1 pt2))
	(command "pline"
	(polar pt1 (+ ang1 '0.488692191) 0.325)
	(polar pt1 (+ ang1 '2.670353756) 0.076)
	(polar pt1 (+ ang1 '4.660029103) 0.153)
	(polar pt1 (+ ang1 '6.178465552) 0.351)
	"C")
)

(defun c:poffset()
(setq a (entsel))
(setq pt1 (getpoint))
(setq pt2 (getpoint))
(command "offset" 0.3 a pt1 "")
(command "offset" 1.2 a pt1 "")
(command "offset" 0.3 a pt2 "")
(command "offset" 1.2 a pt2 "")
(command "erase" a "")
)

;;;畫左右軌
(defun c:track()
  (setvar "CMDECHO" '0) 
(setq a (open (strcat (AL:Root) "/Output/center.txt") "r"))
(while (setq x1 (read-line a))
	(setq x1 (atof x1))
	(setq y1 (atof (read-line a)))
	(setq x2 (atof (read-line a)))
	(setq y2 (atof (read-line a)))
	(setq x3 (atof (read-line a)))
	(setq y3 (atof (read-line a)))
	(command "zoom" "c" (list x1 y1) '3)
	(command "regen")
	(command "offset" '0.7175 (list x1 y1) (list x2 y2) (list x1 y1) (list x3 y3) "")
	(command "erase" (list x1 y1) "")
)
(close a)
  (setvar "CMDECHO" '1) 
)

;;;畫基座
(defun c:Plinth()
  (setvar "CMDECHO" '0) 
(setq a (open (strcat (AL:Root) "/Output/center.txt") "r"))
(while (setq x1 (read-line a))
	(setq x1 (atof x1))
	(setq y1 (atof (read-line a)))
	(setq x2 (atof (read-line a)))
	(setq y2 (atof (read-line a)))
	(setq x3 (atof (read-line a)))
	(setq y3 (atof (read-line a)))
	(command "zoom" "c" (list x1 y1) '3)
	(command "regen")
	(command "offset" '0.3 (list x1 y1) (list x2 y2) (list x1 y1) (list x3 y3) "")
	(command "offset" '1.2 (list x1 y1) (list x2 y2) (list x1 y1) (list x3 y3) "")
	(command "erase" (list x1 y1) "")
)
(close a)
  (setvar "CMDECHO" '1) 
)

;;;畫間隔
(defun c:Gape()
  (setvar "CMDECHO" '0) 
(setq a (open (strcat (AL:Root) "/Output/plinth.txt") "r"))
(while (setq x1 (read-line a))
	(setq x1 (atof x1))
	(setq y1 (atof (read-line a)))
	(setq x2 (atof (read-line a)))
	(setq y2 (atof (read-line a)))
	(setq x3 (atof (read-line a)))
	(setq y3 (atof (read-line a)))
	(setq x4 (atof (read-line a)))
	(setq y4 (atof (read-line a)))
	(setq x5 (atof (read-line a)))
	(setq y5 (atof (read-line a)))
	(setq x6 (atof (read-line a)))
	(setq y6 (atof (read-line a)))
	(setq x7 (atof (read-line a)))
	(setq y7 (atof (read-line a)))
	(setq x8 (atof (read-line a)))
	(setq y8 (atof (read-line a)))
	(setq x9 (atof (read-line a)))
	(setq y9 (atof (read-line a)))
	(setq x10 (atof (read-line a)))
	(setq y10 (atof (read-line a)))
	(setq x11 (atof (read-line a)))
	(setq y11 (atof (read-line a)))
	(setq x12 (atof (read-line a)))
	(setq y12 (atof (read-line a)))
	(setq x13 (atof (read-line a)))
	(setq y13 (atof (read-line a)))
	(setq x14 (atof (read-line a)))
	(setq y14 (atof (read-line a)))
	(setq x15 (atof (read-line a)))
	(setq y15 (atof (read-line a)))
	(setq x16 (atof (read-line a)))
	(setq y16 (atof (read-line a)))
	(setq x17 (atof (read-line a)))
	(setq y17 (atof (read-line a)))
	(setq x18 (atof (read-line a)))
	(setq y18 (atof (read-line a)))
	(setq x19 (atof (read-line a)))
	(setq y19 (atof (read-line a)))
	(setq x20 (atof (read-line a)))
	(setq y20 (atof (read-line a)))
	(setq x21 (atof (read-line a)))
	(setq y21 (atof (read-line a)))
	(setq x22 (atof (read-line a)))
	(setq y22 (atof (read-line a)))
	(setq x23 (atof (read-line a)))
	(setq y23 (atof (read-line a)))
	(setq x24 (atof (read-line a)))
	(setq y24 (atof (read-line a)))
	(command "zoom" "c" (list x1 y1) '10)
	(command "regen")
	(command "line" (list x1 y1) (list x2 y2)  "")
	(command "line" (list x3 y3) (list x4 y4)  "")
	(command "trim" (list x1 y1) (list x3 y3)  ""
		(list x5 y5) (list x6 y6) (list x7 y7) (list x8 y8) "")
	(command "erase" (list x1 y1) (list x3 y3) "")
	(command "pline" (list x9 y9) (list x10 y10) (list x11 y11) (list x12 y12) "")
	(command "pline" (list x13 y13) (list x14 y14) (list x15 y15) (list x16 y16) "")
	(command "pline" (list x17 y17) (list x18 y18) (list x19 y19) (list x20 y20)  "")
	(command "pline" (list x21 y21) (list x22 y22) (list x23 y23) (list x24 y24)  "")
	
)
(close a)
  (setvar "CMDECHO" '1) 
)

(defun c:rscale()
  (setvar "CMDECHO" '0) 
	(setq pt1 (getpoint "\nFirst point: "))
	(setq pt2 (getpoint pt1 "\nFirst point: "))
	(command "line" pt1 pt2 "")
	(command "ucs" "ob" pt1)
	(command "erase" '(0 0) "")
	(command "plan" "")
	(command "zoom" "c" '(0 0) '47.844897)
  (setvar "CMDECHO" '1) 
)

;;;標示文字
(defun c:PText()
  (setvar "CMDECHO" '0) 
(setq a (open (strcat (AL:Root) "/Output/pno.txt") "r"))
(while (setq Justify (read-line a))
	(setq NoText (read-line a))
	(setq x1 (atof (read-line a)))
	(setq y1 (atof (read-line a)))
	(setq TextHeight (atof (read-line a)))
	(setq Azimuth (atof (read-line a)))
(command "text" "J" Justify (list x1 y1) TextHeight Azimuth NoText)
)
(close a)
  (setvar "CMDECHO" '1) 
)


;;;標示線
(defun TSC()
  (setvar "CMDECHO" '0) 
(setq a (open (strcat (AL:Root) "/Output/line.txt") "r"))
(while (setq x1 (read-line a))
	(setq x1 (atof x1))
	(setq y1 (atof (read-line a)))
	(setq x2 (atof (read-line a)))
	(setq y2 (atof (read-line a)))
	(setq x3 (atof (read-line a)))
	(setq y3 (atof (read-line a)))
(command "circle" (list x1 y1) '0.2)
(command "line" (list x1 y1) (list x2 y2) (list x3 y3) "")
)
(close a)
(setq a (open (strcat (AL:Root) "/Output/no.txt") "r"))
(while (setq Justify (read-line a))
	(setq NoText (read-line a))
	(setq x1 (atof (read-line a)))
	(setq y1 (atof (read-line a)))
	(setq TextHeight (atof (read-line a)))
	(setq Azimuth (atof (read-line a)))
(command "text" "J" Justify (list x1 y1) TextHeight Azimuth NoText)
)
(close a)
  (setvar "CMDECHO" '1) 
)
;;;百公尺標
(defun HD()
  (setvar "CMDECHO" '0) 
(setq a (open (strcat (AL:Root) "/Output/HDline.txt") "r"))
(while (setq x1 (read-line a))
	(setq x1 (atof x1))
	(setq y1 (atof (read-line a)))
	(setq x2 (atof (read-line a)))
	(setq y2 (atof (read-line a)))
(command "line" (list x1 y1) (list x2 y2) "")
)
(close a)
(setq a (open (strcat (AL:Root) "/Output/HDno.txt") "r"))
(while (setq Justify (read-line a))
	(setq NoText (read-line a))
	(setq x1 (atof (read-line a)))
	(setq y1 (atof (read-line a)))
	(setq TextHeight (atof (read-line a)))
	(setq Azimuth (atof (read-line a)))
(command "text" "J" Justify (list x1 y1) TextHeight Azimuth NoText)
)
(close a)
  (setvar "CMDECHO" '1) 
)

;;;標示曲線長度
(defun C:lcr()
  (setvar "CMDECHO" '0) 
(setq a (open (strcat (AL:Root) "/Output/lcr.txt") "r"))
(while (setq Justify (read-line a))
	(setq NoText (read-line a))
	(setq x1 (atof (read-line a)))
	(setq y1 (atof (read-line a)))
	(setq TextHeight (atof (read-line a)))
	(setq Azimuth (atof (read-line a)))
(command "text" "J" Justify (list x1 y1) TextHeight Azimuth NoText)
)
(close a)
  (setvar "CMDECHO" '1) 
)

;;;標示垂直線形
(defun vmark()
  (setvar "CMDECHO" '0) 
(setq a (open (strcat (AL:Root) "/Output/vmark.txt") "r"))
(while (setq mark (read-line a))
	(setq x1 (atof (read-line a)))
	(setq y1 (atof (read-line a)))
	(setq x2 (atof (read-line a)))
	(setq y2 (atof (read-line a)))
(command "insert" mark (list x1 y1) "" (list x2 y2))
)
(close a)
  (setvar "CMDECHO" '1) 
)

;;;標示垂直線形文字
(defun Vtext()
  (setvar "CMDECHO" '0) 
(setq a (open (strcat (AL:Root) "/Output/vtext.txt") "r"))
(while (setq Justify (read-line a))
	(setq NoText (read-line a))
	(setq x1 (atof (read-line a)))
	(setq y1 (atof (read-line a)))
	(setq TextHeight (atof (read-line a)))
	(setq Azimuth (atof (read-line a)))
(command "text" "J" Justify (list x1 y1) TextHeight Azimuth NoText)
)
(close a)
  (setvar "CMDECHO" '1) 
)

;;;全部標示
(defun c:HV()
  (setvar "CMDECHO" '0) 
	(TSC)
	(LCR)
	(HD)
	(VMARK)
	(VTEXT)
  (setvar "CMDECHO" '1) 
)

;;;接地系統標示
(defun c:ground()
  (setvar "CMDECHO" '0) 
(setq a (open (strcat (AL:Root) "/Output/ground.txt") "r"))
(command "Pline")
(while (setq x1 (read-line a))
	(setq x1 (atof x1))
	(setq y1 (atof (read-line a)))
(command (list x1 y1))
)
(command "")
(close a)
  (setvar "CMDECHO" '1) 
)

;;;導電軌標示
(defun c:cr()
  (setvar "CMDECHO" '0) 
(setq a (open (strcat (AL:Root) "/Output/cr.txt") "r"))
(setq mark (strcat "*" (AL:Root) "/Blocks/Endapproach.dwg"))
(while (setq x1 (read-line a))
	(setq x1 (atof x1))
	(setq y1 (atof (read-line a)))
	(setq x2 (atof (read-line a)))
	(setq y2 (atof (read-line a)))
	(setq x3 (atof (read-line a)))
	(setq y3 (atof (read-line a)))
	(setq x4 (atof (read-line a)))
	(setq y4 (atof (read-line a)))
(command "insert" mark (list x1 y1) "" (list x2 y2))
(command "insert" mark (list x3 y3) "" (list x4 y4))
	(setq pts (atoi (read-line a)))
	(setq count '0)
	(command "Pline")
	(while (< count pts)
		(setq x1 (atof (read-line a)))
		(setq y1 (atof (read-line a)))
		(command (list x1 y1))
		(setq count (+ 1 count))
	)
	(command "")
)
(close a)
  (setvar "CMDECHO" '1) 
)

;;;四合一圖
(defun c:FourInOne()
;  (setvar "CMDECHO" '0) 
(setq a (open (strcat (AL:Root) "/Output/4in1.txt") "r"))
(setq mark (strcat "*" (AL:Root) "/Blocks/4in1.dwg"))

(while (setq Plinth (read-line a))
	(setq Chainage (read-line a))
	(setq Start (read-line a))
	(setq End (read-line a))
(command "insert" mark '(0 0) "" '0)
(command "text" "s" "lsp" "J" "C" '(13161 19473) '700 '0 Plinth)
(command "change" '(13161 19473) "" "P" "C" "magenta" "")
(command "text" "s" "lsp" "J" "C" '(13161 18481) '500 '0 Chainage)
(command "change" '(13161 18481) "" "P" "C" "magenta" "")
)
(close a)
;  (setvar "CMDECHO" '1) 
)

(defun c:ixref()
(setq scalef (getreal (AL:T "prm.scale")))
(setq inspoint (getpoint (AL:T "prm.insertionPoint")))
(command "-xref" "A" (strcat (AL:Root) "/Blocks/AsBuiltFrame1.dwg") inspoint scalef scalef "")
)


;;;加入視景
(defun c:AddView()
(setq pt1 (getpoint (AL:T "prm.enterTheLowerLeftCorner")))
(setq pt2 (getpoint (AL:T "prm.enterTheUpperRightCorner")))
(setq offset (getdist pt1 (AL:T "prm.horizontalDistance")))
(setq offsetV (getdist pt1 (AL:T "prm.verticalDistance")))
(setq a (getint (AL:T "prm.enterTheStartingViewNumber")))
(setq pages (getint (AL:T "prm.enterTheEndingViewNumber")))
(setq count '0)
(setq i '0)
(setq j '0)
	(while (<= a pages)

		(command "view" "w" (format a "000") 
		(list (+ (* offset i) (car pt1)) (+ (* offsetV j) (cadr pt1)))
		(list (+ (* offset i) (car pt2)) (+ (* offsetV j) (cadr pt2)))
		)
		(setq a (+ 1 a))
		(setq i (+ 1 i))
		(setq count (+ 1 count))
		(if (= i '10) (progn
			(setq i '0)
			(setq j (- j 1))
		))
	)
)

(defun c:DelView()
	(command "view" "d" "*")
	(princ "\nAll view(s) deleted")
	(princ)
)

(defun c:bplot()
	(setq a (getint "\nEnter Start Page Number: "))
	(setq pages (getint "\nEnter End Page Number: "))
        
	(while (<= a pages)
                (command "zoom" "E")
                (command "-view" "R" (itoa a))
		(setq viewent (tblsearch "View" (itoa a)))
		(setq Cpoint (cdr (assoc '10 viewent)))
		(setq vwidth (cdr (assoc '41 viewent)))
		(setq vheight (cdr (assoc '40 viewent)))
		(setq BLpoint (list (- (car cpoint) (/ vwidth 2.0)) (- (cadr cpoint) (/ vheight 2.0))))
		(setq TRpoint (list (+ (car cpoint) (- (/ vwidth 2.0) 90.0)) (+ (cadr cpoint) (/ vheight 2.0))))
		
                (if (= (getvar "tilemode") '0) (command "mview" "on" "w" BLpoint TRpoint "" ))
		(command "plot" "y" "" "HP LaserJet 8150 Series.pc3" "A3" "M" "" "" "v" (itoa a) "1=2.137" "15,2.2" "y" "A3-\U+4FE1\U+7FA9.ctb" "y" "" "" "" "" "" "y")
		(if (= (getvar "tilemode") '0) (command "mview" "off" "w" BLpoint TRpoint "" "y"))
		(setq a (+ 1 a))
	)
)

(defun format(a str)
		(setq xstr (itoa a))
		(if (< (strlen xstr) (strlen str))
		(while (< (strlen xstr) (strlen str))
			(setq xstr (strcat "0" xstr))
		) xstr)
)

(defun c:bplotA4()
	(setq a (getint "\nEnter Start Page Number: "))
	(setq pages (getint "\nEnter End Page Number: "))
        
	(while (<= a pages)
                (command "zoom" "E")
                (command "-view" "R" (itoa a))
		(setq viewent (tblsearch "View" (itoa a)))
		(setq Cpoint (cdr (assoc '10 viewent)))
		(setq vwidth (cdr (assoc '41 viewent)))
		(setq vheight (cdr (assoc '40 viewent)))
		(setq BLpoint (list (- (car cpoint) (/ vwidth 2.0)) (- (cadr cpoint) (/ vheight 2.0))))
		(setq TRpoint (list (+ (car cpoint) (- (/ vwidth 2.0) 90.0)) (+ (cadr cpoint) (/ vheight 2.0))))		                
                
                (if (= (getvar "tilemode") '0) (command "mview" "on" "w" TRpoint BLpoint "" ))
                (command "plot" "y" "" "HP LaserJet 8150 Series.pc3" "A4" "M" "" "" "v" (itoa a) "1=3.022" "12.5,1.1" "y" "A3-\U+4FE1\U+7FA9.ctb" "y" "" "" "" "" "" "y")
		(if (= (getvar "tilemode") '0) (command "mview" "off" "w" TRpoint BLpoint "" "y"))
		(setq a (+ 1 a))
	)
                
)
(defun c:bplotA1()
	(setq a (getint "\nEnter Start Page Number: "))
	(setq pages (getint "\nEnter End Page Number: "))
        
	(while (<= a pages)
                (command "zoom" "E")
                (command "-view" "R" (itoa a))
		(setq viewent (tblsearch "View" (itoa a)))
		(setq Cpoint (cdr (assoc '10 viewent)))
		(setq vwidth (cdr (assoc '41 viewent)))
		(setq vheight (cdr (assoc '40 viewent)))
		(setq BLpoint (list (- (car cpoint) (/ vwidth 2.0)) (- (cadr cpoint) (/ vheight 2.0))))
		(setq TRpoint (list (+ (car cpoint) (- (/ vwidth 2.0) 90.0)) (+ (cadr cpoint) (/ vheight 2.0))))		                
                
                (if (= (getvar "tilemode") '0) (command "mview" "on" "w" TRpoint BLpoint "" ))
                (command "-plot" "y" "" "HP DesignJet 500PS 42 by HP.pc3" "" "M" "" "" "v" a "1=1" "17.5,4.5" "y" "A1-\U+4FE1\U+7FA9 .ctb" "y" "" "" "" "" "" "y")
		(if (= (getvar "tilemode") '0) (command "mview" "off" "w" TRpoint BLpoint "" "y"))
		(setq a (+ 1 a))
	)
                
)
(defun c:bplot2()

(command "-plot" "y" "" "HP LaserJet 8150 Series.pc3" "A4" "" "" "" "W" "0,0" "820,560" "F" "" "y" "A3 Dubai Black.ctb"  "y" "" "" "" "" "" "")
)

(defun c:bplot3()
(setq ss (ssget "X" '((2 . 
"A$C61AC6326"   ;<----------圖框的圖塊名稱------------------
))))
	(setq a 0)
	(setq pages (sslength ss))
	
	(setq f (open (strcat (AL:Root) "/Output/plotlist.txt") "a"))
	(write-line (strcat (itoa pages) " pages " (getvar "dwgname")) f)
  (close f)
  
	(while (<= a pages)
		(setq b "")
		(setq pt1 (cdr (assoc '10 (entget (ssname ss a)))))
		(setq pt1 (list (+ (car pt1) '0.375) (- (cadr pt1) '0.750)) )
		(setq ScaleFactor (cdr (assoc '41 (entget (ssname ss a)))))
		(setq pt2 (list (- (car pt1) '21) (+ (cadr pt1) '14.85)) )
		(setq scaleText "1=0.05109") ;(strcat "1=" (rtos (* '2 ScaleFactor)))
		(command "plot" "y" "" 
		"DWG To PDF.pc3"							; "Canon iR8500 PCL5e"<---------印表機的名稱--------------
		"ISO expand A3 (297.00 x 420.00 \U+516C\U+91D0)"  ; "ISO expand A3 (297.00 x 420.00 公釐)" "A3"<-----------紙的名稱--------------
		"M" "L" "" "w" pt1 pt2 "F" "C" "y" 
		"60906 Circular Line.ctb" ;			"A3-信義 - 複製.ctb" <--------出圖型式表---------------
		"y" ""
		(strcat 			
		(strcat (AL:Root) "\\Plot\\") 		;<------------輸出的資料夾位置----------------	
		(vl-filename-base (getvar "dwgname")) "-" 
		(repeat (- 3 (strlen (itoa (+ a 1)))) (setq b (strcat b "0")))
		(itoa (+ a 1))
		".pdf") "" "y")
		(setq a (+ 1 a))
	)
			
)

(defun c:bplot4()
(setq ss (ssget "X" '((2 . 
"A$C61AC6326"   ;<----------圖框的圖塊名稱------------------
))))
	(setq a 0)
	(setq pages (sslength ss))
	
	(setq f (open (strcat (AL:Root) "/Output/plotlist.txt") "a"))
	(write-line (strcat (itoa pages) " pages " (getvar "dwgname")) f)
  (close f)
  
	(while (<= a pages)
		(setq b "")
		(setq pt1 (cdr (assoc '10 (entget (ssname ss a)))))
		(setq pt1 (list (+ (car pt1) '0.375) (- (cadr pt1) '0.750)) )
		(setq ScaleFactor (cdr (assoc '41 (entget (ssname ss a)))))
		(setq pt2 (list (- (car pt1) '21) (+ (cadr pt1) '14.85)) )
		(setq scaleText "1=0.05109") ;(strcat "1=" (rtos (* '2 ScaleFactor)))
		(command "plot" "y" "" 
		"Canon iR8500 PCL5e"							;"DWG To PDF.pc3" <---------印表機的名稱--------------
		"A3" ; "ISO expand A3 (297.00 x 420.00 公釐)"<-----------紙的名稱--------------
		"M" "L" "" "w" pt1 pt2 "F" "C" "y" 
		"60906 Circular Line.ctb" ;			"A3-信義 - 複製.ctb" <--------出圖型式表---------------
		"y" "" "N"
		 "N" "y")
		(setq a (+ 1 a))
	)
			
)

(defun c:bplot5()
(if (= (getvar "tilemode") '1)
	(setq ss (ssget "X" '((2 . "BPlotFrame" ) (410 . "Model"))))  													 ;<----------圖框的圖塊名稱------------------
	(setq ss (ssget "X" '((2 . "BPlotFrame" ) (-4 . "<NOT")(410 . "Model") (-4 . "NOT>"))))  ;<----------圖框的圖塊名稱------------------
)

	(setq PrinterName "DWG To PDF.pc3")												; "Canon iR8500 PCL5e"<---------印表機的名稱--------------
	(setq PaperName "ISO expand A3 (297.00 x 420.00 \U+516C\U+91D0)")  	; "ISO expand A3 (297.00 x 420.00 公釐)" "A3"<-----------紙的名稱--------------
	(setq CTBName "60906 Circular Line.ctb") 									;			"A3-信義 - 複製.ctb" <--------出圖型式表---------------
	(setq PathName (strcat (AL:Root) "\\Plot\\")) 	;<------------輸出的資料夾位置----------------
	(setq a 0)
	(setq pages (sslength ss))
	
	(setq f (open (strcat (AL:Root) "/Output/plotlist.txt") "a"))
	(write-line (strcat (itoa pages) " pages " (getvar "dwgname")) f)
  (close f)
  
	(while (<= a pages)
		(setq b "")
		(setq pt1 (cdr (assoc '10 (entget (ssname ss a)))))
		(setq ScaleFactor (cdr (assoc '41 (entget (ssname ss a)))))
		(setq pt2 (list (+ (car pt1) (* 840.0 ScaleFactor)) (+ (cadr pt1) (* 594.0 ScaleFactor))) )
		(setq scaleText "1=0.05109") ;(strcat "1=" (rtos (* '2 ScaleFactor)))
		(if (= (getvar "tilemode") '1)
			(command "plot" "y" "" 			PrinterName			PaperName			"M" "L" "" "w" pt1 pt2 "F" "C" "y" 			CTBName			"y" ""		
			(strcat 			
			PathName	
			(vl-filename-base (getvar "dwgname")) "-" 
			(repeat (- 3 (strlen (itoa (+ a 1)))) (setq b (strcat b "0")))
			(itoa (+ a 1))
			".pdf") "" "y")
			
			(command "plot" "y" "" 			PrinterName			PaperName			"M" "L" "" "w" pt1 pt2 "F" "C" "y" 			CTBName
			"y" "" "" ""	
			(strcat 			
			PathName	
			(vl-filename-base (getvar "dwgname")) "-" 
			(repeat (- 3 (strlen (itoa (+ a 1)))) (setq b (strcat b "0")))
			(itoa (+ a 1))
			".pdf") "" "y"))
					
		(setq a (+ 1 a))
	)
(princ)			
)

(defun c:bplot6()
(if (= (getvar "tilemode") '1)
	(setq ss (ssget "X" '((2 . "BPlotFrame" ) (410 . "Model"))))  													 ;<----------圖框的圖塊名稱------------------
	(setq ss (ssget "X" '((2 . "BPlotFrame" ) (-4 . "<NOT")(410 . "Model") (-4 . "NOT>"))))  ;<----------圖框的圖塊名稱------------------
)

	(setq PrinterName "Canon iR8500 PCL5e")												; "Canon iR8500 PCL5e"<---------印表機的名稱--------------
	(setq PaperName "A3")  	; "ISO expand A3 (297.00 x 420.00 公釐)" "A3"<-----------紙的名稱--------------
	(setq CTBName "60906 Circular Line.ctb") 									;			"A3-信義 - 複製.ctb" <--------出圖型式表---------------
	(setq a 0)
	(setq pages (sslength ss))
	
	(setq f (open (strcat (AL:Root) "/Output/plotlist.txt") "a"))
	(write-line (strcat (itoa pages) " pages " (getvar "dwgname")) f)
  (close f)
  
	(while (<= a pages)
		(setq b "")
		(setq pt1 (cdr (assoc '10 (entget (ssname ss a)))))
		(setq ScaleFactor (cdr (assoc '41 (entget (ssname ss a)))))
		(setq pt2 (list (+ (car pt1) (* 840.0 ScaleFactor)) (+ (cadr pt1) (* 594.0 ScaleFactor))) )
		(setq scaleText "1=0.05109") ;(strcat "1=" (rtos (* '2 ScaleFactor)))
		(if (= (getvar "tilemode") '1)
			(command "plot" "y" "" 
			PrinterName
			PaperName
			"M" "L" "" "w" pt1 pt2 "F" "C" "y" 
			CTBName
			"y" "" "N"
			 "N" "y")
			 
			(command "plot" "y" "" 
			PrinterName
			PaperName
			"M" "L" "" "w" pt1 pt2 "F" "C" "y" 
			CTBName
			"y" "" "N"
			 "N" "" "" "y"))
					
		(setq a (+ 1 a))
	)
(princ)			
)




(defun c:pp()
	(if (findfile (strcat (getenv "PrinterStyleSheetDir") "\\A1-\U+4FE1\U+7FA9.ctb"))
		"" (alert (AL:T "msg.a1CtbIsMissingOr")))
	(if (findfile (strcat (getenv "PrinterStyleSheetDir") "\\A3-\U+4FE1\U+7FA9.ctb"))
		"" (alert (AL:T "msg.a3CtbIsMissingA3")))

	(setq PaperList '("ISO expand A3 (297.00 x 420.00 \U+516C\U+91D0)" "ISO expand A1 (594.00 x 841.00 \U+516C\U+91D0)" ))
	(setq CtbList '("A3-\U+4FE1\U+7FA9.ctb" "A1-\U+4FE1\U+7FA9.ctb" "60906 Circular Line.ctb" "" ))
	(setq a (getint "\nEnter Start Page Number: "))
	(setq pages (getint "\nEnter End Page Number: "))
	(listElement PaperList)
	(setq PaperNo (atoi (GetSetting "AlignmentTools" "PpData" "PaperNo" "1")))
  	(if (>= PaperNo (length PaperList)) (setq PaperNo '0)) ;avoid PaperNo greater then length of PaperList
	(setq PaperNo (getint (strcat (AL:T "prm.selectThePaperEnterA") (itoa PaperNo) ". " (nth (1- PaperNo) PaperList) ">: ")))
	(setq PaperNo (if PaperNo PaperNo (atoi (GetSetting "AlignmentTools" "PpData" "PaperNo" "1"))))
	(listElement CtbList)
	(setq ctbNo (atoi (GetSetting "AlignmentTools" "PpData" "CtbNo" "1")))
	(setq ctbNo (getint (strcat (AL:T "prm.selectTheCtbFileEnter") (itoa ctbNo) ". " (nth (1- ctbNo) CtbList) ">: ")))
	(setq ctbNo (if ctbNo ctbNo (atoi (GetSetting "AlignmentTools" "PpData" "ctbNo" "1"))))
	(SaveSetting "AlignmentTools" "PpData" "PaperNo" (itoa PaperNo))
	(SaveSetting "AlignmentTools" "PpData" "CtbNo" (itoa CtbNo))
	(while (<= a pages)
		(setq b "")
		(setq viewent (tblsearch "View" (format a "000")))
		(setq Cpoint (cdr (assoc '10 viewent)))
		(setq vwidth (cdr (assoc '41 viewent)))
		(setq vheight (cdr (assoc '40 viewent)))
		(setq BLpoint (list (- (car cpoint) (/ vwidth 2.0)) (- (cadr cpoint) (/ vheight 2.0))))
		(setq TRpoint (list (+ (car cpoint) (/ vwidth 2.0)) (+ (cadr cpoint) (/ vheight 2.0))))
		(if (= (getvar "tilemode") '0) (command "mview" "on" "w" BLpoint TRpoint "" ))
		(command "plot" "y" "" "DWG To PDF.pc3" (nth (1- PaperNo) PaperList) "M" "L" "" "v" (format a "000") "F" "C" "y" (nth (1- ctbNo) CtbList) "y" "" "" ""
		(strcat (strcat (AL:Root) "\\Plot\\") (vl-filename-base (getvar "dwgname")) "-" 
			(format a "000")
			".pdf")
		 "" "y")
		(if (= (getvar "tilemode") '0) (command "mview" "off" "w" BLpoint TRpoint "" "y"))
		(setq a (+ 1 a))
	)
)

(defun listElement(PaperList)
(setq i '1)
(foreach  e PaperList
	(progn
	(princ (strcat "\n" (itoa i) ". " e))
	(setq i (+ 1 i))
	)))



(defun c:bplot511A3()
	(setq a (getint "\nEnter Start Page Number: "))
	(setq pages (getint "\nEnter End Page Number: "))
	(while (<= a pages)
		(setq viewent (tblsearch "View" (itoa a)))
		(setq Cpoint (cdr (assoc '10 viewent)))
		(setq vwidth (cdr (assoc '41 viewent)))
		(setq vheight (cdr (assoc '40 viewent)))
		(setq BLpoint (list (- (car cpoint) (/ vwidth 2.0)) (- (cadr cpoint) (/ vheight 2.0))))
		(setq TRpoint (list (+ (car cpoint) (/ vwidth 2.0)) (+ (cadr cpoint) (/ vheight 2.0))))
		(if (= (getvar "tilemode") '0) (command "mview" "on" "w" BLpoint TRpoint "" ))
		(command "plot" "y" "" "HP LaserJet 8150 Series.pc3" "A3" "M" "" "" "v" (itoa a) "1=2.137" "15,2.2" "y" "CD511.ctb" "y" "" "" "" "" "" "y")
		(if (= (getvar "tilemode") '0) (command "mview" "off" "w" BLpoint TRpoint "" "y"))
		(setq a (+ 1 a))
	)
)

;;;Dubai 圖檔印成PDF
(defun c:bplotpdfdubai()
(command "-plot" "y" "" "Adobe PDF.pc3" "A4" "" "" "" "W" "0,0" "820,560" "F" "" "y" "A3 Dubai Color.ctb"  "y" "" "" "" "" "" "")
)


;;;CD511 A1 圖列印
(defun c:bplot511A1()
	(setq a (getint "\nEnter Start Page Number: "))
	(setq pages (getint "\nEnter End Page Number: "))
	(while (<= a pages)
		(setq viewent (tblsearch "View" (itoa a)))
		(setq Cpoint (cdr (assoc '10 viewent)))
		(setq vwidth (cdr (assoc '41 viewent)))
		(setq vheight (cdr (assoc '40 viewent)))
		(setq BLpoint (list (- (car cpoint) (/ vwidth 2.0)) (- (cadr cpoint) (/ vheight 2.0))))
		(setq TRpoint (list (+ (car cpoint) (/ vwidth 2.0)) (+ (cadr cpoint) (/ vheight 2.0))))
		(if (= (getvar "tilemode") '0) (command "mview" "on" "w" BLpoint TRpoint "" ))
		(command "plot" "y" "" "DesignJet 500 (C7770B).pc3" "\U+8F03\U+5927\U+5C3A\U+5BF8\U+FF1AISO A1  (landscape)" "M" "L" "" "v" (itoa a) "1=1" "25,0" "y" "A1-4in1.ctb" "y" "" "" "" "" "" "y")
		(if (= (getvar "tilemode") '0) (command "mview" "off" "w" BLpoint TRpoint "" "y"))
		(setq a (+ 1 a))
	)
)

(defun c:bplot41()
	(setq a (getint "\nEnter Start Page Number: "))
	(setq pages (getint "\nEnter End Page Number: "))
	(while (<= a pages)
		(setq viewent (tblsearch "View" (itoa a)))
		(setq Cpoint (cdr (assoc '10 viewent)))
		(setq vwidth (cdr (assoc '41 viewent)))
		(setq vheight (cdr (assoc '40 viewent)))
		(setq BLpoint (list (- (car cpoint) (/ vwidth 2.0)) (- (cadr cpoint) (/ vheight 2.0))))
		(setq TRpoint (list (+ (car cpoint) (/ vwidth 2.0)) (+ (cadr cpoint) (/ vheight 2.0))))
		(if (= (getvar "tilemode") '0) (command "mview" "on" "w" BLpoint TRpoint "" ))
		(command "plot" "y" "" "HP LaserJet 8150 Series.pc3" "A3" "M" "" "" "v" (itoa a) "1=160.275" "15,2.2" "y" "CD511.ctb" "y" "" "" "" "" "" "y")
		(if (= (getvar "tilemode") '0) (command "mview" "off" "w" BLpoint TRpoint "" "y"))
		(setq a (+ 1 a))
	)
)

(defun c:bplot14()
	(setq a (getint "\nEnter Start Page Number: "))
	(setq pages (getint "\nEnter End Page Number: "))
	(while (<= a pages)
		(setq viewent (tblsearch "View" (itoa a)))
		(setq Cpoint (cdr (assoc '10 viewent)))
		(setq vwidth (cdr (assoc '41 viewent)))
		(setq vheight (cdr (assoc '40 viewent)))
		(setq BLpoint (list (- (car cpoint) (/ vwidth 2.0)) (- (cadr cpoint) (/ vheight 2.0))))
		(setq TRpoint (list (+ (car cpoint) (/ vwidth 2.0)) (+ (cadr cpoint) (/ vheight 2.0))))
		(command "mview" "on" "w" BLpoint TRpoint "" )
		(command "plot" "v" (itoa a) "0")
		(command "mview" "off" "w" BLpoint TRpoint "" "y")
		(setq a (+ 1 a))
	)
)

;;;取得圖說上所有文字
(DEFUN C:GetDoc()
  (setvar "CMDECHO" '0) 
  (setq b 0)
(setq a (open (strcat (AL:Root) "/Output/co.txt") "a"))
  (setq ss (ssget))
  (while (< b (sslength ss))
  (if (assoc '1 (entget (ssname ss b)))
  	(progn
  		(write-line 
  			(strcat
  			(rtos (cadr (assoc '10 (entget (ssname ss b)))) '2 '10)  ;X
  			(chr 9)
  			(rtos (caddr (assoc '10 (entget (ssname ss b)))) '2 '10) ;Y
  			(chr 9)
  			(cdr (assoc '1 (entget (ssname ss b)))) ;TEXT 
  			(chr 9)
  			(cdr (assoc '8 (entget (ssname ss b)))) ;Layer 
  			(chr 9)
  			(cdr (assoc '7 (entget (ssname ss b)))) ;Style
  			(chr 9)
  			(rtos (cdr (assoc '40 (entget (ssname ss b)))) '2 '10) ;Height
  			(chr 9)
  			(rtos (cdr (assoc '50 (entget (ssname ss b)))) '2 '10) ;Angle radians
  			(chr 9)
  			(if (assoc '62 (entget (ssname ss b)))
  			(rtos (cdr (assoc '62 (entget (ssname ss b)))) '2 '10) "") ;color
  			(chr 9)
  			(rtos (cdr (assoc '72 (entget (ssname ss b)))) '2 '10) ;HorizontalAlignment
  			(chr 9)
  			(rtos (cdr (assoc '73 (entget (ssname ss b)))) '2 '10) ;VerticalAlignment
  			(chr 9)
  			(rtos (cdr (assoc '41 (entget (ssname ss b)))) '2 '10) ;scalefactor
  			(chr 9)
  			(rtos (cadr (assoc '11 (entget (ssname ss b)))) '2 '10)  ;X2
  			(chr 9)
  			(rtos (caddr (assoc '11 (entget (ssname ss b)))) '2 '10) ;Y2
  			)
  		a)
  	)
  )
  (setq b (1+ b)))
(close a)
(command "start" "notepad \"D:\\AlignmentTools\\Output\\co.txt\"")
  (setvar "CMDECHO" '1) 
)

;;;;;;;;;;改張數或圖號;;;;;;;;;;
(defun c:ctitle()
	(setq choice (getstring "name/sheet/dwg/:"))
	(if (or (= choice "name") (= choice "NAME") (= choice "n") (= choice "N"))
	    (name))
	(if (or (= choice "sheet") (= choice "SHEET") (= choice "s") (= choice "S"))
	    (sheetno))
	(if (or (= choice "dwg") (= choice "DWG") (= choice "d") (= choice "D"))
	    (drgno)))
(defun name()
	(setq p2 (getpoint (AL:T "prm.upperRightCorner")))
	(setq p1 (getcorner p2 (AL:T "prm.lowerLeftCorner")))
	(setq offset (getdist p1 (AL:T "prm.offset")))
	(setq prestr (getstring (AL:T "prm.prefixValue")))
	(setq TOTAL (getINT (AL:T "prm.totalNumberOfSheets")))
	(setq B (getINT (AL:T "prm.startingSheetNumber")))
	(setq a '0)
	(while (< a total)
		(command "zoom" "c" (list (+ (car p1) (* a offset)) (cadr p1)) '100)
		(command "attedit"
			""
			""
			""
			""
			(list (+ (car p2) (* a offset)) (cadr p2))
			(list (+ (car p1) (* a offset)) (cadr p1))
			""
			"v"
			"r"
			prestr
			""			
		)
		(setq a (1+ a))
	)
)
(defun sheetno()
	(setq p2 (getpoint (AL:T "prm.upperRightCorner")))
	(setq p1 (getcorner p2 (AL:T "prm.lowerLeftCorner")))
	(setq offset (getdist p1 (AL:T "prm.offset")))
	(setq TOTAL (getINT (AL:T "prm.totalNumberOfSheets")))
	(setq B (getINT (AL:T "prm.startingSheetNumber")))
	(setq a '0)
	(while (< a total)
		(command "zoom" "c" (list (+ (car p1) (* a offset)) (cadr p1)) '100)
		(command "attedit"
			""
			""
			""
			""
			(list (+ (car p2) (* a offset)) (cadr p2))
			(list (+ (car p1) (* a offset)) (cadr p1))
			""
			"v"
			"r"
			(strcat "SHEET " (itoa (+ B  a)) " OF " (itoa total))
			""			
		)
		(setq a (1+ a))
	)
)
(defun drgno()
	(setq p2 (getpoint (AL:T "prm.upperRightCorner")))
	(setq p1 (getcorner p2 (AL:T "prm.lowerLeftCorner")))
	(setq offset (getdist p1 (AL:T "prm.offset")))
	(setq prestr (getstring (AL:T "prm.prefixValue")))
	(setq TOTAL (getINT (AL:T "prm.totalNumberOfSheets")))
	(setq B (getINT (AL:T "prm.startingSheetNumber")))
	(setq a '0)
	(while (< a total)
		(command "zoom" "c" (list (+ (car p1) (* a offset)) (cadr p1)) '100)
		(command "attedit"
			""
			""
			""
			""
			(list (+ (car p2) (* a offset)) (cadr p2))
			(list (+ (car p1) (* a offset)) (cadr p1))
			""
			"v"
			"r"
			(IF (< (+ A B) '9) (strcat prestr "0" (itoa (+ B  a))) (strcat prestr (itoa (+ B a))))
			""			
		)
		(setq a (1+ a))
	)
)

;;;以同樣之插入屬性(插入點及角度)插入其他圖塊
(defun c:attblock()
  (setvar "CMDECHO" '0) 
	(setq ss (ssget))
	(setq blockname (getstring (AL:T "prm.blockName")))
	(setq b '0)
  (while (< b (sslength ss))
	(setq a (entget (ssname ss b)))
	(setq inspoint (cdr (assoc '10 a)))	
	(setq insangle (* (/ (cdr (assoc '50 a)) 3.1415926535) 180.0))
	(command "insert" blockname inspoint "" "" insangle)
	(setq b (1+ b))
  )
  (setvar "CMDECHO" '1) 
)

(defun c:attblock1()
  (setvar "CMDECHO" '0) 
	(setq ss (ssget))
	(setq blockname (getstring (AL:T "prm.blockName")))
	(setq b '0)
  (while (< b (sslength ss))
	(setq a (entget (ssname ss b)))
	(setq pt1 (assoc '10 a))
	(setq temp (cdr (member pt1 a)))
	(setq pt2 (assoc '10 temp))
	(setq temp (cdr (member pt2 temp)))
	(setq pt3 (assoc '10 temp))
	(setq temp (cdr (member pt3 temp)))
	(setq pt4 (assoc '10 temp))
	(setq pt1 (cdr pt1))
	(setq pt2 (cdr pt2))
	(setq pt3 (cdr pt3))
	(setq pt4 (cdr pt4))
	(setq inspoint (list (/ (+ (car pt1) (car pt3)) 2.0)
				(/ (+ (cadr pt1) (cadr pt3)) 2.0)))
	(if (> (distance pt1 pt2) 0.5)	
		(setq insangle (angle pt1 pt4))
		(setq insangle (angle pt1 pt2))
	)
	(setq insangle (* (/ insangle 3.1415926535) 180))
	(command "insert" blockname inspoint "" "" insangle)
	(setq b (1+ b))
  )
  (setvar "CMDECHO" '1) 
)

(defun c:bored()
(command "ucs" "o" '(44.0 0))
(command "rectangle" '(0 0) '(42.0 29.7))
(setq a '0)
(while (<= a '3)
	(command "line" (list (+ 1.5 (* a 13.0)) 0.85) (list (+ 1.5 (* a 13.0)) '28.85) "")
	(setq a (+ 1 a))
)
(setq b '0)
(while (<= b '2)
	(command "line" (list  1.5 (+ 0.85 (* b 14.0))) (list '40.5 (+ 0.85 (* b 14.0))) "")
	(setq b (+ 1 b))
)
(setq a '1)
(while (<= a '3)
	(setq b '1)
	(while (<= b '2)
		(command "ucs" "o"
			(list (- (* a '13) 5) (- (* b '14) 6))
		)
		(drawcar '130)
		(command "ucs" "p")
		(setq b (+ 1 b)))
	(setq a (+ 1 a)))
)

(defun drawcar(cant TR THROW)
(command "zoom" "c" '(0.0 0.0) '10)
;(command "pan" '(0 0) '(0.0196 -2.6223))
(if (= cant 0)
	(progn
	(command "line" '(0 0) '(0.7535 0) "")
		(command "line"
		(list -0.75350 0.10000 )
		(list -0.85359 0.10000)
		(list -0.75350 0.00000 )
		(list -0.75350 0.38321 )
		(list -0.55177 0.38321) "")
		(command "text" '(-0.7535 0.47321) '0.1 "" (rtos TR 2 3))
		(command "line"
		(list 0.7535  0.10000 )
		(list 0.65341 0.10000)
		(list 0.7535  0.00000 )
		(list 0.7535  0.38321 )
		(list 0.95523 0.38321) "")
		(command "text" '(0.7535 0.47321) '0.1 "" (rtos TR 2 3))
	)
	(if (minusp cant)
		(progn
		(command "line"
			(list '0 (/ (abs cant) 2.0 1000.0))
			(list '0.7535 (/ (abs cant) 1000.0)) "")
		(command "line"
		(list 0.7535 (+ 0.10000 (/ (abs cant) 1000.0)))
		(list 0.65341 (+ 0.10000 (/ (abs cant) 1000.0)))
		(list 0.7535 (+ 0.00000 (/ (abs cant) 1000.0)))
		(list 0.7535 (+ 0.38321 (/ (abs cant) 1000.0)))
		(list 0.95523 (+ 0.38321 (/ (abs cant) 1000.0))) "")
		(command "text" (list 0.7535 (+ 0.47321 (/ (abs cant) 1000.0))) '0.1 "" (rtos (+ TR (/ (abs cant) 1000.0)) 2 3))
		(command "line"
		(list -0.75350 0.10000 )
		(list -0.85359 0.10000)
		(list -0.75350 0.00000 )
		(list -0.75350 0.38321 )
		(list -0.55177 0.38321) "")
		(command "text" '(-0.7535 0.47321) '0.1 "" (rtos TR 2 3))
		)
		(progn
		(command "line"
		(list '0 (/ (abs cant) 2.0 1000.0))
		'(0.7535 0) "")
		(command "line"
		(list -0.75350 (+ 0.10000 (/ (abs cant) 1000.0)))
		(list -0.85359 (+ 0.10000 (/ (abs cant) 1000.0)))
		(list -0.75350 (+ 0.00000 (/ (abs cant) 1000.0)))
		(list -0.75350 (+ 0.38321 (/ (abs cant) 1000.0)))
		(list -0.55177 (+ 0.38321 (/ (abs cant) 1000.0))) "")
		(command "text" (list -0.7535 (+ 0.47321 (/ (abs cant) 1000.0))) '0.1 "" (rtos (+ TR (/ (abs cant) 1000.0)) 2 3))
		(command "line"
		(list 0.7535  0.10000 )
		(list 0.65341 0.10000)
		(list 0.7535  0.00000 )
		(list 0.7535  0.38321 )
		(list 0.95523 0.38321) "")
		(command "text" '(0.7535 0.47321) '0.1 "" (rtos TR 2 3))
		
		)
	)
)


(command "ucs" "ob" (list '0 (/ (abs cant) 2.0 1000.0)))
(command "erase" '(0 0) "")
(command "pline" 
 '(-0.717 0.025)
 '(-1.397 0.045)
 '(-1.397 0.260)
 '(-1.217 0.260)
 '(-1.217 0.400)
 '(-1.620 0.450)
 '(-1.620 0.780)
 '(-1.675 0.840)
 '(-1.707 2.096)
 '(-1.637 3.128)
 '(-1.532 3.288)
 '(-0.937 3.506)
 '(0.000 3.625)
 '(0.937 3.506)
 '(1.532 3.288)
 '(1.637 3.128)
 '(1.707 2.096)
 '(1.675 0.840)
 '(1.620 0.780)
 '(1.620 0.450)
 '(1.217 0.400)
 '(1.217 0.260)
 '(1.397 0.260)
 '(1.397 0.045)
 '(0.717 0.025)
 "")
        (setq k1 (polar '(-1.598 0.354) 3.14159 THROW ))  ;角度以徑度帶入3.14159=180度
        (setq H1 (polar '(-1.690 0.365) 3.14159 THROW ))
        (setq G1 (polar '(-1.690 0.730) 3.14159 THROW ))
        (setq F1 (polar '(-1.744 0.789) 3.14159 THROW ))
        (setq E1 (polar '(-1.778 2.108) 3.14159 THROW ))
        (setq D1 (polar '(-1.707 3.156) 3.14159 THROW ))
        (setq C1 (polar '(-1.573 3.368) 3.14159 THROW ))
        (setq B1 (polar '(-0.952 3.597) 3.14159 THROW ))
        (setq A (polar '(0.000 3.718) 0 0))
        (setq B2 (polar '(0.952 3.597) 0 THROW ))
        (setq C2 (polar '(1.573 3.368) 0 THROW ))
        (setq D2 (polar '(1.707 3.156) 0 THROW ))
        (setq E2 (polar '(1.778 2.108) 0 THROW ))
        (setq F2 (polar '(1.744 0.789) 0 THROW ))
        (setq G2 (polar '(1.690 0.730) 0 THROW ))
        (setq H2 (polar '(1.690 0.365) 0 THROW ))
        (setq K2 (polar '(1.598 0.354) 0 THROW ))
(command "-layer" "s" "\U+52D5\U+5305" "" )
(command "pline" k1 H1 G1 F1 E1 D1 C1 B1 A B2 C2 D2 E2 F2 G2 H2 K2 "") 
 ;'(-1.598 0.354)
 ;'(-1.690 0.365)
 ;'(-1.690 0.730)
 ;'(-1.744 0.789)
 ;'(-1.778 2.108)
 ;'(-1.707 3.156)
 ;'(-1.573 3.368)
 ;'(-0.952 3.597)
 ;'(0.000 3.718)
 ;'(0.952 3.597)  
 ;'(1.573 3.368)
 ;'(1.707 3.156)
 ;'(1.778 2.108)
 ;'(1.744 0.789)
 ;'(1.690 0.730)
 ;'(1.690 0.365)
 ;'(list '(1.598 0.354)
 ;"")
(command "-layer" "s" "0" "" )

(command "insert" "Rail" '(0.7535 0) "" "" "")
(command "insert" "Rail" '(-0.7535 0) "" "" "")
(command "ucs" "p")
)

;;;標註整體比例請設為0.4
;;;用FPE鎖住指令數限制
(defun c:Clearance()
  (setvar "CMDECHO" '0) 
(setq f (open (strcat (AL:Root) "/Output/ClearanceAnalysis.txt") "r"))
(setq count '121)
(while (setq Zone (read-line f))
	(setq BorC (read-line f))
	(setq Chainage (read-line f))
	(setq TopOfRail (atof (read-line f)))
	(setq Cant (atoi (read-line f)))
        (setq THROW (atof (read-line f)))
	(setq PtCount (atoi (read-line f)))
	(setq PtList nil)
	(repeat PtCount
		(setq X (atof (read-line f)))
		(setq Y (atof (read-line f)))
		(setq PtList (cons (list X Y) PtList ))
	)
	(setq PtList (reverse PtList))
	(foreach n PtList (command "point" n))
	(if (= BorC "Bored")
	(progn
	(command "circle" "3p" (nth 3 PtList) (nth 4 PtList) (nth 5 PtList))
	)
	(progn
	(command "line")
	(foreach n PtList (command n))
	(command ""))
	)
        
        (command "-color" "5")
	(command "text" '(-3.64 5.8) '0.4 "" "BL16-BL17 UP Line")
        (command "-color" "3")
	(command "text" '(-2.3 5.3) '0.2 "" (strcat "CHAINAGE = " Chainage))
	(command "text" '(-2.3 5) '0.2 "" "1st CHECK             UNIT=m")
	(command "text" '(-5.5 5.3) '0.2 "" Zone)
	(command "text" '(-4 5) '0.2 "" BorC)
	(command "text" '(-4 -1.0) '0.2 "" "SCALE  1:60")
	(command "text" '(-0.52 -0.9) '0.1 "" (strcat "CANT = " (rtos (/ Cant 1000.0))))
        (command "-color" "BYlayer")
	(drawcar Cant TopOfRail THROW)
	(if (= (- count (* (/ count 6) 6)) 1) 
	(progn
	(drawboard (/ count 6))
	(command "ucs" "o" '(13 0)))
	)
	(if (= (- count (* (/ count 6) 6)) 2) (command "ucs" "o" '(13 0)))
	(if (= (- count (* (/ count 6) 6)) 3) (command "ucs" "o" '(-26 -14)))
	(if (= (- count (* (/ count 6) 6)) 4) (command "ucs" "o" '(13 0)))
	(if (= (- count (* (/ count 6) 6)) 5) (command "ucs" "o" '(13 0)))
	(if (= (- count (* (/ count 6) 6)) 0) (command "ucs" "o" '(16 14)))
	(setq count (1+ count))
)
(close f)
  (setvar "CMDECHO" '1) 
)

(defun drawboard(count)
(command "ucs" "o" '(-10 -20))
(command "view" "w" (itoa count) '(0 0.35) '(41 29.35))
(setq a '0)
(while (<= a '3)
	(command "line" (list (+ 1.5 (* a 13.0)) 0.85) (list (+ 1.5 (* a 13.0)) '28.85) "")
	(setq a (+ 1 a))
)
(setq b '0)
(while (<= b '2)
	(command "line" (list  1.5 (+ 0.85 (* b 14.0))) (list '40.5 (+ 0.85 (* b 14.0))) "")
	(setq b (+ 1 b))
)
(command "ucs" "p" )
)

;***************************************************************************
**
;* Function substitutes the BYLAYER properties by real values
*
;***************************************************************************
**
(defun C:fixbylayer(/ ss en ed layer tmp)
  (setq ss (ssget "X" '((-4 . "<OR")(6 . "BYLAYER")(62 . 256)(-4 . "OR>")(-4
. "<NOT")(-4 . "<AND")(0 . "VIEWPORT")(69 . 1)(-4 . "AND>")(-4 . "NOT>"))))
  (if ss
    (while (/= 0 (sslength ss))
      (setq ss (ssdel (setq en (ssname ss 0)) ss))
      (setq ed (entget en))
      (setq layer (tblsearch "LAYER" (cdr (assoc 8 ed))) )
      ; Check linetype:
      (if (null (cdr (assoc 6 ed)))
        ; Set the linetype according to the layer:
        (setq ed (append ed (list (assoc 6 layer))))
      )
      ; Check linetype:
      (if (null (cdr (assoc 62 ed)))
        ; Set the color according to layer:
        (setq ed (append ed (list (assoc 62 layer))))
      )
      (if (null (entmod ed)) (princ "some entity was not succesfully
updated, but don't worry!"))
      (entupd en)
    )
  )
  (princ "All BYLAYER properties substituted.")
  (princ)
)

(defun c:markne()
	(command "-vbarun" "markne")
)

(defun c:markel()
	(command "-vbarun" "markel")
)

(defun c:markelch()
	(command "-vbarun" "markelch")
)

(defun c:markch()
	(command "-vbarun" "markch")
)

(defun c:fb()
	(command "-vbarun" "fixbylayer")
)

(defun c:cs()
	(command "-vbarun" "CS")
)

(defun c:add02ne()
	(command "-vbarun" "add02ne")
)

;;;轉至view Hn
(defun c:vs()
(setq dwgnumber (getint "\nEnter draing no.: "))
(command "ucs" "r" (strcat "h" (itoa dwgnumber)) "plan" "" "zoom" "c" '(150 0) '280)
)

(defun c:AddView1()
	(setq a (getint (AL:T "prm.enterTheStartingViewNumber")))
	(while (setq pt1 (getpoint (AL:T "prm.lowerLeftCorner2")))
		(command "osnap" "none" "view" "w" (itoa a) 
		pt1
		(list (+ (car pt1) '0.841) (+ (cadr pt1) '0.594))
		 "osnap" "ins")
		(setq a (+ 1 a))
	)
)

(defun c:dt()
   (princ (AL:T "msg.selectText"))
   (setq ss (ssget))
   (initget "W H S O R")
   (setq typ (getkword (AL:T "prm.changeTextHeightHWidth")))
   (if (= typ nil) (setq typ "H"))
   (cond ((= typ "H") (setq assoc_num 40)
                      (setq vv (getdist (AL:T "prm.newTextHeight"))))

         ((= typ "W") (setq assoc_num 41)
                      (setq vv (getreal (AL:T "prm.enterTheWidthFactor"))))
         ((= typ "S") (setq assoc_num 7)
                      (setq vv (getstring (AL:T "prm.enterTheFontName"))))
         ((= typ "O") (setq assoc_num 51)
                      (setq vv (getangle (AL:T "prm.newObliqueAngle"))))
         ((= typ "R") (setq assoc_num 50)
                      (setq vv (getangle (AL:T "prm.newRotationAngle"))))
   )
   (upd_text)
)


(defun upd_text()
   (setq i 0)
   (repeat (sslength ss)
      (setq ssn (ssname ss i))
      (setq ssdata (entget ssn))
      (setq sstyp (cdr (assoc 0 ssdata)))
      (if (= sstyp "TEXT") 
         (progn (setq old_ww (assoc assoc_num ssdata))
                (setq new_ww (cons assoc_num vv))
                (setq ssdata (subst new_ww old_ww ssdata))
                (entmod ssdata)
         )
      )
      (setq i (1+ i))
   )
)

(defun c:e0()
(command "erase" (ssget "X" '((8 . "0"))) "")
)

;;;平面剖面定位
(defun c:makeit()
	(setq a (1- (getint (AL:T "prm.enterTheStartingViewNumber"))))
	(setq pages (1- (getint (AL:T "prm.enterTheEndingViewNumber"))))
	(setq ucsstart (1- (getint (AL:T "prm.enterTheStartingUcsNumber"))))
	(setq vstart (getint (AL:T "prm.enterTheStartingSectionView")))
	(while (<= a pages)
	(command "view" "r" (itoa (1+ a)))
;	(command "mview" "on" "c" (list (+ a 0.5) '0.5) (list (+ a 0.3) '0.38) "" "mspace"
;	"ucs" "r" (strcat "h" (itoa (+ 1 a ucsstart))) "plan" "" "zoom" "c" '(150 0) '90 "regen"
;	"mview" "off" "c" (list (+ a 0.5) '0.5) (list (+ a 0.3) '0.38) "" "y")
	
	(command "mview" "on" "c" (list (+ a 0.5) '0.38) (list (+ a 0.3) '0.3) "" "mspace"
	"view" "r" (itoa (+ vstart ' 500 a))
	"mview" "off" "c" (list (+ a 0.5) '0.38) (list (+ a 0.3) '0.3) "" "y")

	(command "mview" "on" "c" (list (+ a 0.6) '0.1) (list (+ a 0.58) '0.12) "" "mspace"
	"view" "r" (itoa (+ vstart '100 a))
	"mview" "off" "c" (list (+ a 0.6) '0.1) (list (+ a 0.58) '0.12) "" "y" "qsave")
	(setq a (+ 1 a))
	)

)

;88.12.01 89.9.14
;---------------------------------CLOUD14.lsp-----------------------------------
(defun c:CLOUD (/)
(SETVAR "CMDECHO" 0)
(SETVAR "ATTDIA" 1)
(setq os (getvar "osmode"))
(setvar "osmode" 0)
(SETQ SC 0.5)
(SETQ DET (* SC 0.01))
(SETQ ANG 140)
(SETQ P1 (GETPOINT "PICK FIRST POINT :"))
(SETQ P3 (GETCORNER P1 "PICK SECOND POINT :"))
(SETQ P2 (LIST (CAR P1) (CADR P3)))
(SETQ P4 (LIST (CAR P3) (CADR P1)))
(SETQ DISP2P3 (DISTANCE P2 P3))
(SETQ DISP1P2 (DISTANCE P1 P2))
(command "PLINE" P1)
    (PL4)
    (PL3)
    (PL2)
    (PL1)
(COMMAND "CL")
   (SETQ HEAD (ENTLAST)
         HDATA (ENTGET HEAD)
   )
   (setq bulge (list (cons 42 0.6)))     ;make the bulge association list
   (setq en (dxf -1 hdata))              ;get first subentity - vertex
   (while (setq en (entnext en))         ;loop through each vertex
       (setq ed (entget en))             ;get vertex data
       (setq ed (append ed bulge))       ;tack on the bulge association list
       (entmod ed)                       ;modify the subentity
   );while
   (entupd head)                         ;update the entire polyline
   (princ)
;   (SETQ P5 (GETPOINT "PICK LOCATION DELTA MARK :"))
;(COMMAND "INSERT" (strcat aprpan1 "/DELTA14") P5 SC "" 0)
;(COMMAND "INSERT" "DELTA14" P5 SC "" 0)
(setvar "osmode" os)
)
;==============================================================================
(DEFUN PL3 ()
(SETQ N (FIX (/ DISP1P2 DET)))
(REPEAT N
(SETQ LDET (STRCAT "@0," (RTOS DET 2 3)))
(command "arc")
(command "A")
(COMMAND ANG)
(COMMAND LDET)
)
(SETQ R (- DISP1P2 (* DET N)))
(SETQ RDET (STRCAT "@0," (RTOS R 2 3)))
   (IF (/= R 0)
         (PROGN
             (command "arc")
             (command "A")
             (COMMAND ANG)
             (COMMAND RDET)
          )
   )
)
;==============================================================================
(DEFUN PL4 ()
(SETQ N (FIX (/ DISP2P3 DET)))
(REPEAT N
(SETQ LDET (STRCAT "@" (RTOS DET 2 3) ",0"))
(command "arc")
(command "A")
(COMMAND ANG)
(COMMAND LDET)
)
(SETQ R (- DISP2P3 (* DET N)))
(SETQ RDET (STRCAT "@" (RTOS R 2 3) ",0"))
   (IF (/= R 0)
       (PROGN
             (command "arc")
             (command "A")
             (COMMAND ANG)
              (COMMAND RDET)
        ) 
  )
)
;==============================================================================
(DEFUN PL1 ()
(SETQ N (FIX (/ DISP1P2 DET)))
(REPEAT N
(SETQ LDET (STRCAT "@0," "-" (RTOS DET 2 3)))
(command "arc")
(command "A")
(COMMAND ANG)
(COMMAND LDET)
)
(SETQ R (- DISP1P2 (* DET N)))
(SETQ RDET (STRCAT "@0," "-" (RTOS R 2 3)))
   (IF (/= R 0)
     (PROGN
             (command "arc")
             (command "A")
             (COMMAND ANG)
             (COMMAND RDET)
     )
   )
)
;==============================================================================
(DEFUN PL2 ()
(SETQ N (FIX (/ DISP2P3 DET)))
(REPEAT N
(SETQ LDET (STRCAT "@" "-" (RTOS DET 2 3)",0"))
(command "arc")
(command "A")
(COMMAND ANG)
(COMMAND LDET)
)
(SETQ R (- DISP2P3 (* DET N)))
(SETQ RDET (STRCAT "@" "-" (RTOS R 2 3) ",0"))
   (IF (/= R 0)
       (PROGN
             (command "arc")
             (command "A")
             (COMMAND ANG)
             (COMMAND RDET)
       )
   )
)
;==============================================================================
(DEFUN DXF (CODE ELIST)
(CDR (ASSOC CODE ELIST))
)

;;;計算面積並列表
(defun c:M2()
   (command "style" "ct" "\U+6A19\U+6977\U+9AD4" "" "" '0 "n" "n")
   (command "layer" "n" "text" "s" "text" "c" '4 "" "")
   (setq hh (getdist (AL:T "prm.textHeight")))
   (setq pt (getpoint (AL:T "prm.selectAPoint")))
   (setq area_list '() i 1)
   (setq lay (tblsearch "layer" "bpoly"))
   (if (= lay nil) (command "layer" "n" "bpoly" "c" 3 "bpoly" ""))
   (setq lay (tblsearch "layer" "areatxt"))
   (if (= lay nil) (command "layer" "n" "areatxt" "c" 2 "areatxt" ""))
   (setq tal 0)
   (while (/= pt nil)
      (command "bpoly" pt "")
      (setq en (entlast))
      (command "chprop" en "" "la" "bpoly" "")
      (if (/= en nil) 
         (progn
            (command "area" "o" en)
            (setq aa (getvar "area"))
            (command "text" "m" pt hh 0 (itoa i))
            (command "chprop" (entlast) "" "la" "areatxt" "")
            (setq tal (+ aa tal))
            (setq area_list (cons (list (itoa i) aa) area_list))
          )
      )
      (setq i (1+ i))   
      (setq pt (getpoint (AL:T "prm.selectAPoint")))
   )
   (initget "Y N")
   (setq key (getkword (AL:T "prm.writeAsATableY")))
   (if (= key "") (setq key "Y"))
   (if (= key "N") 
       (draw_area1)
       (draw_area2)
   )
)       
   

(defun draw_area1()
   (setq ss (ssget "X" '((0 . "TEXT") (8 . "AREATXT"))))
   (setq i 0)
   (repeat (sslength ss)
      (setq ssn (ssname ss i))
      (setq ssdata (entget ssn))
      (setq old_txt (assoc 1 ssdata))
      (setq new_txt (assoc (cdr old_txt) area_list))
      (if (/= new_txt nil) (progn
          (setq new_txt (strcat (AL:TO "out.area") (rtos (cadr new_txt) 2 4)))
          (setq new_txt (cons 1 new_txt))
          (setq ssdata (subst new_txt old_txt ssdata))
          (entmod ssdata))
      )
      (setq i (1+ i))
   )
)

(defun draw_area2()
   (setq pt1 (getpoint (AL:T "prm.selectTheUpperLeftCorner")))
   (setq ww (getdist pt1 (AL:T "prm.totalWidth")))
   (setq hh (getdist pt1 (AL:T "prm.cellHeight")))
   (setq d (+ i 1))
   (setq pt2 (polar pt1 0 ww))
   (setq pt3 (polar pt1 (* pi 1.5) (* d hh)))
   (setq pt4 (polar pt2 (* pi 1.5) (* d hh)))
   (command "pline" pt1 pt2 pt4 pt3 "c")
   (setq pt5 (polar pt1 0 (/ ww 3)))
   (setq pt6 (polar pt5 (* pi 1.5) (* d hh)))
   (command "line" pt5 pt6 "")
   (setq pt7 (list (+ (car pt1) (/ ww 6)) (- (nth '1 pt1) (/ hh 2)) 0))
   (setq pt8 (polar pt7 0 (/ ww 2)))
   (command "text" "m" pt7 (/ hh 2) 0 (AL:TO "out.no"))
   (command "text" "m" pt8 (/ hh 2) 0 (AL:TO "out.area2"))
   (setq ss (ssget "X" '((0 . "TEXT") (8 . "AREATXT"))))
   (setq i 0)
   (setq w 1)
   (setq k (sslength ss))
   (setq k1 (- k 1))
   (repeat k
      (setq ssn (ssname ss k1))
      (setq ssdata (entget ssn))
      (setq old_txt (assoc 1 ssdata))
      (setq new_txt (assoc (cdr old_txt) area_list))
      (if (/= new_txt nil) (progn
         (setq pt9 (polar pt7 (* pi 1.5) (* w hh)))
         (setq pt10 (polar pt8 (* pi 1.5) (* w hh)))
         (setq pt11 (polar pt1 (* pi 1.5) (* w hh)))
         (setq pt12 (polar pt2 (* pi 1.5) (* w hh)))	
         (command "line" pt11 pt12 "")
         (command "text" "m" pt9 (/ hh 2) 0 (car new_txt))
         (command "text" "m" pt10 (/ hh 2) 0 (rtos (cadr new_txt) 2 4))
        ) 
      )  
      (setq i (1+ i))
      (setq w (1+ w))
      (setq k1 (- k1 1))
   )
         (setq pt11 (polar pt11 (* pi 1.5) hh))
         (setq pt12 (polar pt12 (* pi 1.5) hh))
         (command "line" pt11 pt12 "")
      (command "text" "m" (polar pt9 (* pi 1.5)  hh) (/ hh 2) 0  "TAL")
      (command "text" "m" (polar pt10 (* pi 1.5)  hh) (/ hh 2) 0  (rtos tal 2 4))
)

(defun c:numcopy()
	(setq a (entget (car (entsel "\nSelect Text: "))))
	(setq c (atoi (cdr (assoc '1 a))))
	(setq d (cdr (assoc '10 a)))
	(setq f (cdr (assoc '11 a)))
	(setq e (getpoint "\nSelect a Relative Point: "))
		(setq x (- (car d) (car e)))
		(setq y (- (cadr d) (cadr e)))
		(setq m (- (car f) (car e)))
		(setq n (- (cadr f) (cadr e)))
(while 
       	(setq b (getpoint e "\nNext point: "))	
	(setq p (list '10 (+ (car b) x) (+ (cadr b) y) '0.0 ))
; 位數與來源一致, 太短補零
	(setq xstr (itoa (1+ c)))
	(while (< (strlen xstr) (strlen (cdr (assoc '1 a))))
		(setq xstr (strcat "0" xstr))
	)
	(if (or (> (cdr (assoc '72 a)) '0.0) (> (cdr (assoc '73 a)) '0.0)) (progn
	(setq cp (list '11 (+ (car b) m) (+ (cadr b) n) '0.0 ))	
	(setq a (subst cp (assoc '11 a) a))))
	(setq a (subst (cons '1 xstr) (assoc '1 a) a))
	(setq a (subst p (assoc '10 a) a))
	(entmake a)
(setq c (1+ c))
)	
)

(defun c:nc()
	(setq a (entget (car (entsel "\nSelect Text: "))))
	(setq c (atoi (cdr (assoc '1 a))))
	(setq d (cdr (assoc '10 a)))
	(setq f (cdr (assoc '11 a)))
	(setq e (getpoint "\nSelect a Relative Point: "))
		(setq x (- (car d) (car e)))
		(setq y (- (cadr d) (cadr e)))
		(setq m (- (car f) (car e)))
		(setq n (- (cadr f) (cadr e)))
  	(setq cnext 'T)
(while cnext
; 位數與來源一致, 太短補零
	(setq xstr (itoa (1+ c)))
	(while (< (strlen xstr) (strlen (cdr (assoc '1 a))))
		(setq xstr (strcat "0" xstr))
	)
	(setq a (subst (cons '1 xstr) (assoc '1 a) a))
	(entmake a)
  	(command "move" (entlast) "" e pause)
  	(setq b (entget (entlast)))
  	(setq b (cdr (assoc '10 b)))
  	(if (= (distance e '(0 0)) (distance b d)) (setq cnext (not cnext)))
(setq c (1+ c))
)
  (command "erase" (entlast) "")
)



;;;整體修改文字屬性
(defun c:dt()
   (princ (AL:T "msg.selectText"))
   (setq ss (ssget))
   (initget "W H S O R")
   (setq typ (getkword (AL:T "prm.changeTextHeightHWidth")))
   (if (= typ nil) (setq typ "H"))
   (cond ((= typ "H") (setq assoc_num 40)
                      (setq vv (getdist (AL:T "prm.newTextHeight"))))

         ((= typ "W") (setq assoc_num 41)
                      (setq vv (getreal (AL:T "prm.enterTheWidthFactor"))))
         ((= typ "S") (setq assoc_num 7)
                      (setq vv (getstring (AL:T "prm.enterTheFontName"))))
         ((= typ "O") (setq assoc_num 51)
                      (setq vv (getangle (AL:T "prm.newObliqueAngle"))))
         ((= typ "R") (setq assoc_num 50)
                      (setq vv (getangle (AL:T "prm.newRotationAngle"))))
   )
   (upd_text)
)


(defun upd_text()
   (setq i 0)
   (repeat (sslength ss)
      (setq ssn (ssname ss i))
      (setq ssdata (entget ssn))
      (setq sstyp (cdr (assoc 0 ssdata)))
      (if (= sstyp "TEXT") 
         (progn (setq old_ww (assoc assoc_num ssdata))
                (setq new_ww (cons assoc_num vv))
                (setq ssdata (subst new_ww old_ww ssdata))
                (entmod ssdata)
         )
      )
      (setq i (1+ i))
   )
)

(defun c:blockout()
(command "wblock")
)

(prin1)

(defun c:bplotPdf()
	(setq a (getint "\nEnter Start Page Number: "))
	(setq pages (getint "\nEnter End Page Number: "))
	(while (<= a pages)
		(setq viewent (tblsearch "View" (itoa a)))
		(setq Cpoint (cdr (assoc '10 viewent)))
		(setq vwidth (cdr (assoc '41 viewent)))
		(setq vheight (cdr (assoc '40 viewent)))
		(setq BLpoint (list (- (car cpoint) (/ vwidth 2.0)) (- (cadr cpoint) (/ vheight 2.0))))
		(setq TRpoint (list (+ (car cpoint) (/ vwidth 2.0)) (+ (cadr cpoint) (/ vheight 2.0))))
		(if (= (getvar "tilemode") '0) (command "mview" "on" "w" BLpoint TRpoint "" ))
		(command "plot" "y" "" "pearl.pc3" "A3" "M" "" "" "v" (itoa a) "1=2" "C" "y" "pearl.ctb" "y" "" "" "" "" "" "y")
		(if (= (getvar "tilemode") '0) (command "mview" "off" "w" BLpoint TRpoint "" "y"))
		(setq a (+ 1 a))
	)
)

(defun c:dc()
	(command "-vbarun" "thisdwgcheck")
)

(defun c:zz()
	(ARXLOAD "D:/Tsao/Developement/AlignmentDesign2012/ArxProject2/Win32/ASDKArxProject2.arx")
	(command "hello")
	(ARXunLOAD "D:/Tsao/Developement/AlignmentDesign2012/ArxProject2/Win32/ASDKArxProject2.arx")
	(princ)
)

(defun c:qq()
	(ARXLOAD "D:/Tsao/Developement/AlignmentDesign2012/ArxProject2/Win32/ASDKTransition.dbx")	
	(ARXLOAD "D:/Tsao/Developement/AlignmentDesign2012/ArxProject2/Win32/ASDKTrack.dbx")	
	(ARXLOAD "D:/Tsao/Developement/AlignmentDesign2012/ArxProject2/Win32/ASDKArxProject2.arx")
	(ARXLOAD "D:/Tsao/Developement/AlignmentDesign2012/ArxProject2/Win32/ASDKdynProp.arx")
	(command "hello" "zoom" "e")
	(princ)
)

(defun c:aa()
	(ARXunLOAD "D:/Tsao/Developement/AlignmentDesign2012/ArxProject2/Win32/ASDKdynProp.arx")
	(ARXunLOAD "D:/Tsao/Developement/AlignmentDesign2012/ArxProject2/Win32/ASDKArxProject2.arx")
	(ARXunLOAD "D:/Tsao/Developement/AlignmentDesign2012/ArxProject2/Win32/ASDKTransition.dbx")	
	(ARXunLOAD "D:/Tsao/Developement/AlignmentDesign2012/ArxProject2/Win32/ASDKTrack.dbx")	
	(princ)
)

(defun GetPc3 ()
  (vl-directory-files
    (vla-get-PrinterConfigPath
      (vla-get-Files (vla-get-Preferences (vlax-get-acad-object)))
    )
    "*.pc3"
    1
  )
)
(defun GetPaper (ConfigName / ActiveLayoutObj)
  (setq	ActiveLayoutObj
	 (vla-get-ActiveLayout (vla-get-ActiveDocument (vlax-get-acad-object)))
  )
  (vla-RefreshPlotDeviceInfo ActiveLayoutObj)
  (vla-Put-ConfigName ActiveLayoutObj ConfigName)
  (vlax-safearray->list
    (vlax-variant-value (vla-GetCanonicalMediaNames ActiveLayoutObj))
  )
)
;;;(GetPc3)
;;;(GetPaper "PublishToWeb JPG.pc3")


; LayoutsToDwgs
(defun C:ltd (/ lo loList)
(setvar "FILEDIA" 0)
(foreach lo (layoutlist)
(progn
(setvar "CTAB" lo)
(command "exportlayout" "")
)
)
(setvar "FILEDIA" 1)
)

(defun c:acsd()
	(command "_netload" "D:\\Git\\acLibCS\\acLibCS\\bin\\Debug\\acLibCS.dll")
	(DrawOffsetline 0 150 0.3)
	(DrawOffsetline 0 150 0)
	(DrawOffsetline 0 150 -0.3)
)

(defun c:acsr()
(command "_netload" "D:\\Git\\acLibCS\\acLibCS\\bin\\Release\\acLibCS.dll")
(Getxyz 150 0))


(defun c:drawpolyline ()
  (entmake
    (list
      '(0 . "POLYLINE")
      '(100 . "AcDbEntity")
      '(100 . "AcDb3dPolyline")
      '(66 . 1)
      '(62 . 1)
      '(10 0.0 0.0 0.0)
      '(70 . 8)
      '(210 0.0 0.0 1.0)
    )
  )
  (setq ch 0)
  (while (<= ch 750) ;loop while ch is less than or equal to 1000
    (entmake
      (list
        '(0 . "VERTEX")
        '(100 . "AcDbEntity")
        '(100 . "AcDbVertex")
        '(100 . "AcDb3dPolylineVertex")
        (cons 10 (getxyz ch 0))
        '(70 . 32)
      )
    )
    (setq ch (+ ch 1)) ;increment ch by 1
  )
  (entmake
    (list
      '(0 . "SEQEND")
      '(100 . "AcDbEntity")
    )
  )
(princ)
)

(defun c:pw()
   (Getpw (getpoint "\npick a point: "))
)

(defun c:ptd()
   (p2d (getpoint "\npick a point: "))
)

(defun c:acl()
(command "arx" "L" "D:\\Git\\acLibCPP\\x64\\Debug\\acLib2018.arx")
(Getxyz 150 0))


(defun c:acul()
(command "arx" "u" "D:\\Git\\acLibCPP\\x64\\Debug\\acLib2018.arx")
)

(setq bDLLload nil)
(defun c:NetLoadFirstLineFile ()
  (setq filepath (strcat (AL:Root) "\\ini\\NetLoadfiles.txt")) ; Define file path
  (if (findfile filepath) ; Check if file exists
    (progn
      (setq filehandle (open filepath "r")) ; Open file for reading
      (if filehandle
        (progn
          (setq firstline (read-line filehandle)) ; Read the first line
          (close filehandle) ; Close the file
          (if (and firstline (/= firstline "")) ; Check if line is not empty
            (progn
              (command "NETLOAD" firstline) ; Netload the file specified in the first line
              (princ (strcat "\nLoaded file: " firstline "\n")) ; Print success message
	      (setq bDLLload T)
            )
            (princ "\nFile is empty or first line is blank.\n") ; Print error for empty file
          )
        )
        (princ "\nFailed to open the file.\n") ; Print error for file open failure
      )
    )
    (princ "\nFile does not exist.\n") ; Print error if file is not found
  )
  (princ) ; End function silently
)

(defun c:TryIt()
  (c:NetLoadFirstLineFile)
  ;(if bDLLload (command "RBToggle"))
  ;(if bDLLload (command "BuildMenu"))
  ;(if bDLLload (command "RLCui"))
  (if bDLLload (command "CAT"))
)

;(c:TryIt)

(defun check-cuix-loaded(cuixName)
  (setq men (vla-get-menugroups (vlax-get-acad-object)))
  (setq bCuixLoad nil)
  (vlax-for meni men
    (if (= (vla-get-name meni) cuixName)
    (setq bCuixLoad T))
  )
  bCuixLoad
)

(defun c:load_ALToolBAR()
  (if (not (check-cuix-loaded "ALTOOLBAR"))
    (command "_cuiload" (strcat (AL:Root) "\\Program\\ALToolBar.cuix")))
)

(defun c:Unload_ALToolBAR()
  (if (check-cuix-loaded "ALTOOLBAR")
    (command "_cuiunload" "ALTOOLBAR"))
)

