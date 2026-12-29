(if (not AL:T)
  (load (strcat (cond ((vl-registry-read "HKEY_CURRENT_USER\\SOFTWARE\\VB and VBA Program Settings\\AlignmentTools\\AppData" "Path")) ("D:")) "\\AlignmentTools\\Program\\I18n\\I18n.lsp") "")
) ;i18n: language engine (AL:T)
(vl-load-com)

(defun c:ProcessOptions (/ option)

  (setq option T)
  (while option
    (initget 128 (AL:T "txt.arcAHalfwidthHLength"))
    (if (null (setq option (getkword (AL:T "prm.enterAnOptionArcA"))))
      (setq option "Enter")
    )
    (setq option (strcase option))
    (cond ;根據選擇執行相應的程式。
      ((equal option "A")
      (princ (AL:T "msg.youSelectedAPerformingAction")))
      ((equal option "H")
      (princ (AL:T "msg.youSelectedHPerformingAction")))
      ((equal option "L")
      (princ (AL:T "msg.youSelectedLPerformingAction")))
      ((equal option "U")
      (princ (AL:T "msg.youSelectedUPerformingAction")))
      ((equal option "W")
      (princ (AL:T "msg.youSelectedWPerformingAction")))
      ((equal option "X")
      (setq option 'nil))
      (t
      (princ (AL:T "msg.youSelectedEnterPerformingNext"))))
    
  )
  (princ)
)

(defun r2d(rad) ;radians 轉 degrees 弳度轉角度
  (* (/ rad pi) 180.0))

(defun d2r(deg) ;degrees 轉 radians 角度轉弳度
  (* (/ deg 180) pi))


; 利用aclibCS.dll標示里程。
(defun c:chm()
  (while (setq pt (getpoint))
   (setq ch (car (getpw pt))) 
    (setq pt (getxy ch 10))
    (command "text" 
          pt "" 
         (- 90.0 (r2d (- (geta ch)))) ;這裡要給角度。
         (rtos ch))))

(vl-load-com)
(defun c:pLen () ;polyline-length
  (setq pline (entsel (AL:T "prm.selectAPolyline")))
  (if (and pline (setq pline (vlax-ename->vla-object (car pline))))
    (progn
      (setq len (vla-get-length pline))
      (princ (strcat (AL:T "msg.lengthOfTheSelectedPolyline") (rtos len 2 3)))
    )
    (princ (AL:T "msg.invalidSelectionPleaseSelectA"))
  )
  (princ)
)

(defun c:list-blocks ()
  (setq excluded-prefix "*")
  (setq block-names '())
  
  (vlax-for block (vla-get-blocks (vla-get-activedocument (vlax-get-acad-object)))
    (setq block-name (vla-get-name block))
    (if (not (equal (substr block-name 1 1) excluded-prefix))
      (setq block-names (cons block-name block-names))
    )
  )
  
  (princ (AL:T "msg.blockDefinitions2"))
  (foreach block-name (reverse block-names)
    (princ (strcat "- " block-name "\n"))
  )
  
  (princ)
)

(defun c:get-text-bounding-box-size ()
  (vl-load-com)
  (setq text-entity (car (entsel (AL:T "prm.selectAText"))))
  (setq textobj (vlax-ename->vla-object text-entity))
  (setq bounding-box (vla-getboundingbox textobj 'minpoint 'maxpoint))
  (setq width (- (cadr (vlax-safearray->list maxpoint)) (cadr (vlax-safearray->list minpoint))))
  (setq height (- (car (vlax-safearray->list maxpoint)) (car (vlax-safearray->list minpoint))))
  (if (< width height) (list height width) (list width height))
)

;-------------------------------------------------------------------------
(defun setXdata (sApp sID ent) ; (setq ent (car (entsel))) (setXdata "3rdRail" "001" ent)
  ; Gets the association list of definition data
  ; for the last entity.
  
  (setq lastent (entget ent))
  
  ; Registers the application name.
  (regapp sApp)

  (setq exdata                        ; Sets the variable
    ;'((-3 ("3rdRail"  (1000 . "001")  ))) 
    (list (list -3 (list sApp (cons '1000 sID) (cons 1040 1.2345))))
  )                                   ; string.

  ; Appends new data list to entity's list.
  (setq newent
    (append lastent exdata)) 

  ; Modifies the entity with the new definition data.
  (entmod newent))

;|-------------------------------------------------------------------------
(entget (car (entsel)) '("3rdRail"))      ;<---用這個方法取出一個圖元的Xdata
(setq ss (ssget "X" '((-3 ("3rdRail"))))) ;<---用這個方法篩選出有Xdata的圖元。然後再進一步用assoc取Xdata的所有資料。
(assoc '1000 (cdadr (assoc '-3 (entget (ssname ss '1) '("3rdRail"))))) ;<---用這個方法取出第'0個圖元的Xdata 中的 '(1000 . ""）。
|;;-------------------------------------------------------------------------
;------(c:GPTAddXData)-------------- Extended Data (XData) by ChatGPT -----------------------------------
(defun c:GPTAddXData ( / lineObj appName xdataList )
  ;; Define application name for XData (should be pre-registered in AutoCAD's APPID table)
  (setq appName "MyApp")
  
  ;(tblsearch "appid" appName)
  ;; Create a line object
  (setq p1 (getpoint (AL:T "prm.selectTheFirstPointOf")))
  (setq p2 (getpoint (AL:T "prm.selectTheSecondPointOf")))
  (setq lineObj (entmakex (list '(0 . "LINE") (cons 10 p1) (cons 11 p2))))

  ;; Check if APPID is registered, if not, register it
  (if (not (tblsearch "appid" appName))
    (progn
      (regapp appName)
      (princ (AL:T "msg.appidRegistered"))
    )
  )

  ;; Define XData to be attached to the line object
  (setq xdataList (list
                    appName          ; Application Name
                    (cons 1002 "{")     ;; Begin control string
                    (cons 1000 "MyStringData") ;; String data
                    (cons 1040 3.14159) ;; Real number
                    (cons 1041 12.34)   ;; Distance
                    (cons 1042 1.5)     ;; Scale factor
                    (cons 1070 255)     ;; 16-bit integer
                    (cons 1071 32000)   ;; 32-bit integer
                    (cons 1004 "3D010203") ;; Binary data
                    (cons 1002 "}")       ;; End control string
                  ))

  ;; Attach the XData to the line object
  (entmod (append (entget lineObj) (list (list -3  xdataList))))
  (princ (AL:T "msg.xdataHasBeenAddedTo"))
  (princ)
)

(defun c:GPTGetXData ( / lineObj xdataList )
  ;; Select a line object to retrieve XData
  (setq lineObj (car (entsel (AL:T "prm.selectALineToView"))))
  
  ;(entget lineObj '("MyApp"))

  ;; Get the entity data, including XData (-3)
  (setq xdataList (assoc -3 (entget lineObj '("MyApp"))))

  ;; Display the XData
  (if xdataList
    (progn
      (princ (AL:T "msg.xdataFoundForThisLine"))
      (foreach x xdataList
        (princ x)
        (princ "\n")
      )
    )
    (princ (AL:T "msg.noXdataFoundForThis"))
  )
  (princ)
)

;(c:AddXData)
;(c:GetXData)
;----------------------------------- Extended Data (XData) by ChatGPT -----------------------------------

(defun IterateSelectSet (ss)
  (if ss
    (progn
      (setq num_objects (sslength ss))
      (prompt (strcat (AL:T "msg.numberOfSelectedObjects") (itoa num_objects)))
      
      ; Loop through the selected objects
      (setq index '0)
      (repeat num_objects
        (setq entity (ssname ss index)) ; Get the name of the first selected entity
        (setq index (1+ index)) ; Increase index by 1.
        
        ; Do something with the selected entity (replace the following line with your desired action)
        (prompt (strcat (AL:T "msg.selectedEntityName") (vl-princ-to-string entity)))
      )
    )
    (prompt (AL:T "msg.noObjectsSelected2"))
  )
  (princ)
)


;------------------------------------------------------------------------- 
(defun c:getXdata ()
  (setq obj (ssget "_:L" '((0 . "<Entity name>")))) ; Replace "<Entity name>" with the type of entity you want to select, e.g., "LINE" or "CIRCLE"
  (if obj
    (progn
      (setq ename (ssname obj 0))
      (setq xdata (entget ename '("CustomData" 1000))) ; Retrieve Xdata with the specified application name
      (if xdata
        (progn
          (setq customData (cdr (assoc 1070 xdata))) ; Replace 1070 with the DXF code of the specific data you want to extract
          (prompt (strcat (AL:T "msg.customData") (itoa customData)))
        )
        (prompt (AL:T "msg.noXdataFound"))
      )
    )
    (prompt (AL:T "msg.noEntitySelected3"))
  )
  (princ)
)


;物件鎖點關閉及還原。
(defun fun1()
(setq oldm (getvar 'osmode)) ;存儲目前設定。
(setvar "osmode" '0) ; 關閉物件鎖點
(command "line" "0,0" '(5 5) "")

(setvar "osmode" oldm)) ;還原設定。

;屬性對話框關閉及還原。
(defun fun2()
(setq oldm (getvar 'attdia)) ;存信目前設定。
(setvar "attdia" '0) ; 關閉屬性對話框
(command "insert" "1" pause 1 "" '0 "123.456")

(setvar "attdia" oldm)) ;還原設定。


;---Remove xdata ---------------
(defun RemoveXdata (sApp) ; 
  (setq ss (ssget "X" (list (list -3 (list sApp)))))
  (xd_remxd ss sApp T))

;; ! ****************************************************************************
;; ! XD_remxd
;; ! ****************************************************************************
;; ! Function : removes extended entity data from selection
;; ! Arguments:
;; !            'ss'      - Selection set to process
;; !            'AppName' - Application Name to remove Xdata (cannot be * or
;; !                        wildcards)
;; !            'Verbose' - If T, a message is displayed while deleting
;; ! Action   : Checks for extended entity data and removes them
;; ! Returns  : The selection set and number of objects whose Xdata was removed,
;; !            as well as the number of objects ignored.
;; ! Updated  : March 19, 1999
;; ! Copyright: (C) 2000, Four Dimension Technologies, Singapore
;; ! Contact  : rakesh.rao@4d-technologies.com for help/support/info

(defun xd_remxd (ss appname verbose / xd ssl cnt ename tmp numproc numnotproc remss)

  (setq numproc 0
        numnotproc 0
        remss (ssadd)
  )

  (if (= (type ss) 'ename)
    (progn
      (setq tmp (ssadd))
      (ssadd ss tmp)
      (setq ss tmp)
    )
  )

  (if ss
    (progn
      (setq
        cnt 0
        ssl (sslength ss)
        tmp (strcat (AL:T "txt.of") (itoa ssl))
      )
      (if verbose
        (princ "\n")
      )
      (repeat ssl
        (setq
          ename (ssname ss cnt)
          xd    (assoc -3 (entget ename (list appname)))
          cnt   (1+ cnt)
        )
        (if xd
          (progn
            (entmod (list (cons -1 ename) (list -3 (list appname))))
            (setq numproc (1+ numproc))
            (ssadd ename remss)
          )
          (setq numnotproc (1+ numnotproc))
        )

        (if verbose
          (princ
            (strcat (AL:T "msg.removingExtendedEntityDataBelonging")
                    appname
                    "..."
                    (itoa cnt)
                    tmp
            )
          )
        )
      )
    )
  )
  (list (if (> (sslength remss) 0)
          remss
          nil
        )
        numproc
        numnotproc
  )
)

;------C:DeleteAllXdata----------------------------------------------------------------------------------
(defun C:DeleteAllXdata ( / curass countr)
 (setq curass (ssget "X" '((-3 ("*"))))
       countr 0
 )
 (if curass
  (repeat (sslength curass)
   (DelXdata (ssname curass countr) '("*"))
   (setq countr (1+ countr))
  )
 )
 (princ)
)
(defun DelXdata (ent app / entlst tmplst)
 (setq entlst (entget ent app))
 (foreach memb (cdr (assoc -3 entlst))
  (setq tmplst (cons -3 (list (cons (car memb) nil)))
        entlst (subst tmplst (assoc -3 entlst) entlst)
        entlst (entmod entlst)
  )
 )
)

;--c:setXdata2SS
(defun setXdata2SS (sApp sID) ; (setXdata2SS "3rdRail" "001")
; Gets the association list of definition data
; for the last entity.
(regapp sApp)
  
(setq ss (ssget))
(setq cnt '0)
; Registers the application name.
(repeat (sslength ss)
  (setq lastent (entget (ssname ss cnt)))
  (setq exdata                        ; Sets the variable
    ;'((-3 ("3rdRail"  (1000 . "001")  ))) 
    (list (list -3 (list sApp (cons '1000 sID))))
  )                                   ; string.

  ; Appends new data list to entity's list.
  (setq newent
    (append lastent exdata)) 

  ; Modifies the entity with the new definition data.
  (entmod newent)
  (setq cnt (1+ cnt))

))

(defun countBlocks (selSet)
  (if selSet
    (progn
      (setq blockCounts '()) ; List to store block names and counts

      (setq i 0)
      (while (< i (sslength selSet))
        (setq selEnt (ssname selSet i))
        (setq entType (cdr (assoc 0 (entget selEnt))))

        ; Check if the entity is a block reference
        (if (equal entType "INSERT")
          (progn
            (setq blockName (cdr (assoc 2 (entget selEnt))))
            (if (not (assoc blockName blockcounts))
              (setq blockCounts (cons (cons blockName 1) blockCounts))
              (setq blockCounts (subst (cons blockName (+ 1 (cdr (assoc blockName blockCounts)))) (assoc blockName blockCounts) blockCounts))
            )
          )
        )
        (setq i (+ i 1))
      )

      ; Print the block names and their counts
      (foreach item blockCounts
        (setq blockName (car item))
        (setq count (cdr item))
        (prompt (strcat (AL:T "msg.block8") blockName (AL:T "txt.count") (itoa count)))
      )
    )
    (prompt (AL:T "msg.noSelectionFound"))
  )
  (princ)
)

;------------------------------------------------------------------
(defun ZoomToPolyline (points)
  (setq xMin (caar points))
  (setq xMax (caar points))
  (setq yMin (cadar points))
  (setq yMax (cadar points))
  
  (foreach pt points
    (if (< (car pt) xMin) (setq xMin (car pt)))
    (if (> (car pt) xMax) (setq xMax (car pt)))
    (if (< (cadr pt) yMin) (setq yMin (cadr pt)))
    (if (> (cadr pt) yMax) (setq yMax (cadr pt)))
  )
  
  (setq center (list (/ (+ xMin xMax) 2) (/ (+ yMin yMax) 2) ))
  (setq height (* (- yMax yMin) 1.2))
  ;(command "zoom" "c" center height)
  (command "zoom" "w" (list xMin yMin) (list xMax yMax) "zoom" "s" "0.8X")
  

    (princ)
)

;--------------------------------------------------------------
(defun MeasurePointsAlongPolyline (ent) ;at about 1 meter interval
  
      (setq pline (vlax-ename->vla-object ent))
      (setq plength (vla-get-length pline))
      (setq num-points (1+ (fix plength)))
      (setq interval (/ plength num-points))
      (setq dist 0.0)
      (setq points '())
      
      (repeat num-points
        (setq pt1 (vlax-curve-getpointatdist ent dist))
        (setq points (cons pt1 points))
        (setq dist (+ dist interval))
      )
      
      (setq points (reverse points))
)

;--------------------------------------------------------------
(defun c:SelectByPline()
  (setq ent (car (entsel (AL:T "prm.selectPline"))))
  (setq points (MeasurePointsAlongPolyline ent))  ;每m一點，不是Pline會出錯。
  (ZoomToPolyline points)                         ;縮放整條Pline, 才可以(ssget "f" points)
  (setq blkss (ssget "f" points))                 ;ssget "f" 籬選。
  (countBlocks blkss)
)

; Get volume of a 3d object
(defun c:getVolume()
  (vlax-get-property (vlax-ename->vla-object (car (entsel))) 'Volume)
)

(defun Volume3DSolid(ent)
  (vlax-get-property (vlax-ename->vla-object ent) 'Volume)
)


;Inverse Sine Arcsin(X) = Atn(X / Sqr(-X * X + 1)) 
;
(defun arcsin (sn)
  (cond
    ((> (abs sn) 1.0) (prompt (AL:T "msg.arcSineError")))
    ((equal (abs sn) 1.0 0.000000001)
       (* sn (/ pi 2)))
    ((zerop sn)
       0.0)
    (t
       (atan (/ sn (sqrt (- 1 (* sn sn))))))))

;vector pt1 to pt2
(defun vector(pt1 pt2)
  (list (- (car pt2) (car pt1)) (- (cadr pt2) (cadr pt1)) (- (caddr pt2) (caddr pt1)))
)

; 2023/11/15 --------------------------------------------------------------
; Project 3D track modelling in AutoCAD

;CrossSections of left and right plinth
(defun insertedEntity(ent el) ;by insert block, exploded it method
  (command "insert" ent (list 0 (* -1.0 el)) '1 '1 '0 )
  (command "explode" (entlast) "")
  (entlast)
)

;CrossSections of left and right plinth
(defun insertedEntity1(ent el) ;by insert block, exploded it method
  (command "insert" ent (list 0 (* -1.0 el)) '1 '1 '0 )
  ;no (command "explode" (entlast) "")
  (entlast)
)

;CrossSections of left and right plinth
(defun insertedEntity2(ent el wwLR) ;by insert block, exploded it method
  (command "insert" ent (list 0 (* -1.0 el)) '1 '1 '0 )
  (if (= wwLR '-1) (mrrorBlkAtYaxis (entlast)))
  (command "explode" (entlast) "")
  (entlast)
)




(defun CrossSection(slab CFL)
  	(command "ucs" "NA" "R" "CANTED")
	(setq ent1 (insertedEntity slab '0))
	      
  	(command "ucs" "NA" "R" "TOR")
	(setq ent2 (insertedEntity CFL '0.500))
  
  	(setq pt1 (Bgnpt ent1))
  	(setq pt2 (Endpt ent1))
	(setq pt3 (Bgnpt ent2))
  	(setq pt4 (Endpt ent2))
	      
	(command "extend" pt3 "" pt1 pt2 "")
	(command "trim" pt1 "" pt3 pt4 "")
  	(command "join" ent1 ent2 "")
  	(entlast)
)




(defun Bgnpt(ent)
  (trans (cdr (assoc '10 (entget ent))) '0 '1)
  )

(defun Endpt(ent)
  (trans (cdr (assoc '10 (reverse (entget ent)))) '0 '1)
)

;Plinth
;(setq ent1 (CrossSection "LPlinth" "LFL"))
;(setq ent2 (CrossSection "RPlinth" "RFL"))
;(command "-block" "LSlab" "y" '(0 0) ent1 "")
;(command "-block" "RSlab" "y" '(0 0) ent2 "")

;FST Slab
;(setq ent1 (FSTCrossSection "FSTSlab" "TR-700FL"))
;needs to consider:
;	1. 3RD left or right.
;	2. Tunnel offset.
;	3. Slab edges needs to be optimized.D >= 60 and L >= 80
;	4. Walkway left or right.

;calcuate the projection point form a givien point to a given line entity.
(defun ProjectionPoint (pt line)
  (if (and pt line)
    (progn
      (setq lineStart (trans (cdr (assoc 10 (entget line))) '0 '1))
      (setq lineEnd (trans (cdr (assoc 11 (entget line))) '0 '1))

      (setq v1 (mapcar '- pt lineStart))
      (setq v2 (mapcar '- lineEnd lineStart))
      
      (setq dot-product (apply '+ (mapcar '* v1 v2)))
      (setq scalar (/ dot-product (apply '+ (mapcar '* v2 v2))))

      (setq prjPoint (mapcar '+ lineStart (mapcar '* (list scalar scalar) v2)))

      ;(command "line" pt projectionPoint "")
    )
    (prompt (AL:T "msg.errorInvalidInput"))
  )
  prjPoint
)


;(vl-load-com)
;(setq pt (getpoint "\nEnter the point to project: "))
;(setq line (car (entsel "\nSelect the line entity: ")))
;(ProjectionPoint pt line)



; change UCS to a cross section of given point near a track
; By given point at right hand side, cant and slope
; 將UCS的原點設定到工作點(無超高時)，工作點+cant/2(有超高時)，X軸方向與T/R面平行。XY平面為橫斷面。
(defun PlinthSectionAt(P)
  (command "ucs" "w")
  (command "ucs" "na" "d" "TOR")
  (command "ucs" "na" "d" "CANTED")
  ;(command "plan" "" "zoom" "e")

  ;(setq pt (getpoint "Enter the point near the Track centerline: "))
  ;(setq p (car (getpw pt)))
  ;(setq p '1220)
  (setq point1 (getxyz p '0))
  (setq pt2 (getxyz p '1))
  (setq v1 (vector point1 pt2))
  (setq azi (geta p))
  (setq cant (* (getCant p T) -1.0))
  (setq s (/ (gets p) 100.0))
  (command "ucs" "na" "s" "TOR")
  (setq pt3 (list '0 (/ (abs cant) 2000.0))) ;cant/2 not yet modified with slope.
  (command "ucs" pt3 '(1 0) "") ;T/R with cant/2.
  (command "ucs" "z" (r2d (arcsin (/ cant 1507.0)))) ;cant
  (command "ucs" "na" "s" "CANTED")
  (command "ucs" "na" "r" "TOR")
  (command "plan" "" "zoom" "c" '(0 0) "3")
  
  (setq ent1 (CrossSection "LPlinth" "LFL"))
  (command "-block" "LSlab" "y" '(0 0) ent1 "")
  (setq ent2 (CrossSection "RPlinth" "RFL"))
  (command "-block" "RSlab" "y" '(0 0) ent2 "")


  (command "ucs" "na" "d" "TOR")
  (command "ucs" "na" "d" "CANTED")
  (command "ucs" point1 v1 "" "ucs" "x" '90)
  (command "ucs" "x" (r2d (atan s))) ;slope                                      
  (command "ucs" "na" "s" "TOR") ;ucs:TOR w/o cant and with slope.

  ;(command "plan" "" "zoom" "c" '(0 0) "1")
  
  ;(command "line" '(-0.7535 0) '(0.7535 0) "")
  ;(command "plan" "" "zoom" "c" '(0 0) '2)
  (setq pt1 (list '0 (/ (abs cant) 2000.0))) ;cant/2 not yet modified with slope.
  (command "ucs" pt1 '(1 0) "") ;T/R with cant/2.
  (command "ucs" "z" (r2d (arcsin (/ cant 1507.0)))) ;cant
  (command "ucs" "na" "s" "CANTED") ;ucs:TOR with cant and slope.
  (command "ucs" "na" "r" "TOR")
  
  (setq ent1 (insertedEntity "LSlab" '0))
  (setq ss1 (ssadd (entlast) ss1))
  (setq ent2 (insertedEntity "RSlab" '0))
  (setq ss2 (ssadd (entlast) ss2))
)

(defun RailSectionAt(P)
  (command "ucs" "w")
  (command "ucs" "na" "d" "TOR")
  (command "ucs" "na" "d" "CANTED")
  ;(command "plan" "" "zoom" "e")

  ;(setq pt (getpoint "Enter the point near the Track centerline: "))
  ;(setq p (car (getpw pt)))
  ;(setq p '1220)
  (setq point1 (getxyz p '0))
  (setq pt2 (getxyz p '1))
  (setq v1 (vector point1 pt2))
  (setq azi (geta p))
  (setq cant (* (getCant p T) -1.0))
  (setq s (/ (gets p) 100.0))

  (command "ucs" point1 v1 "" "ucs" "x" '90)
  (command "ucs" "x" (r2d (atan s))) ;slope                                      
  (command "ucs" "na" "s" "TOR") ;ucs:TOR w/o cant and with slope.

  ;(command "plan" "" "zoom" "c" '(0 0) "1")
  
  ;(command "line" '(-0.7535 0) '(0.7535 0) "")
  ;(command "plan" "" "zoom" "c" '(0 0) '2)
  (setq pt1 (list '0 (/ (abs cant) 2000.0))) ;cant/2 not yet modified with slope.
  (command "ucs" pt1 '(1 0) "") ;T/R with cant/2.
  (command "ucs" "z" (r2d (arcsin (/ cant 1507.0)))) ;cant
  (command "ucs" "na" "s" "CANTED") ;ucs:TOR with cant and slope.
  
  (setq ent1 (insertedEntity "L60E1" '0))
  (setq ss1 (ssadd (entlast) ss1))
  (setq ent2 (insertedEntity "R60E1" '0))
  (setq ss2 (ssadd (entlast) ss2))
)


(defun Plinth3D(p)
  (setq ss1 (ssadd))
  (setq ss2 (ssadd))
  ;(setq p 1220)
  (repeat 6
    (PlinthSectionAt p)
    (setq p (+ p '2.94))
  )
  (setq chkpt (entlast))
  (command "loft" ss1 "" "")
  (if (not (entnext chkpt))
    (progn
      (setq ss1 (reverseSS ss1))
      (command "loft" ss1 "" "")
    ))
  (setq vols (cons (Volume3DSolid (entlast)) vols))
  (setq chkpt (entlast))
  (command "loft" ss2 "" "")
  (if (not (entnext chkpt))
    (progn
      (setq ss2 (reverseSS ss2))
      (command "loft" ss2 "" "")
    ))
  (setq vols (cons (Volume3DSolid (entlast)) vols))

)

(defun Rail3D(p)
  (setq ss1 (ssadd))
  (setq ss2 (ssadd))
  ;(setq p 1220)
  (repeat 37
    (RailSectionAt p)
    (setq p (+ p '5.0))
  )
  (setq chkpt (entlast))
  (command "loft" ss1 "" "")
  (if (not (entnext chkpt))
    (progn
      (setq ss1 (reverseSS ss1))
      (command "loft" ss1 "" "")
    ))
  (setq vols (cons (Volume3DSolid (entlast)) vols))
  (setq chkpt (entlast))
  (command "loft" ss2 "" "")
  (if (not (entnext chkpt))
    (progn
      (setq ss2 (reverseSS ss2))
      (command "loft" ss2 "" "")
    ))
  (setq vols (cons (Volume3DSolid (entlast)) vols))

)

(defun CreatePlinth3D()
  (setq oldm (getvar 'osmode)) ;存儲目前設定。
  (setvar "osmode" '0) ; 關閉物件鎖點
  
  (setq vols 'nil)
  (setq ch '1470.15)
  (repeat 2
    (Plinth3D ch)
    (setq ch (+ ch '15))
  )
  (command "ucs" "na" "r" "TOR")
  (command "plan" "" "zoom" "c" '(0 0) '2)
  
  (setvar "osmode" oldm)
)

(defun CreateRail3D()
  (setq oldm (getvar 'osmode)) ;存儲目前設定。
  (setvar "osmode" '0) ; 關閉物件鎖點
  
  (setq vols 'nil)
  (setq ch '0)
  (repeat 8
    (Rail3D ch)
    (setq ch (+ ch '180))
  )
  (command "ucs" "na" "r" "TOR")
  (command "plan" "" "zoom" "c" '(0 0) '2)
  
  (setvar "osmode" oldm)
)


(defun reverseSS(ss)
  (setq lenss (sslength ss))
  (setq counter lenss)
  (setq Tempss (ssadd))
  (repeat lenss
    (setq counter (1- counter))
    (setq Tempss (ssadd (ssname ss counter) Tempss))
    )
  )

;(Plinth3D 1170)
;(RailSectionAt 1170)
;(PlinthSectionAt 1170)

;(Volume3DSolid (entlast))
;  (setq ss1 (ssadd))
;  (setq ss2 (ssadd))
;  (command "rectangle" '(-1.2 -0.4) '(-0.3 -0.222))
;  (setq ss1 (ssadd (entlast) ss1))
;  (command "rectangle" '(0.3 -0.4) '(1.2 -0.222))
;  (setq ss2 (ssadd (entlast) ss2))
;  (command "ucs" "w" "plan" "")
  ;(command "loft" ss1 "" "")
  ;(command "loft" ss2 "" "")



(defun c:ucsTOR()
  (command "ucs" "na" "r" "TOR")
  (command "plan" "" "zoom" "c" '(0 0) "1")
)

; cross product method 1
(defun vxv1 (v1 v2) ;Execution Time: 3.1 ns
    (list (- (* (cadr v1) (caddr v2)) (* (caddr v1) (cadr v2)))
          (- (* (caddr v1) (car v2)) (* (car v1) (caddr v2)))
          (- (* (car v1) (cadr v2)) (* (cadr v1) (car v2)))
    )
)

; cross product method 2
(defun vxv2 (A B) ;Execution Time: 9.3 ns 3 times slower.
  (mapcar '(lambda (i) (- (* (nth i A) (nth (rem (1+ i) 3) B)) (* (nth (rem (1+ i) 3) A) (nth i B)))) 
          '(1 2 0))  
)

;dot-product
(defun dot-product (v1 v2)
  (apply '+ (mapcar '* v1 v2))
)

;  2023/11/16 Test execution time of function------------------------------------------------------------------------------------
(defun get-current-time ()
  (getvar 'MILLISECS)
)

(defun test-execution-time1 ()
  (setq start-time (get-current-time))
  (repeat 10000
    (setq result (vxv1 v1 v2))) ;<--------------Function to be test
  (setq elapsed-time (/ (- (get-current-time) start-time) 10.0))
  (princ (strcat (AL:T "msg.result1") (vl-princ-to-string result) (AL:T "txt.executionTime") (rtos elapsed-time 2 3) " ns\n"))
  (princ)
)

(defun test-execution-time2 ()
  (setq start-time (get-current-time))
  (repeat 10000
    (setq result (vxv2 v1 v2))) ;<--------------Function to be test
  (setq elapsed-time (/ (- (get-current-time) start-time) 10.0))
  (princ (strcat (AL:T "msg.result2") (vl-princ-to-string result) (AL:T "txt.executionTime") (rtos elapsed-time 2 3) " ns\n"))
  (princ)
)

;(test-execution-time1)
;(test-execution-time2)
;--------------------------------------------------------------------------------------------------------------------

;middle point
(defun midPoint(pt1 pt2)
  (mapcar '(lambda (x y) (/ (+ x y) 2.0)) pt1 pt2)
)

; 2023/11/17 Project Point on a plane -------------------------------------------------------------------------
(defun calOrigin(plane)
  (setq D (cadddr plane))
  (cond
    ((/= (car plane) 0) (list (/ D (car plane)) 0 0))
    ((/= (cadr plane) 0) (list 0 (/ D (cadr plane)) 0))
    ((/= (caddr plane) 0) (list 0 0 (/ D (caddr plane))))
  )
)

(defun scaled_vector(scale vector) 
  (mapcar '* vector (list scale scale scale))
)

(defun point-projection (pt plane) ;plane Ax+By+Cz=D
  (setq orig (calOrigin plane))
  (setq v (vector orig pt))
  (setq normal (reverse (cdr (reverse plane))))
  (setq magnitude (sqrt (dot-product normal normal)))
  (setq normal (scaled_vector (/ 1.0 magnitude) normal))  
  (setq dist (dot-product v normal))
  (vector (scaled_vector dist normal) pt)  
)

;| Example Usage:
(setq pt (list 1.0 2.0 3.0))
(setq plane (list 2.0 3.0 4.0 -10.0))
(setq projection (point-projection pt plane))
(setq D (cadddr plane))
(command "3dface" (list (/ D (car plane)) 0 0) (list 0 (/ D (cadr plane))) (list 0 0 (/ D (caddr plane))) "" "")
(command "3dpoly" pt projection "")
|;

;--------------------------------------------------------------------------------------------------------------------

;2023/11/20
;計算在(setq ent (entlast)) 之後新增的圖元數量。
;ents: 儲存所有的圖元名稱。可以用來設計UNDO: (mapcar 'entdel ents)的功能。
(defun countObj(ent)
  (setq ents nil)
  (while (setq ent (entnext ent))
    (setq ents (append ents (list ent)))
  )
  (length ents)
)

;2023/11/21 
(defun ListCols()
  (setq ent (car (entsel (AL:T "prm.selectABlock2"))))
  (setq Cols 'nil) ; Cols用來存放所有屬性標籤
  (while (setq col (assoc '2 (entget (setq ent (entnext ent))))) ;是否有屬性標籤
    (setq Cols (append Cols (list (cdr col)))) ;將屬性標籤併入Cols。
  )
)

;2023/11/22 將線形的0-999每公尺一點的座標高程值存到c:\temp\nez.txt \t隔開。
(defun c:nez()
  (setq file-path "c:\\temp\\nez.txt")
  (setq file (open file-path "w"))
  (setq ch 0.0)
  (repeat 1000
    (setq xyz (getxyz ch 0))
    (setq data-string (strcat (rtos (car xyz) 2 5) "\t" (rtos (cadr xyz) 2 5) "\t" (rtos (caddr xyz) 2 5)))
    (write-line data-string file)
    (setq ch (1+ ch))
  )
  (close file)
  (prompt (strcat (AL:T "msg.dataSavedToFile") file-path))    
)

;2023/12/01 insertAt, removeAt, replaceAt and swap of items in a list.
; x - [any] Item to be inserted
; n, m - [int] Zero-based index at which to insert item
; l - [lst] List in which item is to be inserted
(defun insertAt ( x n l ) ; by lee Mac
  (if (>= n (length l))
    (append l (list x)) ;Insert after the last element of the list.
    (cond
        (   (null l) nil)
        (   (< 0  n) (cons (car l) (insertAt x (1- n) (cdr l))))
        (   (cons x l))
    )
  )	 
)

(defun removeAt (n l)
  (cond
    ((null l) nil)
    ((= n 0) (cdr l))
    (t (cons (car l) (removeAt (1- n) (cdr l))))
  )
)

(defun replaceAt (x n l)
  (cond
    ((null l) nil)
    ((< n 0) l)
    ((= n 0) (cons x (cdr l)))
    (t (cons (car l) (replaceAt x (1- n) (cdr l))))
  )
)

(defun swap (n m l)
  (if (and (< n (length l)) (< m (length l)))
      (replaceAt (nth m l) n (replaceAt (nth n l) m l))
    l)
)



;; Example usage:
; (setq myList '(1 2 3 4 5))
; (insertAt 99 0 myList)
; (removeAt 4 myList)
; (replaceAt 99 4 myList)
; (swap 1 4 myList)

; Test if the string str contents only digits.
(defun isnumeric(str)
(apply 'and (mapcar '(lambda (c) (if (and (> c 47) (< c 58)) T 'nil)) (vl-string->list str))))
;usage: (isnumeric "a1234")-->nil, (isnumeric "1234")-->T


;112/12/16 point is on the line segment or not.
(defun point-on-line (pt line-start line-end tolerance)
  (setq dx1 (- (cadr line-end) (cadr line-start)))
  (setq dy1 (- (car line-end) (car line-start)))
  (setq dx2 (- (cadr pt) (cadr line-start)))
  (setq dy2 (- (car pt) (car line-start)))

  (if (and (= (* dx1 dy2) (* dx2 dy1))
           (<= (+ (distance line-start pt) (distance line-end pt)) 
               (+ tolerance (distance line-start line-end))))
      t
      nil)
)
;; Example usage with tolerance of 0.0001:
;|(progn
(setq start-point '(0.0 0.0))
(setq end-point '(5.0 5.0))
(setq test-point '(4.0 4.0))
(setq tolerance 0.0001)

(if (point-on-line test-point start-point end-point tolerance)
    (princ (AL:T "msg.thePointIsOnThe"))
    (princ (AL:T "msg.thePointIsNotOn"))
)
(princ)
)
|;

;
(defun c:dataStudy()
 (setq entdata (entget (setq ent (car (entsel))))))

;2023/12/19
;getApointOnPline 取得點選導電軌(pline)的點。
(defun getApointOnPline	()
  (setq i '0)
  (setq ss (ssget)) ;ss: 聚合線的選集。
  (repeat (sslength ss)
    (setq ent (ssname ss i))
    (setq plen (vla-get-length (vlax-ename->vla-object ent))) ;聚合線長度
    (setq pt (vlax-curve-getPointAtParam ent '0.31415)) ;聚合線座標 @0.31415
    (setq i (1+ i))
    (princ (strcat (rtos plen '2 '5)
		   "\t"
		   (rtos (car pt) '2 '5)
		   "\t"
		   (rtos (cadr pt) '2 '5)
		   "\n"
	   )
    )
  )
)

;(setq ActiveCellName (vlax-get-property (vlax-get-property myxl "ActiveCell") "Address" '0 '0 '1 '0 '0))

;2023/12/19 TRCC by Jack: 座標X值從ActiveCell開始, 直到空格。
(defun c:JTRRC()
  (setq row (vlax-get-property (vlax-get-property myxl "ActiveCell") "Address" '0 '0 '1 '0 '0)) 
  (while (setq e (getcell row))  
    (setq n (getcell (nextcolumn row)))
    (command "zoom" "c" (list e n) '10)
    (setq s1 (nentselp (list e n)))
    (setq ent (car s1))
    (setq plen (vla-get-length (vlax-ename->vla-object ent))) ;聚合線長度
    (putcell (nextcolumn (nextcolumn (nextcolumn row))) (rtos plen '2 '5))
    (setq pt (cadr s1))
    (ThirdRailCount pt)
    (setq row (nextrow row))
  )
)

;2023/12/27
;(GetExcel) required
(defun ActiveCellMove(r c) ; r, c: integer, row column reletive to ActiveCell.
  (vlax-invoke-method (vlax-get-property (vlax-get-property myxl "ActiveCell") "OffSet" r c) "Activate"))

(defun GetActiveCell(r c property)
  (vlax-variant-value (vlax-get-property (vlax-get-property (vlax-get-property myxl "ActiveCell") "OffSet" r c) property)))

(defun SetActiveCell(r c Value) ;Value: String only.
  (vlax-put-property (vlax-get-property (vlax-get-property myxl "ActiveCell") "OffSet" r c) "Value2" Value))

(defun ActiveCellRight()
  (ActiveCellMove '0 '1))

(defun ActiveCellLeft()
  (ActiveCellMove '0 '-1))

(defun ActiveCellUp()
  (ActiveCellMove '-1 '0))

(defun ActiveCellDown()
  (ActiveCellMove '1 '0))

;(getExcel)
;(ActiveCellRight)
;(ActiveCellLeft)
;(ActiveCellUp)
;(ActiveCellDown)
;(GetActiveCell '0 '1 "Text") return type always String
;(GetActiveCell '0 '1 "Value") return type depend on Cell value.
;(SetActiveCell '1 '-1 "123.456") input shall be string, ex. "123.456", only.

;2023/12/27
;List vertices of polyline
;ent - entname of a polyline
(defun ListPolylineVertices(ent)
  (setq entdata (entget ent))
  (setq pts '())
  (while (setq pt (assoc '10 entdata))
	  (setq entdata (cdr (member pt entdata)))
  	(setq pts (append pts (list (cdr pt))))
  )
  pts
)

;(ListPolylineVertices (car (entsel)))

;points - 2D point list.
(defun BoundingBoxofPts(points)
  (setq xMax (caar points))
  (setq xMin (caar points))
  (setq yMin (cadar points))
  (setq yMax (cadar points))
  
  (foreach pt points
    (if (< (car pt) xMin) (setq xMin (car pt)))
    (if (> (car pt) xMax) (setq xMax (car pt)))
    (if (< (cadr pt) yMin) (setq yMin (cadr pt)))
    (if (> (cadr pt) yMax) (setq yMax (cadr pt)))
  )
  (list (- xMax xMin) (- yMax yMin))
)

;2024/01/02
;接圖線文字------需有動態圖塊MatchLine。
;Reference dwg at U:\教育訓練\05 AutoLisp\X_PLAN-Jack_Revised.dwg
(defun c:MatchLine()
  (setvar "attdia" '0)
  (if (/= (setq num (getint (AL:T "prm.enterForNoDrawingNumber"))) 'nil)
    (command "insert" "MatchLine" pause "1" "" "" "TO" (strcat "CR581/02461-14/" (format num "000")))
    (command "insert" "MatchLine" pause "1" "" "" "" "") ;4"": YScale, rotationAngle, "TO" "DWGNO"
  )
  (command "chspace" (entlast) "" "")
  (setvar "attdia" '1)
)

;刪除接圖線文字
(defun c:removeAllMatchLine()
  (foreach layout (layoutlist)
    (setq ss (ssget "_X" (list '(0 . "INSERT") (cons '410 layout))))
    (setq ss1 (ssadd))
    (setq i '0)
    (repeat (sslength ss)
      (if (= (count:effectivename (ssname ss i)) "MatchLine") (ssadd (ssname ss i) ss1))
        (setq i (1+ i)))
    (command "layout" "s" layout)
    (command "erase" ss1 ""))
)

;(c:removeAllMatchLine)

;; Set Attribute Values  -  Lee Mac
;; Sets the block attributes whose tags are found in the supplied
;; assocation list to their associated values.
;; Arguments:
;; blk - [ent] Block (Insert) Entity Name
;; lst - [lst] Association list of ((<TAG> . <Value>) ... )
;; Returns: nil

(defun LM:SetAttributeValues ( blk lst / enx itm )
    (if (= "ATTRIB" (cdr (assoc 0 (setq enx (entget (setq blk (entnext blk)))))))
        (if (setq itm (assoc (strcase (cdr (assoc 2 enx))) lst))
            (progn
                (if (entmod (subst (cons 1 (cdr itm)) (assoc 1 enx) enx))
                    (entupd blk)
                )
                (LM:SetAttributeValues blk lst)
            )
            (LM:SetAttributeValues blk lst)
        )
    )
)

; 2024/01/03
; To be used with U:\教育訓練\05 AutoLisp\ChainageBlockStudy.dwg
(defun LM:setdynpropvalue ( blk prp val )
    (setq prp (strcase prp))
    (vl-some
       '(lambda ( x )
            (if (= prp (strcase (vla-get-propertyname x)))
                (progn
                    (vla-put-value x (vlax-make-variant val (vlax-variant-type (vla-get-value x))))
                    (cond (val) (t))
                )
            )
        )
        (vlax-invoke blk 'getdynamicblockproperties)
    )
)


;(setq ent (car (entsel)))
;(LM:setdynpropvalue (vlax-ename->vla-object ent) "距離1" '18) (command "regen")
;(LM:setdynpropvalue (vlax-ename->vla-object ent) "翻轉狀態1" '1) (command "regen")
;(LM:setdynpropvalue (vlax-ename->vla-object ent) "翻轉狀態1" '0) (command "regen")

;; Get Dynamic Block Property Value  -  Lee Mac
;; Returns the value of a Dynamic Block property (if present)
;; blk - [vla] VLA Dynamic Block Reference object
;; prp - [str] Dynamic Block property name (case-insensitive)

(defun LM:getdynpropvalue ( blk prp )
    (setq prp (strcase prp))
    (vl-some '(lambda ( x ) (if (= prp (strcase (vla-get-propertyname x))) (vlax-get x 'value)))
        (vlax-invoke blk 'getdynamicblockproperties)
    )
)
;(LM:getdynpropvalue (vlax-ename->vla-object (car (entsel))) "翻轉狀態2")

;2024/01/06 
;Add text besides a block with given offset from insertion point
;set units to azimuth radians: 
;(setq oldUnits (mapcar 'getvar '(aunits angdir angbase))) ;Store units setting
;(mapcar 'setvar '(aunits angdir angbase) (list '3  '1  (/ pi 2.0))) ;set units to azimuth radians 
;(mapcar 'setvar '(aunits angdir angbase) oldUnits) ;reStore units setting
(defun addText2Blk()
  (princ)
)

;2024/01/12
;Sumihatsu Text extend fail, solved by entmod.
;Sample dwg file to be solved: U:\教育訓練\05 AutoLisp\240112 trial.dwg
(defun c:updText()
  (setq ss (ssget "X" '((100 . "AcDbText"))))
  (setq i '0)
  (repeat (sslength ss)
    (entmod (entget (ssname ss i)))
    (setq i (1+ i))
  )
)

;Modification Machine. Done @ 2024/01/16
;Launched by AutoCAD VBA to open dwg file, execution function and data listed in Excel sheet.
(defun c:modMachine() (princ (AL:T "msg.clickTheDrawingCheckButton")))

;FST Slab cross section generator @ 2D XY plane.
;
(defun FSTSlabSectionAt(p)
(progn
  (setq p '100)
  (command "ucs" "w")
  (command "ucs" "na" "d" "TOR")
  (command "ucs" "na" "d" "CANTED")
  ;(command "plan" "" "zoom" "e")

  ;(setq pt (getpoint "Enter the point near the Track centerline: "))
  ;(setq p (car (getpw pt)))
  ;(setq p '1220)
  (setq point1 (getxyz p '0))
  (setq pt2 (getxyz p '1))
  (setq v1 (vector point1 pt2))
  (setq azi (geta p))
  (setq cant (* (getCant p T) -1.0))
  (setq s (/ (gets p) 100.0))
  (command "ucs" pause "")
  (command "ucs" "na" "s" "TOR")
  (setq pt3 (list '0 (/ (abs cant) 2000.0))) ;cant/2 not yet modified with slope.
  (command "ucs" pt3 '(1 0) "") ;T/R with cant/2.
  (command "ucs" "z" (r2d (arcsin (/ cant 1507.0)))) ;cant
  (command "ucs" "na" "s" "CANTED")
  (command "ucs" "na" "r" "TOR")
  (command "plan" "" "zoom" "c" '(0 0) "3000")
  
  (setq ent1 (FSTCrossSection "FSTSlab" "TR-700FL"))
  (command "-block" "LSlab" "y" '(0 0) ent1 "")
)

  (command "ucs" "na" "d" "TOR")
  (command "ucs" "na" "d" "CANTED")
  (command "ucs" point1 v1 "" "ucs" "x" '90)
  (command "ucs" "x" (r2d (atan s))) ;slope                                      
  (command "ucs" "na" "s" "TOR") ;ucs:TOR w/o cant and with slope.

  (setq pt1 (list '0 (/ (abs cant) 2000.0))) ;cant/2 not yet modified with slope.
  (command "ucs" pt1 '(1 0) "") ;T/R with cant/2.
  (command "ucs" "z" (r2d (arcsin (/ cant 1507.0)))) ;cant
  (command "ucs" "na" "s" "CANTED") ;ucs:TOR with cant and slope.
  (command "ucs" "na" "r" "TOR")
  
  (setq ent1 (insertedEntity "LSlab" '0))
  (setq ss1 (ssadd (entlast) ss1))
)

;Customize for GM01 Taoyuan Green Line FST in bored tunnel.
(defun FSTCrossSection(slab  slabChk CFL Track Tunnel offset wwLR 3rdLR)
  	(command "ucs" "NA" "R" "CANTED")
	(setq ent1 (insertedEntity slab '0))
	(setq ent5 (insertedEntity slabChk '0))
	      
  	(command "ucs" "NA" "R" "TOR")
	(setq ent2 (insertedEntity2 CFL '0 wwLR))

  	;apply tunnel offset
  	(command "move" ent2 "" "0,0" (list offset '0))
  
  	(setq pt1 (Bgnpt ent1))
  	(setq pt1-1 (Bgnpt ent1))
  	(setq pt2 (Endpt ent1))
	(setq pt3 (Bgnpt ent2))
  	(setq pt4 (Endpt ent2))
	(setq pt5 (Bgnpt ent5))
  	(setq pt6 (Endpt ent5))
  
	(command "extend" pt3 "" pt5 pt6 "")
  	(setq pt5 (Bgnpt ent5))
  	(setq pt6 (Endpt ent5))
	(entdel ent5)
  
	(command "extend" pt3 "" pt1 pt2 "")
	(command "trim" pt1 "" pt3 pt4 "")
  
  	(setq pt1 (Bgnpt ent1))
  	(setq pt2 (Endpt ent1))

	;(command "explode" ent1 "")
  	;(setq ent1 (entlast))
  	(setq ent1pts (ListPolylineVertices ent1))
	(command "line" (trans (car ent1pts) '0 '1) (trans (cadr ent1pts) '0 '1) "")
  	(setq ent5 (entlast))
  	(setq projPt1 (ProjectionPoint pt5 ent5))
  	(setq projPt2 (ProjectionPoint pt6 ent5))

  	; output X of pt5, pt6 as edge points of slab.
  	(setq c1 (cos (arcsin (/ cant 1507.0)))) 
  	(setq Lplinepts (append Lplinepts (list (getxy p (/ (+ '0.025 (car pt5)) c1)))))
  	(setq Rplinepts (append Rplinepts (list (getxy p (/ (- (car pt6) '0.025) c1)))))
  
;(GetFSTCrossSection "FSTSlabTR-258" "FSTSlabTR-338" "TR-700FL" "3RLeftTrack" "FSTInvertTR-700" '-0.060 '-1 '1)
;(GetFSTCrossSection "FSTSlabTR-258" "FSTSlabTR-338" "TR-700FL" "3RLeftTrack" "FSTInvertTR-700" '-0.060 '1 '1)

  	;points of ent2
  	(setq ent2pts (ListPolylineVertices ent2))
	(setq bYQL 'nil bYQR 'nil)
	(setq ptL1 (trans (cadr ent2pts) '0 '1)) 
  
  	(command "pline")
  	;check one end of ent2
  	(if (= (caar ent2pts) (caadr ent2pts))
	  (if (<  (- (cadar ent2pts) (cadadr ent2pts)) '0.080)
	    (progn (command pt5 projPt1) (setq trimPt1 pt5))
	    (progn (command pt1) (setq bYQL T ptL1 (midPoint pt1 ptL1) trimPt1 pt1))	;consider chamfer
	  )
	  (progn (command pt5 projPt1)
	  (setq trimPt1 pt5))
	)
  
  	;check the other end of ent2
	(setq ent2pts (reverse ent2pts))
  	(setq ptR1 (trans (cadr ent2pts) '0 '1)) 
  	(if (= (caar ent2pts) (caadr ent2pts))
	  (if (<  (- (cadar ent2pts) (cadadr ent2pts)) '0.080)
	    (progn (command projPt2 pt6 "") (setq trimPt2 pt6))
	    (progn (command pt2 "") (setq bYQR T ptR1 (midPoint pt2 ptR1) trimPt2 pt2)) ;consider chamfer
	  )
	  (progn (command projPt2 pt6 "")
	  (setq trimPt2 pt6))
	)
  
  	(entdel ent1)
    	(entdel ent2)
  	(entdel ent5)
  
  	(setq ent1 (entlast))
  	(setq ent2 (insertedEntity2 CFL '0 wwLR))

  	;apply tunnel offset
  	(command "move" ent2 "" "0,0" (list offset '0))
	(setq pt3 (Bgnpt ent2))
  	(setq pt4 (Endpt ent2))

  	(setq pt1-2 (midPoint trimPt1 trimPt2))
  	(command "pline" trimPt1 trimPt2 "")
  	(setq trimline (entlast))
	(command "trim" pt1-2 "" pt3 pt4 "")
  	(command "erase" trimline "")

  	(command "chamfer" "d" '0.025 "")
  	(command "chamfer" "p" ent1)

  	(if bYQL (command "chamfer" pt1-1 ptL1))
  	(if bYQR (command "chamfer" pt1-1 ptR1))
  
  	;(entdel ent4)
  	;(entdel ent3)

  	(command "join" ent1 ent2 "")
  	(command "move" (entlast) "" "0,0" "0,0.040")
  	(setq slabPolyLine (entlast))
  
  	(command "ucs" "NA" "R" "CANTED")
  	(setq ent3 (insertedEntity1 Track '0))
  	(command "ucs" "NA" "R" "TOR")
	(setq ent4 (insertedEntity1 Tunnel '0))
  	(command "move" ent4 "" "0,0" (list offset '0))

  	(if (= 3rdLR '1) (mrrorBlkAtYaxis ent3))
  	(if (= wwLR '-1) (mrrorBlkAtYaxis ent4))

  	slabPolyLine
)

;Mirror the Block by Negative its Xscale.
(defun mrrorBlkAtYaxis(ent)
  (setq entdata (entget ent))
  (setq Xscale (assoc '41 entdata))
  (setq XscaleNeg (cons '41 (* -1.0 (cdr Xscale))))
  (entmod (subst XscaleNeg Xscale entdata))
)

(defun GetFSTCrossSection(slab slabChk CFL Track Tunnel offset wwLR 3rdLR)
  (setq pt (getpoint (AL:T "prm.enterAPointNearThe")))
  ;(setq pt '(281708.0 2.76426e+06 0.0)) ;For debug
  (setq p (car (getpw pt)))
  (setq wp (getpoint (AL:T "prm.workPoint")))
  ;(setq wp '(281737.0 2.76424e+06 0.0)) ;For debug 
  (setq offset (/ (getH p) 1000.0)) ;override the given offset.
(GetFSTCrossSection1 slab slabChk CFL Track Tunnel offset wwLR 3rdLR p wp)
)

;(GetFSTEdges "FSTSlabTR-258" "FSTSlabTR-338" "TR-700FL" "3RLeftTrack" "FSTInvertTR-700" '-0.060 '-1 '1)
(defun GetFSTEdges(slab slabChk CFL Track Tunnel offset wwLR 3rdLR)
  ;initial the edge points list
  (setq Lplinepts 'nil Rplinepts 'nil)
  
  (setq pt (getpoint (AL:T "prm.enterTheStartPointNear")))
  (setq p1 (car (getpw pt)))
  (setq pt (getpoint (AL:T "prm.enterTheStartPointNear")))
  (setq p2 (car (getpw pt)))
  (setq p p1)
  (while (< p p2) 
    ;(setq wp (getpoint "Work point: "))
    (setq wp '(281737.0 2.76424e+06 0.0)) ;For debug
    (setq offset (/ (getH p) 1000.0)) ;override the given offset.
    (setq entMark (entlast)) ;A mark for deletion from the next created entity.
    (GetFSTCrossSection1 slab slabChk CFL Track Tunnel offset wwLR 3rdLR p wp)
    (delEnts entMark)
    (setq p (+ 1 p))
  )
  (command "ucs" "w")
  (command "zoom" "c" (car Lplinepts) "50")
  
  (setq oldm (getvar 'osmode)) ;存儲目前設定。
  (setvar "osmode" '0) ; 關閉物件鎖點

  (drawFSTedge Lplinepts)
  (drawFSTedge Rplinepts)
  
  (setvar "osmode" oldm)

  
)
;(setq ent entMark)
(defun delEnts (ent)
  (setq ss (ssadd))
  (while (setq ent (entnext ent))
    (setq ss (ssadd ent ss))
  )
  (command "erase" ss "")
)

(defun drawFSTedge(pts)
  (command "pline")
  (foreach pt pts (command pt))
  (command "")
)

;collect pts and draw it as pline
;(drawFSTedge pts)
;(progn (setq pts 'nil) (while (setq pt (getpoint "point: \n")) (setq pts (append pts (list pt)))))

(defun GetFSTCrossSection1(slab slabChk CFL Track Tunnel offset wwLR 3rdLR p wp)
  (setq oldm (getvar 'osmode)) ;存儲目前設定。
  (setvar "osmode" '0) ; 關閉物件鎖點

  
  (command "ucs" "w")
  (command "ucs" "na" "d" "TOR")
  (command "ucs" "na" "d" "CANTED")

  (setq cant (* (getcant p T) -1.0))
  
  
  (command "ucs" wp "")
  (command "ucs" "na" "s" "TOR")
  (setq pt3 (list '0 (/ (abs cant) 2000.0))) ;cant/2 not yet modified with slope.
  (command "ucs" pt3 '(1 0) "") ;T/R with cant/2.
  (command "ucs" "z" (r2d (arcsin (/ cant 1507.0)))) ;cant
  (command "ucs" "na" "s" "CANTED")
  (command "ucs" "na" "r" "TOR")
  (command "plan" "" "zoom" "c" '(0 0) "3")

  (setq ent1 (FSTCrossSection slab slabChk CFL Track Tunnel offset wwLR 3rdLR)) ;slabChk: block (name: FSTSlabTR-338) to check the chammfer >=60 or 80mm。
  ;(command "-block" "LSlab" "y" '(0 0) ent1 "")

  (command "ucs" "w")
  (setvar "osmode" oldm)
)

;See U:\教育訓練\05 AutoLisp\ACAD-ALN-HOR-BRN+5_-Model_套繪道岔.dwg for example.
; GetFSTCrossSection(slab slabChk CFL Track Tunnel offset wwLR 3rdLR) 3rdLR, wwLR=-1 (Left) 1(Right)
;(GetFSTCrossSection "FSTSlabTR-258" "FSTSlabTR-338" "TR-700FL" "3RLeftTrack" "FSTInvertTR-700" '-0.202 '-1 '1)

;Make command line options
(defun c:FSTCrossSection()
  (setq option T)
  (setq configstr (getsetting "FST" "CrossSection" "configStr" "(\"FSTSlabTR-258\" \"FSTSlabTR-338\" \"TR-700FL\" \"3RLeftTrack\" \"FSTInvertTR-700\" -0.060 -1 1)"))
  (setq cfglst (read configstr))
  (while option
    (initget 128 (AL:T "txt.settingsSShowVFst"))
    (if (null (setq option (getkword (AL:T "prm.enterAnOptionSettingsS2"))))
      (setq option "Enter")
    )
    (setq option (strcase option))
    (cond ;根據選擇執行相應的程式。
      ((equal option "S")
        (progn
          (setq configStr (getstring (AL:T "prm.enterTheSettingValue2")))
	  (savesetting "FST" "CrossSection" "configStr" configStr)
        )
       )
      ((equal option "V")
      (princ configstr))
      ((equal option "E")
       (eval (cons 'GetFSTEdges (read configstr))))
      ((equal option "U")
       (eval (cons 'GetFSTCrossSection (read configstr))))
      ((equal option "1")
       (progn (setq cfglst (replaceAt '-1 6 cfglst))
	 (setq configstr (vl-prin1-to-string cfglst))
	 (princ configstr)))
      ((equal option "2")
       (progn (setq cfglst (replaceAt '1 6 cfglst))
	 (setq configstr (vl-prin1-to-string cfglst))
	 (princ configstr)))
      ((equal option "3")
       (progn (setq cfglst (replaceAt '-1 7 cfglst))
	 (setq configstr (vl-prin1-to-string cfglst))
	 (princ configstr)))
      ((equal option "4")
       (progn (setq cfglst (replaceAt '1 7 cfglst))
	 (setq configstr (vl-prin1-to-string cfglst))
	 (princ configstr)))      
      ((equal option "X")
      (setq option 'nil)(savesetting "FST" "CrossSection" "configStr" configStr))
      (t
      (setq option 'nil)(savesetting "FST" "CrossSection" "configStr" configStr)))
    
  )
  (princ)
)


;test the FST slab with different cant
(defun FSTvsCANT(cant wp)

  (command "ucs" "w")
  (command "ucs" "na" "d" "TOR")
  (command "ucs" "na" "d" "CANTED")
  (setq cant (* cant -1.0))

  (command "ucs" wp "")
  (command "ucs" "na" "s" "TOR")
  (setq pt3 (list '0 (/ (abs cant) 2000.0))) ;cant/2 not yet modified with slope.
  (command "ucs" pt3 '(1 0) "") ;T/R with cant/2.
  (command "ucs" "z" (r2d (arcsin (/ cant 1507.0)))) ;cant
  (command "ucs" "na" "s" "CANTED")
  (command "ucs" "na" "r" "TOR")
  (command "plan" "" "zoom" "c" '(0 0) "3")
  
  (setq ent1 (FSTCrossSection "FSTSlab" "TR-700FL" "3RLeftTrack" "FSTInvertTR-700" '-0.060 '-1 '1))
  ;(command "-block" "LSlab" "y" '(0 0) ent1 "")
)

;|(progn
  (setq cantvar '140)
  (setq x '0)
  (repeat 27 
  (FSTvsCANT (setq cantvar (- cantvar 10)) (list (* '4500 x) '7000))
  (setq x (1+ x))))
|;

;Slab L/R end alogritm:
;pt1.x == pt2.x --> vertical length>80 -->ok,  vertical length<80 use option 2
;pt1.x /= pt2.x --> use option 2
;option 2: add two points and one side.-> redraw the slab surface pline.
;Extend TR-338 two sides gets two end points.
;Generate the slab cross setions. Apply Slab L/R end alogritm.

;Slab Rebar generator.
(defun SlabRebar() (princ (AL:T "msg.toBeImplemented")))


;2024/1/30
;如果有打中文字，在VSC要設定成Big5(右下角)。

;2024/3/4
; 佈設道板Ver3.1.lsp, 只畫一座(多座), 控制選單, 間距等參數export到Excel供產生四合一圖使用。

;2024/08/30
(defun c:FilletPoints ( / pt1 pt2 pt3 pt4 r angle1 angle2 bisector pt-center pt-tangent1 pt-tangent2)
  ;; 提示用者輪入點和半徑
  (setq pt1 (getpoint (AL:T "prm.selectFirstPointOfFirst")))
  (setq pt2 (getpoint pt1 (AL:T "txt.selectSecondPointOfFirst")))
  (setq pt3 (getpoint (AL:T "prm.selectFirstPointOfSecond")))
  (setq pt4 (getpoint pt3 (AL:T "txt.selectSecondPointOfSecond")))
  (setq r (getdist (AL:T "prm.enterTheRadiusOfThe")))

  ;; 計算兩線段的角度
  (setq angle1 (angle pt1 pt2))
  (setq angle2 (angle pt3 pt4))

  ;; 計算角平分線的方向
  (setq bisector (/ (+ angle1 angle2) 2))

  ;; 計算圓心的位置
  (setq pt-center (polar (inters pt1 pt2 pt3 pt4 nil) bisector (/ r (sin (/ (- angle2 angle1) 2)))))

  ;; 計算切點的位置
  (setq pt-tangent1 (polar pt-center (+ bisector (/ pi 2)) r))
  (setq pt-tangent2 (polar pt-center (- bisector (/ pi 2)) r))

  ;; 顯示結果
  (princ (AL:T "msg.tangentPoint1"))
  (princ pt-tangent1)
  (princ (AL:T "msg.tangentPoint2"))
  (princ pt-tangent2)

  (princ) ;; 結束函式
)

;2024/09/19 acLibCS.dll AutoLisp 函數演示(1): getxy, geta, petpw, DrawOffsetline
;dwg file@ U:\GM01 桃園捷運綠線\技術文件\0505E 浮動式道床施工圖及工作圖(GC02)\CAD\XREF\_XREF_SET_G02-F-UP.dwg
(defun c:addA()

(defun text-entmake(pt ang textstr)
(entmake (list
	   '(0 . "TEXT") '(67 . 0)
	     '(410 . "Model") '(8 . "0") '(100 . "AcDbText") (cons 10 pt) '(40 . 0.11)
	     (cons 1 textstr) (cons 50 ang) '(41 . 1.0) '(51 . 0.0) '(7 . "MtXpl_sino2_shxsino1") '(71 . 0) '(72 . 1) ;1: 中心, 4:中央。
	     (cons 11 pt) '(210 0.0 0.0 1.0) '(73 . 1))))

  (setq bContinue nil)
  (setq ch (car (setq pw (getpw (getpoint (AL:T "prm.point1"))))))
  (setq LR (if (> (cadr pw) 0) 1.0 -1.0))
  (OsmodeOff)
  (setq EXLO 2.83) ;Extension line offset from track centerline
  (setq pt (getxy ch (* EXLO LR)))
  ;(command "circle" pt 0.5)
  (setq ang (- 90 (r2d (geta ch))))
  (command "insert" "左箭頭" pt 1 "" ang)
  (setq ang (+ ang (* (1+ LR) 90.0)))
  (command "insert" "DIM-LINE" pt 1 "" ang)
  (OsmodeReturn)
  (while (setq pt2 (getpoint (AL:T "prm.point22")))
    (OsmodeOff)
    (if bContinue (progn 
                    (setq pt (getxy ch (* EXLO LR)))
                    (setq ang (- 90 (r2d (geta ch))))
                    (command "insert" "左箭頭" pt 1 "" ang)))
    (setq ch2 (car (getpw pt2)))
    (setq pt (getxy ch2 (* EXLO LR)))
    (setq ang (- 90 (r2d (geta ch2))))
    (command "insert" "右箭頭" pt 1 "" ang)
    (setq ang (+ ang (* (1+ LR) 90.0)))
    (command "insert" "DIM-LINE" pt 1 "" ang)
    (DrawOffsetline ch ch2 (* EXLO LR))
    (setq pt (getxy (/ (+ ch ch2) 2.0) (- (* EXLO LR) 0.05)))
    (setq ang (d2r (- 90 (r2d (geta (/ (+ ch ch2) 2.0))))))
    (text-entmake pt ang (csFormat (* (- ch2 ch) 1000.0) "0"))
    (OsmodeReturn)
    (setq bContinue T)
    (setq ch ch2)
  )
)

;2024/09/20 ssget with <OR  OR> filter
;|
  (setq filter-list
    (list
      '(0 . "INSERT")      ;; AND: Select only block references (INSERT)
      '(-4 . "<OR")        ;; Start OR condition for block names
      '(2 . "blk1")        ;; Block name "blk1"
      '(2 . "blk2")        ;; Block name "blk2"
      '(2 . "blk3")        ;; Block name "blk3"
      '(-4 . "OR>")        ;; End OR condition
    ))
|;
;U:\GM01 桃園捷運綠線\技術文件\0505E 浮動式道床施工圖及工作圖(GC03)\A版\CAD\G07(UP)道版施工圖.dwg
(defun c:ssgetTest()
  (setq filterList '((0 . "INSERT") (-4 . "<OR")))
  (while (setq ents (entsel))
    (setq pt (cadr ents))
    (setq entData (entget (car ents)))
    (setq filterList (append filterList (list (assoc 2 entData))))
  )
  (setq filterList (append filterList (list '(-4 . "OR>"))))
  
  (setq pt1 (getpoint (AL:T "prm.point1")))
  (setq pt2 (getpoint (AL:T "prm.point22")))
  (setq ch1 (car (getpw pt1)))
  (setq ch2 (car (getpw pt2)))
  
  (setq offset (cadr (getpw pt)))

  ; Calculate interval and point count
  (setq Interval (/ (- ch2 ch1) (1+ (fix (- ch2 ch1)))))
  (setq ptCount (/ (- ch2 ch1) Interval))

  ; Generate points for the first polygon
  (setq pts '())
  (setq a 0);(setq ch1 (- resultCH 0.5))
  (while (<= a ptCount)
    (setq pt (getxy (+ ch1 (* Interval a)) offset))
    (setq pts (append pts (list (append pt '(0.0))))) ; Z-coordinate is 0.0
    (setq a (1+ a))
  )

  ; Create the first selection set
  (setq ss (ssget "F" pts filterList))

  (sssetfirst nil ss)
  (princ (strcat (itoa (sslength ss)) (AL:T "txt.blocksSelected")))
  (princ)
)

;(c:ssgetTest)

;|This will draw pline of pts
(progn
  (command "pline")
(setq n 0)
(while (nth n pts)
  (command (nth n pts))
  (setq n (1+ n)))
(command ""))
|;

;get chinage list of blocks and qsort
(defun blkchs()
  (setq chs '())
  (setq a '0)
  (while (< a (sslength ss)) ;ss is the result from c:ssgetTest in this example.
    (setq ent (ssname ss a))
    (setq ch (car (getpw (cdr (assoc '10 (entget ent))))))
    (setq chs (append chs (list ch)))
    (setq a (1+ a))
  )
  (setq chs (qsort chs)) ;sort it in case it is not sorted.
)

;(blkchs)

;2024/09/23 getCWRLength
;(getexcel)
(defun c:gcl()
  (c:pLen)
  (setActiveCell 0 0 len)
  (ActiveCellDown)
)

;2024/09/27 Count the User defined commands
(defun ListUserCommands ()
  (if (not myxl) (getExcel))
  (setq usercmds '())
  (setq i 0)
  (foreach symb (atoms-family 1)
    (if (wcmatch symb "C:*")
      (progn (setq usercmds (append usercmds (list  symb)))
        (setActiveCell a 0 symb)
        (setq i (1+ i))
      )
    )
  )
)

;(ListUserCommands)

;2024/10/04
(defun c:putCWR()
  (setq CWRlength '250) ;CWR 長度。
  (setq pw (getpw (getpoint (AL:T "prm.startPointOfCwr"))))
  (setq ch1 (car pw))
  (setq LR (if (> (cadr pw) 0) 1.0 -1.0))
  (setq deviation 1.0)
  (setq CWRTrialLength CWRlength)
  (setq continue T)
  (while continue
    (setq ent (DrawOffsetLine ch1 (+ ch1 CWRTrialLength) (* 0.7535 LR)))
    (setq plength (vla-get-length (vlax-ename->vla-object ent)))
    (setq deviation (- CWRLength plength)) ;長度偏差量。
    (setq CWRTrialLength (+ CWRTrialLength deviation))
    (if (> (abs deviation) 0.0001) (entdel ent) (setq continue nil))
  )
  (princ)
)

(defun c:putCWR2()
  (setq pw (getpw (getpoint (AL:T "prm.startPointOfCwr"))))
  (setq pw2 (getpw (getpoint (AL:T "prm.endPointOfCwr"))))
  (setq ch1 (car pw))
  (setq ch2 (car pw2))
  (setq LR (if (> (cadr pw) 0) 1.0 -1.0))
  (setq ent (DrawOffsetLine ch1 ch2 (* 0.7535 LR)))
  (princ (strcat (AL:T "msg.cwrLength") (rtos (setq plength (vla-get-length (vlax-ename->vla-object ent))) 2 3) (AL:T "txt.mLaid")))
  (princ)
)

;2024/10/04
;  Extract from StripMtext Version 5.0c for AutoCAD 2000 and above
  ;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;
  ;;; Define Stripping functions ;;;
  ;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;

  ;; Argument: either a list of strings or a string.
  ;; Given a list, ensure formats are uppercase.
  ;; Given a formats string, convert it to a list of uppercase strings.
  ;; Examples: (FormatsToList "fOU") > ("F" "O" "U")
  ;;           (FormatsToList "f^OU") > ("F" "^O" "U")
(defun FormatsToList (arg / lst)
    (cond
      ((= (type arg) 'LIST)
        (mapcar 'strcase arg)
      )
      ((= (type arg) 'STR)   
        (while (not (eq "" (substr arg 1)))
          (if (eq "^" (substr arg 1 1))
            (setq lst (cons (strcat "^" (substr arg 2 1)) lst)
                  arg (substr arg 3)
            )
            (setq lst (cons (substr arg 1 1) lst)
                  arg (substr arg 2)
            )
          )
        )
        (mapcar 'strcase (reverse lst))
      )
    )
  ) ; end FormatsToList  

  ;; Arguments:
  ;; str - an mtext string.
  ;; formats - a list of format code strings or a string.
  ;; Format code arguments are not case sensitive.

  ;; Examples:
  ;; Remove Font, Overline and Underline formatting.
  ;; (StripFormat <mtext string> (list "f" "O" "U"))
  ;; Or a quoted list:
  ;; (StripFormat <mtext string> '("f" "O" "U"))
  ;; Or a string:
  ;; (StripFormat <mtext string> "fOU")

  ;; Remove all formatting except Overline and Underline.
  ;; (StripFormat <mtext string> (list "*" "^O" "^U"))
  ;; (StripFormat Mt (list "*" "^O" "^U"))
  ;; Or a quoted list:
  ;; (StripFormat <mtext string> '("*" "^O" "^U"))
  ;; Or a string:
  ;; (StripFormat <mtext string> "*^O^U")

  ;; Available codes:
  ;; A (^A) - Alignment
  ;; B (^B) - taBs
  ;; C (^C) - Color
  ;; F (^F) - Font
  ;; H (^H) - Height
  ;; L (^L) - Linefeed (newline, line break, carriage return)
  ;; O (^O) - Overline
  ;; Q (^Q) - obliQuing
  ;; P (^P) - Paragraph (embedded justification, line spacing and indents)
  ;; S (^S) - Stacking
  ;; T (^T) - Tracking
  ;; U (^U) - Underline
  ;; W (^W) - Width
  ;; ~ (^~) - non-breaking space
  ;; * - all formats
(defun StripFormat (str formats / text slashflag lbrace rbrace
                      RE:Replace RE:Execute Alignment Tab Color
                      Font Height Linefeed Overline Paragraph Oblique
                      Stacking Tracking Underline Width Braces HardSpace)

    (setq formats (FormatsToList formats))

    ;; Access the RegExp object from the blackboard.
    ;; Thanks to Steve for this idea.
    (or
      (vl-bb-ref '*REX*)
      (vl-bb-set '*REX* (vlax-create-object "VBScript.RegExp"))
    )
    (defun RE:Replace (newstr pat string)
      (vlax-put (vl-bb-ref '*REX*) 'Pattern pat)
      (vlax-put (vl-bb-ref '*REX*) 'Global actrue)
      (vlax-put (vl-bb-ref '*REX*) 'IgnoreCase acfalse)
      (vlax-invoke (vl-bb-ref '*REX*) 'Replace string newstr)
    ) ;end
    (defun RE:Execute (pat string / result match idx lst)
      (vlax-put (vl-bb-ref '*REX*) 'Pattern pat)
      (vlax-put (vl-bb-ref '*REX*) 'Global actrue)
      (vlax-put (vl-bb-ref '*REX*) 'IgnoreCase acfalse)
      (setq result (vlax-invoke (vl-bb-ref '*REX*) 'Execute string))
      (vlax-for x result
        (setq match (vlax-get x 'Value)
              idx   (vlax-get x 'FirstIndex)
              ;; position within string - zero based - first position is zero
              lst   (cons (list match idx) lst)
        )
      )
      lst
    ) ;end

    ;; Replace linefeeds using this format "\n" with the AutoCAD
    ;; standard format "\P". The "\n" format occurs when text is
    ;; copied to ACAD from some other application.
    (setq str (RE:Replace "\\P" "\\n" str))

    ;;;;; Start remove formatting sub-functions ;;;;;
    ;; A format
    (defun Alignment (str) (RE:Replace "" "\\\\A[012];" str))
    ;; B format (tabs)
    (defun Tab (str / lst origstr tempstr)
      (setq lst (RE:Execute "\\\\P\\t|[0-9]+;\\t" str))
      (foreach x lst
        (setq origstr (car x)
              tempstr (RE:Replace "" "\\t" origstr)
              str     (vl-string-subst tempstr origstr str)
        )
      )
      (RE:Replace " " "\\t" str)
    )
    ;; C format
    (defun Color (str)
      ;; True color and color book integers are preceded
      ;; by a lower case "c". Standard colors use upper case "C".
      (RE:Replace "" "\\\\[Cc][0-9]?[.]?[0-9]+;" str)
    )
    ;; F format
    (defun Font (str) (RE:Replace "" "\\\\[Ff].*?;" str))
    ;; H format
    (defun Height (str)
      ;; revised 6/6/2010
      ;(RE:Replace "" "\\\\H[0-9]?[.]?[0-9]+x;" str)
      ;(RE:Replace "" "\\\\H[0-9]*?[.]?[0-9]*?(x|X)+;" str)
      (RE:Replace "" "\\\\H[0-9]+\\.?[0-9]*;" str)
    )

    ;(princ (RE:Replace "" "\\\\H[0-9]+\\.?[0-9]*;" "\\H0.22;96\\H0.4;°\\H0.22;34'14.010\""))
    ;(stripMtext Mt "F")

    ;; L format
    ;; Leading linefeeds are not converted to spaces.
    (defun Linefeed (str / teststr)
      ;; Remove formatting from test string other than linefeeds.
      ;; Seems there's no need to check for stacking
      ;; because a linefeed will always come before stack formatting.
      (setq teststr (Alignment str)
            teststr (Color teststr)
            teststr (Font teststr)
            teststr (Height teststr)
            teststr (Overline teststr)
            teststr (Paragraph teststr)
            teststr (Oblique teststr)
            teststr (Tracking teststr)
            teststr (Underline teststr)
            teststr (Width teststr)
            teststr (Braces teststr)
      )
      ;; Remove leading linefeeds.
      (while (eq "\\P" (substr teststr 1 2))
        (setq teststr (substr teststr 3)
              str (vl-string-subst "" "\\P" str)
        )
      )
      (RE:Replace " " " \\\\P|\\\\P |\\\\P" str)
    )
    ;; O format
    (defun Overline (str) (RE:Replace "" "\\\\[Oo]" str))
    ;; This option is effectively the same as the Remove Formatting >
    ;; Remove Paragraph Formatting option avaiable in the 2008 Mtext editor.
    (defun Paragraph (str) (RE:Replace "" "\\\\p.*?;" str))
    ;; Q format - numeric value may be negative.
    (defun Oblique (str)
      ;; Any real number including negative values.
      (RE:Replace "" "\\\\Q[-]?[0-9]*?[.]?[0-9]+;" str)
    )
    ;; S format
    (defun Stacking (str / lst tempstr pos origstr teststr testpos numcheck)
      (setq lst (RE:Execute "\\\\S(.*?)(\\;)" str))
      (foreach x lst
        (setq tempstr (car x)
              pos     (cadr x)
              origstr tempstr
        )
        ;; Remove formatting from test string other than stacking.
        (setq teststr (Alignment str)
              teststr (Color teststr)
              teststr (Font teststr)
              teststr (Height teststr)
              teststr (Linefeed teststr)
              teststr (Overline teststr)
              teststr (Paragraph teststr)
              teststr (Oblique teststr)
              teststr (Tracking teststr)
              teststr (Underline teststr)
              teststr (Width teststr)
              teststr (Braces teststr)
        )
        ;; Remove all "{" characters if present. Added JB 2/1/2010.
        (setq teststr (RE:Replace "" "[{]" teststr))
        ;; Get the stacked position within test string.
        (setq testpos (cadar (RE:Execute "\\\\S(.*?)(\\;)" teststr)))
        ;; Avoid an error with substr if testpos is zero.
        ;; A space should not be added given a stacked
        ;; fraction string which is simply like this 1/2" anyway.
        (if (/= 0 testpos)
          (setq numcheck (substr teststr testpos 1))
        )
        ;; Check whether the character before a stacked string/fraction 
        ;; is a number. Add a space if it is.
        (if
          (and
            numcheck
            (<= 48 (ascii numcheck) 57)
          )
          (setq tempstr (RE:Replace " " "\\\\S" tempstr))
          (setq tempstr (RE:Replace "" "\\\\S" tempstr))
        )
        (setq tempstr (RE:Replace "/" "[#]" tempstr)
              tempstr (RE:Replace "" "[;]" tempstr)
              tempstr (RE:Replace "" "\\\\A(.*?)[;]" tempstr)
              tempstr (RE:Replace "" "\\^" tempstr)
              str     (vl-string-subst tempstr origstr str pos)
        )
      )
      str
    )
    ;; T format
    (defun Tracking (str) (RE:Replace "" "\\\\T[0-9]?[.]?[0-9]+;" str))
    ;; U format
    (defun Underline (str) (RE:Replace "" "\\\\[Ll]" str))
    ;; W format
    (defun Width (str) (RE:Replace "" "\\\\W[0-9]?[.]?[0-9]+;" str))
    ;; ~ format
    ;; In 2008 a hard space includes font formatting.
    ;; In 2004 it does not, simply this \\~.
    (defun HardSpace (str) (RE:Replace " " "{\\\\[Ff](.*?)\\\\~}|\\\\~" str))
    ;; Remove curly braces. Called after other formatting is removed.
    (defun Braces (str / lst origstr tempstr len teststr)
      (setq lst (RE:Execute "{[^\\\\]+}" str))
      (foreach x lst
        (setq origstr (car x)
              tempstr (RE:Replace "" "[{}]" origstr)
              str     (vl-string-subst tempstr origstr str)
        )
      )
      ;; Added JB 12/20/2009
      ;; Last ditch attempt at remove braces from start and end of string.
      (setq len (strlen str))
      (if
        (and
          (= 123 (ascii (substr str 1 1)))
          (= 125 (ascii (substr str len 1)))
          (setq teststr (substr str 2))
          (setq teststr (substr teststr 1 (1- (strlen teststr))))
          (not (vl-string-search "{" teststr))
          (not (vl-string-search "}" teststr))
        )
        (setq str teststr)
      )
      str
    )

    ;;;;; End remove formatting sub-functions ;;;;;
    ;;;;; Start primary function ;;;;;
    ;; Temporarily replace literal backslashes with a unique string.
    ;; Literal backslashes are restored at end of function. By Steve Doman.
    (setq slashflag (strcat "<" (substr (rtos (getvar "CDATE") 2 8) 14) ">"))
    (setq text (RE:Replace slashflag "\\\\\\\\" str))
    ;; Temporarily replace literal left curly brace.
    (setq lbrace (strcat "<L" (substr (rtos (getvar "CDATE") 2 8) 14) ">"))
    (setq text (RE:Replace lbrace "\\\\{" text))
    ;; Temporarily replace literal right curly brace.
    (setq rbrace (strcat "<" (substr (rtos (getvar "CDATE") 2 8) 14) "R>"))
    (setq text (RE:Replace rbrace "\\\\}" text))

    (if (or (vl-position "A" formats)
            (and (vl-position "*" formats) (not (vl-position "^A" formats)))
        )
      (setq text (Alignment text))
    )
    (if (or (vl-position "B" formats)
            (and (vl-position "*" formats) (not (vl-position "^B" formats)))
        )
      (setq text (Tab text))
    )
    (if (or (vl-position "C" formats)
            (and (vl-position "*" formats) (not (vl-position "^C" formats)))
        )
      (setq text (Color text))
    )
    (if (or (vl-position "F" formats)
            (and (vl-position "*" formats) (not (vl-position "^F" formats)))
        )
      (setq text (Font text))
    )
    (if (or (vl-position "H" formats)
            (and (vl-position "*" formats) (not (vl-position "^H" formats)))
        )
      (setq text (Height text))
    )
    (if (or (vl-position "L" formats)
            (and (vl-position "*" formats) (not (vl-position "^L" formats)))
        )
      (setq text (Linefeed text))
    )
    (if (or (vl-position "O" formats)
            (and (vl-position "*" formats) (not (vl-position "^O" formats)))
        )
      (setq text (Overline text))
    )
    (if (or (vl-position "P" formats)
            (and (vl-position "*" formats) (not (vl-position "^P" formats)))
        )
      (setq text (Paragraph text))
    )
    (if (or (vl-position "Q" formats)
            (and (vl-position "*" formats) (not (vl-position "^Q" formats)))
        )
      (setq text (Oblique text))
    )
    (if (or (vl-position "S" formats)
            (and (vl-position "*" formats) (not (vl-position "^S" formats)))
        )
      (setq text (Stacking text))
    )
    (if (or (vl-position "T" formats)
            (and (vl-position "*" formats) (not (vl-position "^T" formats)))
        )
      (setq text (Tracking text))
    )
    (if (or (vl-position "U" formats)
            (and (vl-position "*" formats) (not (vl-position "^U" formats)))
        )
      (setq text (Underline text))
    )
    (if (or (vl-position "W" formats)
            (and (vl-position "*" formats) (not (vl-position "^W" formats)))
        )
      (setq text (Width text))
    )
    (if (or (vl-position "~" formats)
            (and (vl-position "*" formats) (not (vl-position "^~" formats)))
        )
      (setq text (HardSpace text))
    )
    (setq text (Braces (RE:Replace "\\\\" slashflag text))
          text (RE:Replace "\\{" lbrace text)
          text (RE:Replace "\\}" rbrace text)
    )
    text
  ); end StripFormat

; Delete format strings in Mtext
(defun RemoveFormatStrInMtext (Mt)
  (stripformat Mt "*")
)

;ChatGPT Extract table to Excel
;(ExportTextsToExcel ss)
;(GetExcel)

(defun c:ExportTextsToExcel ()

  ;; Step 1: Select all text objects in the drawing
  ;(setq ss (ssget))  ; Select all "TEXT" objects

  (setq ss (ssget '((0 . "MTEXT"))))
  (setq texts (vl-remove-if 'null  ; Get the list of texts from the selection set
                 (mapcar '(lambda (e) (vlax-ename->vla-object e)) (vl-remove-if 'listp (mapcar 'cadr (ssnamex ss))))))

  ;; Step 2: Extract all unique Y-coordinates and sort them
  (setq sortedY (vl-sort
                 (mapcar '(lambda (textObj)
                           (cadr (vlax-get textObj 'InsertionPoint)))  ; Extract Y-coordinate
                         texts)
                 '>))  ; Sort by Y (descending)

  (setq uniqueY (vl-remove-if 'null (LM:Unique sortedY)))  ; Remove duplicates from Y-coordinates

  ;; Step 3: Loop through each unique Y-coordinate and process texts
  (setq r 0)  ; Excel row counter

  (foreach yVal uniqueY
    ;; Step 4: Collect all texts with the same Y-coordinate (same row)
    (setq rowTexts
           (vl-remove-if
             'null
             (mapcar '(lambda (textObj)
                       (if (= (cadr (vlax-get textObj 'InsertionPoint)) yVal)
                         textObj
                       )
                     )
                     texts)
           )
    )

    ;; Step 5: Sort row texts by their X-coordinates
    (setq sortedX
           (vl-sort
             (mapcar '(lambda (textObj)
                       (list (car (vlax-get textObj 'InsertionPoint)) textObj))  ; Extract X-coordinate and associate with text object
                     rowTexts)
             (function (lambda (e1 e2)
                         (< (car e1) (car e2))))))  ; Sort by X (ascending)
    

    ;; Step 6: Insert each text string into Excel (row by row, column by column)
    (setq c 0)  ; Excel column counter

    (foreach item sortedX
      (setq textObj (cadr item))          ; Get the text object from sorted X list
      (setq str (vlax-get textObj 'TextString))  ; Get the text value
      (setq str (RemoveFormatStrInMtext str))
      ;; Step 7: Write the text string into the Excel cell (r, c)
      (SetActiveCell r c str)

      ;; Increment Excel column counter
      (setq c (1+ c))
    )

    ;; Increment Excel row counter
    (setq r (1+ r))
  )


  ;; Done
  (princ (AL:T "msg.textsExportedToExcelSuccessfully"))
  (princ)
)

(defun LM:Unique ( l / x r )
    (while l
        (setq x (car l)
              l (vl-remove x (cdr l))
              r (cons x r)
        )
    )
    (reverse r)
)

;2024/10/09 Import text from excel

(defun c:ImportTextsFromExcel ()
  (setq dx '(3.1 3.85 3.7 3.7 3.2 2.72 3.12 3.5 3.98 0.0))
  (setq pt (getpoint (AL:T "prm.position")))
  (setq inspt pt)
  (setq r 0)
  (setq c 0)
  (while (/= (getActivecell r c "Text") "")
    (setq offset (- (cadr inspt) 0.35))
    (while (/= (setq str (getActivecell r c "Text")) "")
      (entmakex (list  '(0 . "MTEXT")  '(100 . "AcDbEntity") '(67 . 0) '(410 . "Model")  '(100 . "AcDbMText") (cons 10 pt) '(40 . 0.22)
		   '(41 . 0.0) '(46 . 0.0) '(71 . 5) '(72 . 5) (cons 1  (strcat "\\FSino2.shx;\\C7;\\H0.22;\\W1;\\A1;" str)) '(7 . "120")
								 '(210 0.0 0.0 1.0) '(11 1.0 0.0 0.0) '(42 . 0.481575) '(43 . 0.22)
      								 '(50 . 0.0) '(73 . 1) '(44 . 1.0)))
      (setq pt (list (+ (car pt) (nth c dx)) (if (>= c 4) offset (cadr pt)) (caddr pt)))
      (setq c (1+ c))
    )
    (setq c 0)
    (setq r (1+ r))
    (setq inspt (list (car inspt) (- (cadr inspt) 0.7) (caddr inspt)))
    (setq pt inspt)
  )
)

  ;(setq dx '())
  ;(setq d0 0)
  ;(while (setq d0 (getdist (setq pt (list (+ d0  (car pt)) (cadr pt) (caddr pt))))) (setq dx (append dx (list d0))))

;2024/10/16
;Set extend data to CWR
(defun c:NameToCWR()
  (setq a 1)
  (while (setq ent (car (entsel)))
    (setXdata "CWR" (setq str (strcat "UPR" (csFormat a "00"))) ent)
    (princ ent) (princ (strcat (AL:T "msg.addedExtendedDataCwr") str (AL:T "txt.text5")))
    (setq a (1+ a))
  )
  (princ)
)

(defun c:listAllCWR()
  (if (not myxl) (getExcel))
  (setq ss (ssget "X" '((-3 ("CWR")))))
  (setq i 0)
  (repeat (sslength ss)
    (setq ent (ssname ss i))
    (setq NameStr (cdr (assoc 1000 (cdadr (assoc '-3 (entget ent '("CWR")))))))
    (setq pline (vlax-ename->vla-object ent))
    (setq plength (vla-get-length pline))
    (setActiveCell i 0 NameStr)
    (setActiveCell i 1 (csFormat plength "0.00000"))
    (setq i (1+ i))
  )
)

;(setq ss (ssget "X" '((-3 ("CWR"))))) ;<---用這個方法篩選出有Xdata的圖元。然後再進一步用assoc取Xdata的所有資料。
;(setq ss (ssget "X" '((-3 ("CWR")) (2 . "ch") ))) ;篩選出圖塊"ch"。
;(setq ss (ssget "X" '((-3 ("CWR" (1000 . "G01UL004")))))) ;篩選出有"G01UL004"，但不能超過一個。
;(setq ss (ssget "X" '((-4 . "<AND") (-3 ("CWR" (1000 . "G01UL004"))) (2 . "ch") (-4 . "AND>")))) ;Fail

;2024/10/23
;--------------------------------------------------------------
(defun c:SelectByPlineBlk()
  (setq ent (car (entsel (AL:T "prm.selectPline"))))
  (setq points (MeasurePointsAlongPolyline ent))  ;每m一點，不是Pline會出錯。
  (ZoomToPolyline points)                         ;縮放整條Pline, 才可以(ssget "f" points)
  (setq blkss (ssget "f" points '((0 . "INSERT"))))                 ;ssget "f" 籬選。
  (setq blkss (ssadd ent blkss)) ;add pline to blkss
  (sssetfirst nil blkss)
  (countBlocks blkss)
  (setq i 0)
  (while (< i (sslength blkss))
    (setXdata "3RD" "001" (ssname blkss i))
    (setq i (1+ i))
  )
  (princ)
)

;(progn (setq ss (ssget "X" '((-3 ("3RD"))))) (sssetfirst nil ss));<---用這個方法篩選出有Xdata的圖元。然後再進一步用assoc取Xdata的所有資料。

(defun filter-selectionset-by-extendeddata (ss 3rdStringName)
  ;; Create a new selection set for the filtered entities
  (setq ssFiltered (ssadd))
  
  ;; Iterate through each entity in the selection set
  (setq i 0)
  (repeat (sslength ss)
    (setq ent (ssname ss i))  ;; Get the entity name at index 0
    (setq entdata (entget ent '("3RD")))  ;; Get the entity's extended data
    
    ;; Check if the extended data contains (1000 . "002")
    (if (and entdata
             (member (cons 1000 3rdStringName) (cadr (assoc -3 entdata))))
      (setq ssFiltered (ssadd ent ssFiltered))  ;; Add entity to filtered selection set
    )
    
    ;; Remove the processed entity from the original selection set
    (setq i (1+ i))
  )
  
  ;; Return the new filtered selection set
  ssFiltered
)

;(setq ss1 (filter-selectionset-by-extendeddata ss "001")) (sssetfirst nil ss1)

;2024/11/15 Load or unload cuix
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

;2024/12/04 if subst (2 . "ST6") to (2 . "ST5")? Test succeessful. Great!!!
;(subst newitem olditem lst)
;(setq newitem (assoc 2 (entget (car (entsel)))))
(defun c:ReplaceST()
  (setq entData (entget (car (entsel))))
  (setq entData (subst newitem (assoc 2 entData) entData))
  (entmod entData)
)

;2025/01/17 putCar Gapping study.
; DL = Distance between Two boogie in a car.
; DB = Distance between boogie and adjecent coupler.
; Algorithm: insert A-Car at 1st boogie, find the next point on track centerlint at d=DL
; Cal A-Car End pt.
; find the next point on track centerlint at d=DB
(defun c:putCar()
  (setq DL 11.65 ;in meter
        DB 3.175 ;in meter
        direction -1)
  (setq pt1 (getpoint (AL:T "prm.1stBogieAt")))
  (OsmodeOff)
  (setq ch1 (car (getpw pt1)))
  (setq ch2 (getNextChAtD ch1 DL direction))
  (setq pt1 (getxy ch1 0))
  (setq pt2 (getxy ch2 0))
  (command "insert" "A-Car" pt1 "1" "" pt2)
  (setq ACar (entlast))
	 
  (setq ang1 (angle pt1 pt2))
  (setq pt1 (polar pt2 ang1 DB))
  (setq pt1 (append pt1 '(0)))
  (setq ch1 (getNextChAtDByPt pt1 DB direction))
  (setq ch2 (getNextChAtD ch1 DL direction))
  (setq pt1 (getxy ch1 0))
  (setq pt2 (getxy ch2 0))
  (command "insert" "B-Car" pt1 "1" "" pt2)
  (setq BCar (entlast))
  
  (setq ang1 (angle pt1 pt2))
  (setq pt1 (polar pt2 ang1 DB))
  (setq pt1 (append pt1 '(0)))
  (setq ch1 (getNextChAtDByPt pt1 DB direction))
  (setq ch2 (getNextChAtD ch1 DL direction))
  (setq pt1 (getxy ch1 0))
  (setq pt2 (getxy ch2 0))
  (command "insert" "C-Car" pt1 "1" "" pt2)
  (setq CCar (entlast))
  (OsmodeReturn)
)

(defun getNextChAtD(ch D direction) ;Find next chainage at next point on track centerlint at d=D
  (setq bFound nil)                 ;Direction +1 Chainage increase, -1 Chainage decrease.
  (setq d1 D)
  (while (/= bFound T)
    (setq pt1 (getxy ch 0))
    (setq ch2 (+ ch (* d1 direction)))
    (setq pt2 (getxy ch2 0))
    (setq resDistance (distance pt1 pt2))
    (setq deviation (- D resDistance))
    (if (< (abs deviation) 0.00001 ) 
    (setq bFound T))
    (setq d1 (+ d1 deviation))
  )
  ch2
)

(defun getNextChAtDByPt(pt D direction) ;Find next chainage at next point on track centerlint at d=D
  (setq bFound nil)                 ;Direction +1 Chainage increase, -1 Chainage decrease.
  (setq ch (car (getpw pt)))
  (setq d1 D)
  (while (/= bFound T)
    (setq ch2 (+ ch (* d1 direction)))
    (setq pt2 (getxy ch2 0))
    (setq resDistance (distance pt pt2))
    (setq deviation (- D resDistance))
    (if (< (abs deviation) 0.00001 ) 
    (setq bFound T))
    (setq d1 (+ d1 deviation))
  )
  ch2
)

;2025/01/23 Test grread to move or rotate a block.
(defun c:MoveBlock()
  (setq bContinue T)
  (setq ent (car (entsel)))
  (setq FB 0 LR 0 NS 0)
  (while bContinue
    (setq inkey (grread))
    (if (equal inkey '(2 102)) (setq FB -1)) 	;F
    (if (equal inkey '(2  98)) (setq FB  1))   	;B
    (if (equal inkey '(2 108)) (setq LR -1)) 	;L
    (if (equal inkey '(2 114)) (setq LR  1))  	;R
    (if (equal inkey '(2 110)) (setq NS  1)) 	;N
    (if (equal inkey '(2 115)) (setq NS -1)) 	;S
    (setq entdata (entget ent))
    (setq pt (cdr (assoc 10 entdata)))
    (setq ang (cdr (assoc 50 entdata)))
    (setq ang (+ ang (* NS 0.01578)))
    (setq pt (list (+ FB (car pt)) (+ LR (cadr pt)) (caddr pt)))
    (setq entdata (subst (cons 10 pt) (assoc 10 entdata) entdata))
    (setq entdata (subst (cons 50 ang) (assoc 50 entdata) entdata))
    (entmod entdata)
    ;(entupd)
    ;(if inkey (prin1 inkey))
    (if (= (cadr inkey) 120) (setq bContinue nil)) ;quit while "x" pressed
    (setq FB 0 LR 0 NS 0)
  ))

(defun c:MAR() (c:MoveAlongRailway))
(defun c:MoveAlongRailway()	;MAR
  (setq bContinue T)
  (setq ent (car (entsel)))
  (setq FB 0)
  (while bContinue
    (setq inkey (grread))
    (if (equal inkey '(2 102)) (setq FB  1)) 	;F
    (if (equal inkey '(2  98)) (setq FB -1))   	;B
    (setq entdata (entget ent))
    (setq pt (cdr (assoc 10 entdata)))
    (setq ang (cdr (assoc 50 entdata)))
    (setq ch (car (getpw pt)))
    (setq pt (append (getxy (+ ch FB) 0) '(0)))
    (setq DeltaAng (- (geta ch) (geta (+ ch FB))))    
    (setq ang (+ ang DeltaAng))
    (setq entdata (subst (cons 10 pt) (assoc 10 entdata) entdata))
    (setq entdata (subst (cons 50 ang) (assoc 50 entdata) entdata))
    (entmod entdata)
    (if (= (cadr inkey) 120) (setq bContinue nil)) ;quit while "x" pressed
    (setq FB 0)
  ))

(defun c:MBMM() (c:MoveTrainByMouseMove))
(defun c:MoveTrainByMouseMove()	;MBMM
  (setq DL 11.65 ;in meter
        DB 3.175 ;in meter
        direction -1)
  (setq bContinue T)
  (setq CarTab 0)
  ;(setq entA (car (entsel "\nSelect A-Car: ")))
  ;(setq entB (car (entsel "\nSelect B-Car: ")))
  ;(setq entC (car (entsel "\nSelect C-Car: ")))
  (setq entA (ssname (ssget "X" '((2 . "A-Car"))) 0))
  (setq entB (ssname (ssget "X" '((2 . "B-Car"))) 0))
  (setq entC (ssname (ssget "X" '((2 . "C-Car"))) 0))
  (setq FB 0)
  (setq STOPTrain T)
  (while bContinue
    (setq inkey (grread t))
    (if (equal inkey '(2 43)) (setq CarTab (+ CarTab DL DB))) ;NumPad +
    (if (equal inkey '(2 45)) (setq CarTab (- CarTab DL DB))) ;NumPad -
    (if (equal inkey '(2 115)) (setq STOPTrain (not STOPTrain))) ;S to toggle Train Stop or Departure
    (if (equal inkey '(2 97)) (command "acoptions")) ;"A" Select ALD 
    (if (equal inkey '(2 100)) (progn (cloneEnt entA) (cloneEnt entB) (cloneEnt entC))) ;"D" to duplicate a train 
    (if (and (= 5 (car inkey)) (not STOPTrain))(progn
    (princ (AL:T "msg.numpadToFocusOnCar"))			   
    (setq entdata (entget entA))
    (setq ch (car (getpw (cadr inkey))))
    (setq ch (+ ch CarTab))
    (setq pt (append (getxy ch 0) '(0)))
    (setq ch2 (getNextChAtD ch DL direction))
    (setq pt2 (append (getxy ch2 0) '(0)))
    (setq ang (+ (angle pt pt2) (/ pi 2.0)))
    (setq entdata (subst (cons 10 pt) (assoc 10 entdata) entdata))
    (setq entdata (subst (cons 50 ang) (assoc 50 entdata) entdata))
    (entmod entdata)
    (grtext -1 (csformat ch "0+000.000") 1)
    
      (setq entTN (entnext entA)) ;Train No ATT upd.
      (setq entdata (entget entTN))
      (setq entdata (subst (cons 11 pt) (assoc 11 entdata) entdata))
      (setq entdata (subst (cons 50 ang) (assoc 50 entdata) entdata))
      (entmod entdata)

    (setq entdata (entget entB))
    (setq ang1 (angle pt pt2))
    (setq pt1 (polar pt2 ang1 DB))
    (setq ch1 (getNextChAtDByPt pt1 DB direction))
    (setq ch2 (getNextChAtD ch1 DL direction))
    (setq pt (getxy ch1 0))
    (setq pt2 (getxy ch2 0))
    (setq ang (+ (angle pt pt2) (/ pi 2.0)))
    (setq entdata (subst (cons 10 pt) (assoc 10 entdata) entdata))
    (setq entdata (subst (cons 50 ang) (assoc 50 entdata) entdata))
    (entmod entdata)

    (setq entdata (entget entC))
    (setq ang1 (angle pt pt2))
    (setq pt1 (polar pt2 ang1 DB))
    (setq pt1 (append pt1 '(0)))
    (setq ch1 (getNextChAtDByPt pt1 DB direction))
    (setq ch2 (getNextChAtD ch1 DL direction))
    (setq pt (getxy ch1 0))
    (setq pt2 (getxy ch2 0))
    (setq ang (+ (angle pt pt2) (/ pi 2.0)))
    (setq entdata (subst (cons 10 pt) (assoc 10 entdata) entdata))
    (setq entdata (subst (cons 50 ang) (assoc 50 entdata) entdata))
    (entmod entdata)))

    (if (= (cadr inkey) 120) (setq bContinue nil)) ;quit while "x" pressed
    (setq FB 0)
  ))

(defun cloneEnt(ent)
  (OsmodeOff)
  (command "copy" ent "" "0,0" "0,0" "")
  (OsmodeReturn)
)

;(cloneEnt (car (entsel)))

(defun c:MRMM() (c:MoveCHBByMouseMove))
(defun c:MoveCHBByMouseMove()	;MRMM
  (setq DL 11.65 ;in meter
        DB 3.175 ;in meter
        direction -1)
  (setq bContinue T)
  (setq CarTab 0)
  (setq entA (ssname (get-dynamic-blocks "2") 0))
  (setq FB 0)
  (setq STOPTrain nil)
  (while bContinue
    (setq inkey (grread t))
    (if (equal inkey '(2 43)) (setq CarTab (+ CarTab DL DB))) ;NumPad +
    (if (equal inkey '(2 45)) (setq CarTab (- CarTab DL DB))) ;NumPad -
    (if (equal inkey '(2 115)) (setq STOPTrain (not STOPTrain))) ;S to toggle Train Stop or Departure
    (if (equal inkey '(2 97)) (command "acoptions")) ;"A" Select ALD 
    (if (equal inkey '(2 100)) (progn (cloneEnt entA))) ;"D" to duplicate a train 
    (if (and (= 5 (car inkey)) (not STOPTrain))(progn
    (princ (AL:T "msg.numpadToFocusOnCar"))			   
    (setq entdata (entget entA))
    (setq ch (car (getpw (cadr inkey))))
    (setq pt (append (getxy ch 0) '(0)))
    (setq flip2 (1- (* 2.0 (LM:getdynpropvalue (vlax-ename->vla-object entA) "翻轉狀態2"))))
    (if (= flip2 1) (setq offset 13.785) (setq offset 8.1))
    (setq pt1 (append (getxy (+ ch 0.1) (* flip2 offset)) '(0)))
    (setq ang (- (/ pi 2.0) (geta ch)))
    (setq ang1 (- 0 (geta ch)))
    (setq entdata (subst (cons 10 pt) (assoc 10 entdata) entdata))
    (setq entdata (subst (cons 50 ang) (assoc 50 entdata) entdata))
    (entmod entdata)
    
      (setq entTN (entnext entA)) ;Train No ATT upd.
      (setq entdata (entget entTN))
      (setq entdata (subst (cons 11 pt1) (assoc 11 entdata) entdata))
      (setq entdata (subst (cons 50 ang1) (assoc 50 entdata) entdata))
      (setq entdata (subst (cons 1 (strcat "IRJ " (csFormat ch "0+000.000"))) (assoc 1 entdata) entdata))
      (entmod entdata)))
    
      (grtext -1 (strcat (AL:T "txt.chainage") (csFormat ch "0+000.000")) 1)

    (if (= (cadr inkey) 120) (setq bContinue nil)) ;quit while "x" pressed
    (setq FB 0)
  ))
;(sslength (get-dynamic-blocks "2"))
(defun get-dynamic-blocks (blkname)
  (setq ss (ssget "X" '((0 . "INSERT"))))  ;; Get all block references
  (if ss
    (progn
      (setq i 0 sel-list (ssadd))
      (while (< i (sslength ss))
        (setq ent (vlax-ename->vla-object (ssname ss i)))  ;; Convert to ActiveX object
        (if (= (strcase (vla-get-effectivename ent)) (strcase blkname))  ;; Compare names case-insensitively
          (setq sel-list (ssadd (ssname ss i)))  ;; Store matching objects
        )
        (setq i (1+ i))
      )
      sel-list  ;; Return list of matching objects
    )
  )
)

;(vl-remove-if '(lambda (x) (member (car x) '(5 330 100))) (entget entA))
;(entget (setq entA (entnext entA)))
(defun c:MTRT() (c:MoveTrainRealTime))
(defun c:MoveTrainRealTime()	;MTRT
  (if (not TrainsTimeTable) (progn (setTimeTable) ;|(putTrainsTimeTable)|;))
  (SetStnChainage)
  (setq TimeDiff (CalTimeDiff))
  (command "text" '(184865.0 2504200.0 0.0) "260" "270" "1")
  (setq Strent (entlast))
  (setq ss1 (ssadd))
  (setq ss1 (ssadd Strent))
  (sssetfirst nil ss1)

  (setq DL 11.65 ;in meter
        DB 3.175 ;in meter
        direction -1)
  (setq bContinue T)
  (setq CarTab 0)
  ;(setq entA (car (entsel "\nSelect A-Car: ")))
  ;(setq entB (car (entsel "\nSelect B-Car: ")))
  ;(setq entC (car (entsel "\nSelect C-Car: ")))
  (setq ssA (ssget "X" '((2 . "A-Car"))))
  (setq ssB (ssget "X" '((2 . "B-Car"))))
  (setq ssC (ssget "X" '((2 . "C-Car"))))
  
  (setq Strentdata (entget Strent))
  
  (setq FB 1)
  (setq STOPTrain nil)
  (setq IniChs '())
  (setq i 0 Inich 53.5)
  (setq stime 0 etime 0 avgSpeed 0 TimeNow 21600)
  (while (< i (sslength ssA))
    (setq IniChs (append IniChs (list IniCh)))
    (setq Inich (+ 200.0 IniCh))
    (setq i (1+ i))
    )
    (setq i 1)
  (while bContinue
    (setq inkey (grread t))
    (if (equal inkey '(2 43)) (setq Va (+ Va 1.4443))) ;NumPad +
    (if (equal inkey '(2 45)) (setq Va (- Va 1.4443))) ;NumPad -
    (if (equal inkey '(2 115)) (progn (sssetfirst nil ss1) (setq STOPTrain (not STOPTrain)))) ;S to toggle Train Stop or Departure
    (if (equal inkey '(2 9)) (setq ZoomTrain (not ZoomTrain))) ;Tab to toggle Zoom
    (if (equal inkey '(2 97)) (command "acoptions")) ;"A" Select ALD 
    (if (equal inkey '(2 100)) (progn (cloneEnt entA)
					        (cloneEnt entB) (cloneEnt entC))) ;"D" to duplicate a train 
    (if (equal inkey '(2 104))(progn ;"H" to show help.
    (princ (AL:T "msg.numpadToFocusOnCar"))))			   
    (if (and (= 5 (car inkey)) (not STOPTrain)) (progn
    (setq Strentdata (subst (cons 1 (toHHMMSS TimeNow)) (assoc 1 Strentdata) Strentdata))
    (entmod Strentdata)
    (entupd Strent)

    (setq TrainNo 1)
    (while (< TrainNo 37)

      (if (setq IniCh (S_Now TrainNo))(progn
      (setq entA (ssname ssA (1- TrainNo)))
      (setq entB (ssname ssB (1- TrainNo)))
      (setq entC (ssname ssC (1- TrainNo)))
      
      (setq entdata (entget entA))
      ;(setq IniCh (+ (nth TrainNo IniChs) (* Va FB)))
      (setq IniChs (replaceAt IniCh TrainNo IniChs))
      (setq pt (append (getxy IniCh 0) '(0)))
      (if (and ZoomTrain (= TrainNo (setq curTrain i))) (progn (command "zoom" "c" pt "400") (setq ZoomTrain nil)
					  (setq i (1+ (rem i 18)))))
      (setq ch2 (getNextChAtD IniCh DL direction))
      (setq pt2 (append (getxy ch2 0) '(0)))
      (setq ang (+ (angle pt pt2) (/ pi 2.0)))
      (setq entdata (subst (cons 10 pt) (assoc 10 entdata) entdata))
      (setq entdata (subst (cons 50 ang) (assoc 50 entdata) entdata))
      (entmod entdata)
      ;(grtext -1 (strcat "Train No.: " (csformat curTrain "000")) 1)
      ;(grtext -1 (strcat "Speed: " (csformat avgSpeed "0.0") " km/h") 1)
      
      (setq entTN (entnext entA)) ;Train No ATT upd.
      (setq entdata (entget entTN))
      (setq entdata (subst (cons 11 pt) (assoc 11 entdata) entdata))
      (setq entdata (subst (cons 50 ang) (assoc 50 entdata) entdata))
      (entmod entdata)

      (if (= (fix (rem TimeNow 3))  0)
	(progn
	  (grtext -1 (strcat (AL:T "txt.trainNo") (csformat TrainNo "000") " @" (csformat IniCh "0+000.000")) 1)
	  ))

      (setq entdata (entget entB))
      (setq ang1 (angle pt pt2))
      (setq pt1 (polar pt2 ang1 DB))
      (setq ch1 (getNextChAtDByPt pt1 DB direction))
      (setq ch2 (getNextChAtD ch1 DL direction))
      (setq pt (getxy ch1 0))
      (setq pt2 (getxy ch2 0))
      (setq ang (+ (angle pt pt2) (/ pi 2.0)))
      (setq entdata (subst (cons 10 pt) (assoc 10 entdata) entdata))
      (setq entdata (subst (cons 50 ang) (assoc 50 entdata) entdata))
      (entmod entdata)

      (setq entdata (entget entC))
      (setq ang1 (angle pt pt2))
      (setq pt1 (polar pt2 ang1 DB))
      (setq pt1 (append pt1 '(0)))
      (setq ch1 (getNextChAtDByPt pt1 DB direction))
      (setq ch2 (getNextChAtD ch1 DL direction))
      (setq pt (getxy ch1 0))
      (setq pt2 (getxy ch2 0))
      (setq ang (+ (angle pt pt2) (/ pi 2.0)))
      (setq entdata (subst (cons 10 pt) (assoc 10 entdata) entdata))
      (setq entdata (subst (cons 50 ang) (assoc 50 entdata) entdata))
      (entmod entdata)))
      (setq TrainNo (1+ TrainNo)))
    
      )
      )
      

    (if (= (cadr inkey) 120) (setq bContinue nil)) ;quit while "x" pressed
  )
  (command "erase" ss1 ""))

;2025/02/03 grread test with mouse move and a text selected.
;Test result in 2018 and 2024: the entities will be updated while the text is selected,
;the property windows enabled and text entity updated in the while loop.
(defun c:UpdContinuousTest()
  (command "text" '(184865.0 2504200.0 0.0) "260" "270" "1")
  (setq ent (entlast))
  (setq ss (ssadd))
  (setq ss (ssadd ent))
  (command "circle" '(162964.0 2497816.0 0.0) '300)
  (setq ent1 (entlast))
  (sssetfirst nil ss)
  (setq bContinue T)
  (setq entdata (entget ent))
  (setq entdata1 (entget ent1))
  (setq a 1)
  (while bContinue
    (setq inkey (grread T))
    (setq stra (itoa a))
    (setq entdata (subst (cons 1 stra) (assoc 1 entdata) entdata))
    (setq entdata1 (subst (cons 40 a) (assoc 40 entdata1) entdata1))
    (entmod entdata)
    (entupd ent)
    (entmod entdata1)
    (entupd ent1)
    (setq a (1+ a))
    (if (> a 300) (setq a 1))
    (if (= (cadr inkey) 120) (setq bContinue nil)) ;quit while "x" pressed
  )
  )

;2025/02/03 Seems the real time screen update test work successed, the train running/location simulation is possible.
;The acLibCS needs to extend the function getpw, change active alignment... to support simulation code developement.
;First solution: Generate the time table of each train at each station/or start point, including door open time 20s.

;convert minutes to HH:MM string.
(defun toHHMM(tm) ;t: 0~1439 minutes a day
  (setq hh (/ tm 60))
  (setq mm (- tm (* hh 60)))
  (if (> hh 23) (setq hh (- hh 24)))
  (strcat (csFormat hh "00") ":" (csFormat mm "00")))

;(setq tm TimeNow)
(defun toHHMMSS(tm) ;t: 0~86400 seconds a day
  (setq hh (fix (/ tm 3600)))
  (setq mm (fix (/ (- tm (* hh 3600)) 60)))
  (setq ss (- (- tm (* hh 3600)) (* mm 60)))
  (if (> hh 23) (setq hh (- hh 24)))
  (strcat (csFormat hh "00") ":" (csFormat mm "00")  ":" (csFormat ss "00.000")))

(defun TimeTable(RouteNo StnNo StnQ)
  (setq tm tm1)
  (setq headway 5)
  (setq t1 nil)
  (repeat (1- StnNo)
    (setq t1 (cons "--:--" t1)))
  (setq TrainsTimeTable '())
  (while (< tm 1510)
    (setq t1 (append t1 (list (toHHMM tm))))
    (setq headway (get-headway tm))
    (setq tm (+ tm headway))
    (if (= (length t1) StnQ)
      (progn
	(setq TrainsTimeTable (append TrainsTimeTable (list (cons RouteNo (list t1)))))
	(setq t1 '())
	(if (= RouteNo 0) (setq RouteNo 1)
	(if (= RouteNo 1) (setq RouteNo 0)))
	(if (= RouteNo 2) (setq RouteNo 3)
	(if (= RouteNo 3) (setq RouteNo 2)))
	(if (= RouteNo 4) (setq RouteNo 5)
	(if (= RouteNo 5) (setq RouteNo 4)))
	(if (= RouteNo 6) (setq RouteNo 7)
	(if (= RouteNo 7) (setq RouteNo 6)))
	)
    ))
  (setq TrainsTimeTable (append TrainsTimeTable (list (cons RouteNo (list t1))))))

(defun get-headway (tm)
  (cond
    ((and (>= tm 420) (<= tm 540)) (random-range 15 18))  ; 7:00 - 9:00
    ((and (>= tm 1020) (<= tm 1170)) (random-range 2 3)) ; 17:00 - 19:30
    ((and (>= tm 1380) (<= tm 1510)) (random-range 2 3)) ; 23:00 - 24:00+
    (t (random-range 2 3)))) ; Off-peak hours

(defun random-range (minv maxv)
  (+ minv (fix (* (- maxv minv) (lm:rand)))))

(defun lm:rand (/ a c m)
    (setq m   4294967296.0
	  a   1664525.0
	  c   1013904223.0
	  $xn (rem (+ c
		      (* a
			 (cond ($xn)
			       ((getvar 'date))
			 )
		      )
		   )
		   m
	      )
    )
    (/ $xn m)
  )

;(lm:rand)
(defun SetTimeTable()
  (setq tm1 360)
  (setq TrainsTimeTable1 (list
  (cons 1 (TimeTable 0 1 13))
  (cons 2 (TimeTable 0 3 13))
  (cons 3 (TimeTable 0 5 13))
  (cons 4 (TimeTable 0 7 13))
  (cons 5 (TimeTable 0 9 13))
  (cons 6 (TimeTable 1 11 13))
  (cons 7 (TimeTable 1 2 13))
  (cons 8 (TimeTable 1 4 13))
  (cons 9 (TimeTable 1 6 13))
  (cons 10 (TimeTable 2 2 13))
  (cons 11 (TimeTable 2 4 13))
  (cons 12 (TimeTable 2 6 13))
  (cons 13 (TimeTable 2 8 13))
  (cons 14 (TimeTable 2 10 13))
  (cons 15 (TimeTable 3 12 13))
  (cons 16 (TimeTable 3 2 13))
  (cons 17 (TimeTable 3 4 13))
  (cons 18 (TimeTable 3 6 13))
))
  (setq tm1 365)
(setq TrainsTimeTable2 (list
  (cons 19 (TimeTable 4 1 15))
  (cons 20 (TimeTable 4 3 15))
  (cons 21 (TimeTable 4 5 15))
  (cons 22 (TimeTable 4 7 15))
  (cons 23 (TimeTable 4 9 15))
  (cons 24 (TimeTable 5 11 15))
  (cons 25 (TimeTable 5 13 15))
  (cons 26 (TimeTable 5 14 15))
  (cons 27 (TimeTable 5 15 15))
  (cons 28 (TimeTable 6 2 15))
  (cons 29 (TimeTable 6 4 15))
  (cons 30 (TimeTable 6 6 15))
  (cons 31 (TimeTable 6 8 15))
  (cons 32 (TimeTable 6 10 15))
  (cons 33 (TimeTable 7 12 15))
  (cons 34 (TimeTable 7 12 15))
  (cons 35 (TimeTable 7 13 15))
  (cons 36 (TimeTable 7 14 15))
))
(setq TrainsTimeTable (append TrainsTimeTable1 TrainsTimeTable2)))
;(TimeTable 0 3)
;(get-headway 100)
;|
(foreach TrainNo TrainsTimeTable (prin1 TrainNo))
|;

(defun putTrainsTimeTable() ;copy TrainsTimeTable to Excel
  (if (not myxl) (GetExcel))
  (setq i 1 j 1 k 0 x 0)
  (while (<= i (length TrainsTimeTable))
    (setq t1 (assoc i TrainsTimeTable))
    (setActiveCell (+ x 2) 0 (car t1))
    (setq j 1)
    (while (< j (length t1))
      (setq t2 (nth j t1))
      (setq k 0)
      (setActiveCell (+ j 2 x) 1 (car t2))
      (while (< k (length (cadr t2)))
	(setActiveCell (+ j 2 x) (+ 2 k) (nth k (cadr t2)))
	(setq k (1+ k))  
      )
      (setq j (1+ j))
    )
    (setq x (+ x (length t1)))
    (setq i (1+ i))
  ))

;(putTrainsTimeTable)
;(c:MTRT) (toHHMMSS StnTs1) (toHHMMSS StnTs2) 
;(setq ts 26.0)
;(repeat 11 (print (S 480 4581.629 3682.281  1000 1480)))
(defun testSfun()
  (getExcel)
  (setq i 1.0)
  (while (< i 480)
    (setActivecell i 0 (S i  3682.281 4581.629  1000 1480))
    (setq i (1+ i))
  )
)
;(testSfun)

;(S_Now 16)
(defun S (ts StnCh1 StnCh2 StnTs1 StnTs2)
  (setq a 1)          ; Acceleration and deceleration in m/s^2
  (setq stop-time 20) ; Stop time at each station in seconds
  (setq station1 StnCh1)   ; Position of StnCh1
  (setq station2 StnCh2) ; Position of StnCh2 (in seconds)
  (setq D (abs (- StnCh2 StnCh1)))
  (setq Ttravel (- (- StnTs2 StnTs1) 25))
  (setq FB (if (> station1 station2) -1.0 1.0)) ;Forward/Backward
  
  ; Time to accelerate to max speed
  (setq t-acc (* 0.5 (- Ttravel (sqrt (- (* Ttravel Ttravel) (* 4.0 D))))))
  (setq v-max (* a t-acc))  ; Max speed in m/s (80 km/h)
  
  ; Distance covered during acceleration
  (setq d-acc (* 0.5 a (expt t-acc 2)))

  ; Time to decelerate is same as accelerate
  (setq t-dec t-acc)
  
  ; Distance covered during deceleration
  (setq d-dec d-acc)

  ; Total distance during acceleration + deceleration
  (setq d-acc-dec (+ d-acc d-dec))

  ; Time taken to travel at constant speed (between acceleration and deceleration)
  (setq t-constant (/ (- D d-acc-dec) v-max))
  
  ; Total time for the trip from StnCh1 to StnCh2 including acceleration, constant speed, and deceleration
  (setq total-time (+ (* 2 t-acc) t-constant stop-time))

  ; Train's position function based on time
  (cond
    ; Train at StnCh1
    ((<= ts stop-time) 
      station1)

    ; Train accelerating from StnCh1
    ((and (> ts stop-time) (<= ts (+ stop-time t-acc))) 
      (+ station1 (* 0.5 a (expt (- ts stop-time) 2) FB)))
      
    ; Train at constant speed
    ((and (> ts (+ stop-time t-acc)) (<= ts (+ stop-time t-acc t-constant)))
      (+ station1 (* (+ d-acc (* v-max (- ts (+ stop-time t-acc)))) FB)))
      
    ; Train decelerating towards StnCh2
    ((and (> ts (+ stop-time t-acc t-constant)) (<= ts (+ stop-time t-acc t-constant t-dec)))
      (+ station1 (* (+ d-acc (* v-max t-constant) (- d-dec (* 0.5 a (expt (- total-time ts) 2)))) FB)))
      
    ; Train stopped at StnCh2
    ((> ts (+ stop-time t-acc t-constant t-dec))
      station2)
  )
)

(defun setStnChainage() (setq StaChainage '(
(("Y1" 167.59849)
("Y2" 1568.51351)
("Y3" 2586.35475)
("Y4" 3682.28144)
("Y5" 4581.62984)
("Y16" 5841.45637)
("Y17" 6654.38076)
("Y18" 7387.73376)
("Y19" 8218.56531)
("Y20" 9424.54919)
("Y21" 10778.8128)
("Y22" 11831.33127)
("Y23" 12866.63071))
(("Y1" 167.59849)
("Y2" 1568.51351)
("Y3" 2586.35475)
("Y4" 3682.28144)
("Y5" 4581.62984)
("Y6" 5568.16933)
("Y7" 6423.1264)
("Y8" 7560.19858)
("Y9" 8968.13614)
("Y10" 9574.41395)
("Y11" 10682.3195)
("Y12" 11676.69701)
("Y13" 12478.63616)
("Y14" 13321.14925)
("Y15" 14228.03499))
)))

(defun CalTimeDiff()
  (setq DateTime (getvar "date"))
  (setq Time (* (- DateTime (fix DateTime)) 86400.0))
  (- (/ (getvar "MILLISECS") 1000.0) Time)
)


;(S_Now 22) (S_Now 36)
(defun S_Now(TrainNo)
  (setq resCh nil)
  ;(setq DateTime (getvar "date"))
  ;(setq Time (* (- DateTime (fix DateTime)) 86400.0))
  (setq TimeNow (rem (- (/ (getvar "MILLISECS") 1000.0) TimeDiff) 86400.0))
  ;(/ (rem (getvar "MILLISECS") 1000) 1000.0)
  ;(toHHMMSS (- (/ (getvar "MILLISECS") 1000.0) 310285))
  (setq TheTimeTable (cdr (assoc TrainNo TrainsTimeTable)))
  (setq RouteNo -1)
  (setq p (length (nth 0 StaChainage)))
  (setq q (length (nth 1 StaChainage)))
  (setq stnQ (list p p p p q q q q))
  (setq WayID 0 bFound nil)
    (while (and (not bFound) (< WayID (1- (length TheTimeTable))))
      (setq OneWay (nth WayId TheTimeTable))
      (setq RouteNo (car OneWay))
      (setq OneWay (cadr OneWay))
      (setq StnNo 0)
      (while (and (not bFound) (< StnNo (- (length OneWay) 1)))
	(setq T1 (nth StnNo OneWay))
	(setq T2 (nth (1+ StnNo) OneWay))	
	(if (and (/= T1 "--:--") (/= T2 "--:--"))
	  (progn
	    (if (< (* (- TimeNow (TS2s T1)) (- TimeNow (TS2s T2))) 0)
	      (progn
		(setq bFound T)
		(setq StaChainage1 (nth (/ RouteNo 4) StaChainage))
		(if (= (/ RouteNo 4) 0)
      (if (= (rem RouteNo 2) 0)
        (progn
          (setq stnNo1 StnNo)
          (setq stnNo2 (1+ StnNo))
          (chald "YEAUH.ALD"))
        (progn
          (setq stnNo1 (- (1- (nth RouteNo stnQ)) StnNo))
          (setq stnNo2 (- (1- (nth RouteNo stnQ)) (1+ StnNo)))
          (chald "YEADH.ALD"))))
		(if (= (/ RouteNo 4) 1)
      (if (= (rem RouteNo 2) 0)
        (progn
          (setq stnNo1 StnNo)
          (setq stnNo2 (1+ StnNo))
          (chald "Y005H.ALD"))
        (progn
          (setq stnNo1 (- (1- (nth RouteNo stnQ)) StnNo))
          (setq stnNo2 (- (1- (nth RouteNo stnQ)) (1+ StnNo)))
          (chald "Y006H.ALD"))))
	        (setq resCh (S (- TimeNow (TS2s T1)) (cadr (nth stnNo1 StaChainage1)) (cadr (nth stnNo2 StaChainage1))
			 (TS2s T1) (TS2s T2)))))
	  )
	)
	(setq StnNo (1+ StnNo))
	)
      (setq WayID (1+ WayID))
    )
  resCh
)
  
(defun TS2s(TimeStr)
  (setq h (atoi (substr TimeStr 1 2)))  ;; Extract hours and convert to integer
  (setq m (atoi (substr TimeStr 4 2)))  ;; Extract minutes and convert to integer
  (setq res (+ (* h 3600) (* m 60)))    ;; Convert hours to seconds, minutes to seconds, and sum
  (if (< res 5400) (+ res 86400) res)   ;; while 00:00 to 01:30 add 86400s
)

;(TS2s "01:20")

;2025/04/16 Extract Mtext to several lines
(defun c:EML ( / ent obj content lines)
  (GetExcel)
  
  (defun split-string (str delim / pos result)
    (while (setq pos (vl-string-search delim str))
      (setq result (cons (substr str 1 pos) result))
      (setq str (substr str (+ pos (strlen delim) 1)))
    )
    (reverse (cons str result)))

  (vl-load-com) ; Ensure Visual LISP is loaded

  ;; Prompt user to select MText object
  (setq ent (car (entsel (AL:T "prm.selectMtextObject"))))

  ;; Check if entity is valid
  (if (and ent
           (= (cdr (assoc 0 (entget ent))) "MTEXT"))
    (progn
      ;; Get the MText content
      (setq obj (vlax-ename->vla-object ent))
      (setq content (vla-get-TextString obj))

      ;; Optional: remove formatting codes (like \P, \L, etc.)
      (setq content (RemoveFormatStrInMtext content))
      (setq content (vl-string-translate "\\P" "\n" content))
      (setq content (vl-string-subst "" "+" content))
      (setq content (vl-string-translate "\\L\\l" "" content)) ; remove underline codes
      (setq content (vl-string-translate "\\~{}[]" "" content)) ; optional cleanup
      (setq content (vl-string-translate "A1; C7;" "" content)) 
      ;; Split the content into lines
      (setq lines (split-string content "\nP"))

      ;; Display lines in command prompt
      
;;;        (SetActiveCell 0 1 (cadr (split-string (nth 0 lines) " ")))
;;;        (SetActiveCell 0 2 (cadr (split-string (nth 1 lines) " ")))
;;;        (SetActiveCell 0 3 (cadr (split-string (nth 3 lines) " ")))
      (SetActiveCell 0 0 (nth 0 lines))
        (ActiveCellDown)
      
    )
    (prompt (AL:T "msg.invalidSelectionPleaseSelectAn"))
  )

  (princ)
)

;mark the direction of an Entity. Block "direction" initially aim to right hand side.
(defun c:StPtMark()
  (setq ent (car (entsel)))
  (setq stpt (vlax-curve-getStartPoint (vlax-ename->vla-object ent)))
  (setq endpt (vlax-curve-getEndPoint (vlax-ename->vla-object ent)))
  ;(setq pt (cdr (assoc 10 (entget ent))))
  (osmodeoff)
(command "insert" "direction" stpt 1 ""  endpt)
  (osmodereturn))

;2025/04/18 Exchange data "ACAD_TABLE" values with excel cells.
(defun c:ExgWithExcel ()
  ;; Get active document
  (setq Ans (getstring (AL:T "prm.importFromExcelYY")))
  (setq Import (if (or (= "Y" Ans)(= "y" Ans)(= "" Ans)) T nil))
  ;; Select all table entities
  (setq en (car (entsel)))

  (if en
    (progn
      ;; Start Excel
      (GetExcel)

      ;; Iterate through all tables in selection
      (setq i 0)
        (setq ent (vlax-ename->vla-object en))

        ;; Get number of rows and columns
        (setq rows (vla-get-rows ent))
        (setq cols (vla-get-columns ent))

        ;; Loop through each cell in the table
        (setq row 0)
        (while (< row rows)
          (setq col 0)
          (while (< col cols)
	    (if (not Import)
            (progn (setq data (vla-GetText ent row col))
            (SetActiveCell (+ row 0) (+ col 0) data))
	      
	    (progn (setq data (getActiveCell (+ row 0) (+ col 0) "Text"))
	    (vla-SetText ent row col data))
	      )
            (setq col (1+ col))
          )
          (setq row (1+ row))
        )

      (princ (AL:T "msg.tableDataExportedToExcel"))
    )
    (prompt (AL:T "msg.noAcadTableEntitiesFound"))
  )
  (princ)
)

;2025/04/19 Get Station Center EN value.
(defun c:GetSCEN()
  (getExcel)
  (setq pt (getpoint (AL:T "prm.point3")))
  (chALD "B00DH.ALD")
  (setq pw1 (getpw pt))
  (chALD "B00UH.ALD")
  (setq pw2 (getpw pt))
  (setq scen (getxy (car pw2) (/ (abs (- (cadr pw1) (cadr pw2))) 2.0)))
  (SetActiveCell 0 1 (car scen))
  (SetActiveCell 0 2 (cadr scen))
  (ActiveCellDown)
)

;2025/07/18 Change Text Position of a AttributeReference
(defun c:chpt()
	(setq a (car (entsel))) ;select a block with attdef
	(while (setq ent (entget (setq a (entnext a))))
	(princ (strcat (cdr (assoc 2 ent)) ": "(cdr (assoc 1 ent)) "\n"))
	(entmod (subst (cons 10 (getpoint)) (assoc 10 ent) ent))))

;2025/07/30 AAE, AAW
(defun c:AAE ( )
  (command "_.PLINE" pause 
           "W" 0 1 
           pause 
           "A" 
           "W" 0.5 0.8 
           pause 
           "")
  (princ)
)

(defun c:AAE ( / p1 p3 p2 vec dir len ent)
  (prompt (AL:T "msg.specifyTheStartPointP1"))
  (setq p1 (getpoint))
  (prompt (AL:T "msg.specifyTheEndPointP3"))
  (setq p3 (getpoint))
  (if (and p1 p3)
    (progn
      ;; 計算向量 p1->p3
      (setq vec (mapcar '- p3 p1))
      (setq len (distance p1 p3))
      (if (> len 1.6)
        (progn
          ;; 單位方向向量
          (setq dir (mapcar '(lambda (x) (/ x len)) vec))
          ;; p2 = p1 + dir * 1.6
          (setq p2 (mapcar '+ p1 (mapcar '(lambda (x) (* x 1.6)) dir)))
          
          ;; 畫 polyline
          (command "_.PLINE" p1
                   "W" 0 1    ; 第一段寬度 0 -> 1
                   p2
                   "W" 0.5 0.5 ; 第二段固定寬度 0.5
                   p3
                   "")
          
        )
       )
    )
  )
  (princ)
)


(defun c:AAW ( )
  (command "_.PLINE" pause 
           "W" 0 1 
           pause 
           "A" 
           "W" 0.5 0.8 
           pause 
           "")
  (princ)
)

;2025/08/24 Remove All Polylines or LWpolylines where its length = 0.0.
(defun c:CleanPL ( / ss i ent obj)
  (setq i 0)
  ;; Select all polylines (2D polyline and lwpolyline)
  (setq ss (ssget "X" '((0 . "POLYLINE,LWPOLYLINE"))))
  (if ss
    (progn
      (while (< i (sslength ss))
        (setq ent (ssname ss i))
        (setq obj (vlax-ename->vla-object ent))
        (if (equal (vlax-curve-getDistAtParam obj (vlax-curve-getEndParam obj)) 0.0 1e-8)
          (entdel ent) ;; delete if length = 0
        )
        (setq i (1+ i))
      )
      (princ (strcat (AL:T "msg.doneChecked") (itoa (sslength ss)) (AL:T "txt.polylines")))
    )
    (princ (AL:T "msg.noPolylinesFound"))
  )
  (princ)
)

(defun ArcFromBulge (p1 p2 bul / dx dy chord chordlen sagitta radius mid ang chordang center ang1 ang2)
  ;; Ask user for input
  (if (and (and p1 p2) bul)
    (progn
      ;; chord vector
      (setq dx   (- (car p2) (car p1)))
      (setq dy   (- (cadr p2) (cadr p1)))
      (setq chordlen (distance p1 p2))
      (setq chordang (atan dy dx))

      ;; included angle
      (setq ang (* 4 (atan bul)))

      ;; radius
      (setq radius (/ chordlen (* 2.0 (sin (/ ang 2.0)))))

      ;; sagitta (height of arc from chord midpoint)
      (setq sagitta (* bul (/ chordlen 2.0)))

      ;; chord midpoint
      (setq mid (list (/ (+ (car p1) (car p2)) 2.0)
                      (/ (+ (cadr p1) (cadr p2)) 2.0)))

      ;; center offset distance
      (setq offset (sqrt (max 0.0 (- (* radius radius) (/ (* chordlen chordlen) 4.0)))))

      ;; center point (perpendicular from midpoint)
      (setq dir (if (>= bul 0) (+ chordang (/ pi 2.0)) (- chordang (/ pi 2.0))))
      (setq center (list (+ (car mid) (* offset (cos dir)))
                         (+ (cadr mid) (* offset (sin dir)))))

      ;; start/end angles relative to center
      (setq ang1 (angle center p1))
      (setq ang2 (angle center p2))

      ;; if bulge < 0, swap order
      (if (< bul 0)
        (command "_.ARC" "_C" center  p1 p2)
        (command "_.ARC" "_C" center  p2 p1)
      ))
    )
  (princ)
  )

(defun PL-bulges (ent)
  ;; Get polyline vertices and bulges
  (setq d (if (= (cdr (assoc 0 (entget ent))) "POLYLINE") 3 2))
  (setq obj (vlax-ename->vla-object ent))
  (setq pt  (vlax-get obj 'Coordinates))
  (setq n (/ (length pt) d)) ;; 頂點數
  (setq bulges '())
  (setq i 0)
  (while (< i n)
    ;; get bulge
    (setq bul (vla-GetBulge obj i))
    ;; add to list: ( bulge ...)
    (setq bulges (append bulges (list bul)))
    (setq i (1+ i))
  )
  bulges
)

;(PL-bulges (setq ent (car (entsel)))) !ptbul
(defun mkLWPL(ptBul) ;in color 4: (62 . 4)
  (setq entdata '((0 . "LWPOLYLINE") (100 . "AcDbEntity") (67 . 0) (410 . "Model")
		  (62 . 4) (100 . "AcDbPolyline") (90 . 44) (70 . 0) (43 . 0.0) (38 . 0.0) (39 . 0.0)))
  (entmake (append (append entdata ptBul) '((210 0.0 0.0 1.0)))))


;--------------------------------------------------------------------------------------------------------------------

;|###################################################################################################################
  Data structure and use AutoLISP
  Some common data structures include arrays, linked lists, stacks, queues, trees, and graphs. 
|;

; 1. Stacks
;; Define an empty stack
(setq my-stack '())

;; Function to push an element onto the stack
(defun push-to-stack (element)
  (setq my-stack (cons element my-stack))
)

;; Function to pop an element from the stack
(defun pop-from-stack ()
  (if my-stack
    (setq popped-element (car my-stack))
    (prompt (AL:T "msg.stackIsEmpty"))
  )
  (setq my-stack (cdr my-stack))
  popped-element
)

;|;; Example usage:
(push-to-stack 10)
(push-to-stack 20)
(push-to-stack 30)


(setq popped-element (pop-from-stack))
(if popped-element
  (prompt (strcat (AL:T "msg.poppedElement") (rtos popped-element)))
)

|;

;|###################################################################################################################
  Algorithm use AutoLISP
  Some common data structures include arrays, linked lists, stacks, queues, trees, and graphs. 
|;

; Quick sort
(defun qsort (inlist / pivot dpivot ppivot index list1 list2 )
     (if (<= (length inlist) 1)
        inlist
        (progn
           (setq ppivot (/ (length inlist) 2))
           (setq pivot (nth ppivot inlist))
           (setq dpivot (nth ppivot inlist))
           (setq list1 ())
           (setq list2 ())
           (setq index 0)
           (while (< index (length inlist))
              (if (/= index ppivot)
                 (if (< (nth index inlist) pivot)
                    (setq list1 (append list1 (list (nth index inlist))))
                    (setq list2 (append list2 (list (nth index inlist))))
                 )
              )
              (setq index (+ index 1))
           )
           (setq list1 (qsort list1))
           (setq list2 (qsort list2))
           (setq inlist (append list1 (list dpivot) list2))
        )
     )
)

; Example usage:
;(setq my-list '(3 1 4 1 5 9 2 6 5 3 5))
;(setq sorted-list (qsort my-list))
;(setq chs (qsort chs))


(defun mySort(lst)
  (setq resList nil)
  (setq sortedList (vl-sort-i lst '<))
  (foreach i sortedList
    (setq resList (append resList (list (nth i lst))))))
;|
(setq myList '(3.1 1.2 4 1 5 9 2 6 5 3 5))
(setq sorted-list (mySort myList))
|;

