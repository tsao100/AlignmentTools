(if (not AL:T)
  (load (strcat (cond ((vl-registry-read "HKEY_CURRENT_USER\\SOFTWARE\\VB and VBA Program Settings\\AlignmentTools\\AppData" "Path")) ("D:")) "\\AlignmentTools\\Program\\I18n\\I18n.lsp") "")
) ;i18n: language engine (AL:T)
;;指令目錄
;;指令bat (BlkAlongTrack): 沿線形貼上圖塊及導電軌避開基鈑、搭接組件。      ;;
;;指令blockcount (blkcount): 用於計算圖塊數量並輸出。                      ;;
;;指令blockcountsettings (blkcountsettings): 用於設定輸出模式。            ;;
;;指令Copylayout (Colayout) :用於複製配置                                ;;
;;指令DeleteLayouts: 刪除所有跟檔名不同名稱的配置                          ;;
;;指令FSTCrossSection (FXn) : 根據選定的位置繪製FST斷面或版邊線。
;;指令hblock :將模型內建立的圖框選取後以兩個為一組按照順序生成配置。
;;指令newucs :將圖框轉正。  
;;指令numcopyPlus (nc+) :複製文字後尾數自動+1                            ;;
;;指令MarkRailLen
;;指令OneLayoutOneDwg 一圖一檔 使用方式詳 U:\USERS\Daney\ONELAYOUTONEDWG.mp4
;;指令ThirdRailCount (trc): 選擇要計算的線，計算圖塊數量並輸出至EXCEL。    ;;
;;指令ThirdRailReCount (trrc): 從EXCEL已有的選點資料重算   。
;;指令resetcellname (rscn): 重置cellname的值，將決定輸出至EXCEL的起始格。  ;;
;;指令setblockNameMap (sbnm): 用於設定圖塊名稱對應的轉換表。               ;;
;;指令SaveLayouts:將所有配置另存新檔，檔名同配置名稱                        ;;
;;指令@=: 取得基鈑的里程位置並做成list，然後再將這個list使用@=處理         ;;



;;                              -supertool-                                ;;
;;                                 Daney                                   ;;
;;                                                                         ;;
;;-------------------------------------------------------------------------;;
;;指令blockcount (blkcount): 用於計算圖塊數量並輸出。                      ;;
;;指令blockcountsettings (blkcountsettings): 用於設定輸出模式。            ;;
;;指令setblockNameMap (sbnm): 用於設定圖塊名稱對應的轉換表。               ;;
;;指令resetcellname (rscn): 重置cellname的值，將決定輸出至EXCEL的起始格。  ;;
;;指令ThirdRailCount (trc): 選擇要計算的線，計算圖塊數量並輸出至EXCEL。    ;;
;;指令ThirdRailReCount (trrc): 從EXCEL已有的選點資料重算   。              ;;
;;指令@=: 取得基鈑的里程位置並做成list，然後再將這個list使用@=處理         ;;


;載入線形函數庫
;將 acLibCS.dll 複製到 D:\AlignmentTools\Program\SuperTools\
(setq PublishMode T) ;control of PublishMode or not.
(setq DebugMode nil) ;control of DebugOrRelease
;(setq PublishMode nil) ;for easy switch
;(setq DebugMode T) ;for easy switch
(if DebugMode (setq DebugOrRelease "Debug") (setq DebugOrRelease "Release"))
(if PublishMode 
  (if (not acLibCS) (command "_netload" (strcat (AL:Root) "\\Program\\SuperTools\\acLibCS.dll")))
  (command "_netload" (strcat "D:\\Git\\acLibCS\\acLibCS\\bin\\" DebugOrRelease "\\acLibCS.dll"))
)

  
;FUNCTION @= 使用方式
;先取得基鈑的里程位置並做成list，然後再將這個list使用@=處理
;(setq lst '(708.115 708.475 709.225 709.975 710.725 711.475 712.225 712.925 713.625 714.325 715.025 715.725 716.425 717.175 717.925 718.675 719.425 720.175 720.925 721.675 722.425 723.175 723.925 724.675 725.425 726.175 726.925 727.675 728.425 729.175 729.925 730.675 731.425 732.175 732.925 733.675 734.425 735.175 735.535))
;(@= lst)
(defun @= (lst / nlst n) ()
  (cond ((< (length lst) 3) (princ (AL:T "msg.onlyTwoObjects")))
        (t (progn
                 (setq nlst '())
	         (setq nnlst'())
                 (setq n 0)
                 (setq nlst (cons (nth n lst) nlst))
                 (setq nlst (cons (nth n (reverse lst)) nlst))
                 (setq i 0)
  
                 (while (< n (- (length lst)2))
       
                                  (if (equal (setq dif(- (nth (1+ n) lst) (nth n lst))) (- (nth (+ n 2) lst) (nth (1+ n) lst))0.000001)

                                      (setq i (1+ i))
 
                                      (if (= i 0)
	                                  (progn
	                                        (setq nval (rtos (*  dif 1000) 2 0))
					        (setq nnlst (cons nval nnlst))      )
	                                  (progn
	                                        (setq nlst (cons (nth(1+ n)lst) nlst))
	                                        (setq nlst(vl-sort nlst '<))
	                                        (setq 1pt (car nlst))
	                                        (setq 2pt (cadr nlst))

	                                        (setq total (rtos (* (- 2pt 1pt) 1000) 2 0))
	                                        (setq dif (rtos (* dif 1000) 2 0))
	                                        (setq 01text (strcat (itoa (1+ i)) "@" dif))
	                                        (setq 02text (strcat "=" total))
	                                        (setq nval (strcat 01text 02text))
					        (setq nlst (cdr nlst))
					        (setq nnlst (cons nval nnlst))
					        (setq i 0)
					    )
					)
				    )
		            (setq n (1+ n))		   	                                        	        	       
	          )
	 )
       )
    )
  (setq dif(- (nth (1+ n) lst) (nth n lst)))
  (setq nval (rtos (*  dif 1000) 2 0))
  (setq nnlst (cons nval nnlst))
  (reverse nnlst)
)


;                                                                                                          ;
;function / 5@750=3750                                                                                     ;
;                                                                                                          ;
;(delete-repeat-elm lst)
(defun delete-repeat-elm ( lst / nlst n)
  (cond ((< (length lst) 3) lst)
	(t (progn
  (setq nlst '())
  (setq n 0)
  (setq nlst (cons (nth n lst) nlst))
  (setq nlst (cons (nth n (reverse lst)) nlst))

  (while (< n (- (length lst)2))
       (if
	 (null(equal (- (nth (1+ n) lst) (nth n lst)) (- (nth (+ n 2) lst) (nth (1+ n) lst))0.000001))
	 (setq nlst (cons (nth(1+ n)lst) nlst))
       )    
       (setq n (1+ n))
  )
  (setq nlst(vl-sort nlst '<))
  nlst
  ))
  )
)  
;(ss->insert-chainage-list blkssf-dp)
(defun ss->insert-chainage-list (ss / lst i ent)
  (setq lst '())
  (setq i 0)
  (while (< i  (sslength ss))
    (setq ent (ssname ss i))
    (if ent
      (setq lst (cons (car (getpw (cdr (assoc 10 (entget ent))))) lst))
    )
    (setq i (1+ i))
  )
  (reverse lst)
)
;(ss->list ssf)
(defun ss->list (ss / lst i ent)
  (setq lst '())
  (setq i 0)
  (while (< i  (sslength ss))
    (setq ent (ssname ss i))
    (if ent
      (setq lst (cons ent lst))
    )
    (setq i (1+ i))
  )
  (reverse lst)
)
(defun c:nc+() (c:numcopyPlus))
(defun c:numcopyPlus()
	(setq a (entget (car (entsel "\nSelect Text: "))))
        (setq text (cdr (assoc '1 a)))
        (setq ct (substr text (first-digit-reverse text)))
	(setq c (atoi ct))
	(setq d (cdr (assoc '10 a)))
	(setq f (cdr (assoc '11 a)))
	(setq e (getpoint "\nSelect a Relative Point: "))
		(setq x (- (car d) (car e)))
		(setq y (- (cadr d) (cadr e)))
		(setq m (- (car f) (car e)))
		(setq n (- (cadr f) (cadr e)))
        (setq cnext 'T)
  
        (while  cnext
   	  (setq nct (itoa (1+ c)))
  	  (while (< (strlen nct) (strlen ct))
		  (setq nct (strcat "0" nct))
	  )
          (setq xstr (strcat (substr text 1 (1- (first-digit-reverse text))) nct))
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
;從後面回推到不是數字為止
;- first-digit-reverse -
(defun first-digit-reverse (str) ;ex:(first-digit-reverse "A25C-613") = 6
  (setq strL (strlen str))
  (setq abcLength '0 ex strL)
  (while(= abcLength 0)
          (setq char (substr str ex '1))
          (if (member char '("0" "1" "2" "3" "4" "5" "6" "7" "8" "9"))
              (setq ex (1- ex) )
              (setq abcLength (1+ abcLength) )
         )
   )
  (1+ ex)
)

;;------------------=={ ThirdRailCount - 導電軌支架計算 }==------------------;;
;;                                                                          ;;
;;          使用指令：ThirdRailCount，可幫您完成計算導電軌支架的工作         ;;
;;                                                                          ;;
;;    事前工作:                                                           ;;
;;                                                                          ;;
;;    1.先開啟 導電軌圖塊名稱轉換表.xlsx                                    ;;
;;                                                                          ;;
;;    2.輸入轉換名稱(沒有需要新增及修改可忽略此步驟)                         ;;
;;                                                                          ;;
;;    3.在AutoCad使用setblockNameMap(SBNM)指令，完成圖塊名稱轉換設定        ;;
;;                                                                          ;;
;;    之後的使用流程                                                        ;;
;;                                                                          ;;
;;    1.開啟 導電軌零件計算 的檔案                                            ;;
;;    2.新增一行輸入每一列要填入的的零件名稱，並使用指令Set-column-setting-byExcel-3R ;;
;;    3.輸入指令TRC  3-2.點選PLINE  3-3.在EXCEL確認資料                     ;;

;;                                                                          ;;
;;--------------------------------------------------------------------------;;


;----------------------------------------------------------------------------;
;c:ThirdRailCount (縮寫:TRC)                                                 ;
;----------------------------------------------------------------------------;
(defun c:TRC() (c:ThirdRailCount))
(defun c:ThirdRailCount()
  (GetExcel)
  (get-column-setting-3R(getsetting "ThirdRail" "Putcolumn" "settingname" ""))
  (OsmodeOff)
  (setq cellname (strcat "B"(substr (get-active-cellname) 2)))
  (setq sel (entsel(strcat (AL:T "prm.selectNumber") (if(setq number (getcell (previouscolumn cellname)))number(AL:T "prm.unnamed")) (AL:T "prm.polyline"))))
  (setq ent (car sel))(setq entdata(entget ent))
  (setq pt (cadr sel))
  (ThirdRailCount pt)
  (OsmodeReturn)
)
;----------------------------------------------------------------------------;
;c:ThirdRailReCount (縮寫:TRRC)                                              ;
;----------------------------------------------------------------------------;
(defun c:TRRC() (c:ThirdRailReCount))
(defun c:ThirdRailReCount()
       (getexcel)
       (get-column-setting-3R(getsetting "ThirdRail" "Putcolumn" "settingname" ""))
       (setq accnrow (substr (setq accn (get-active-cellname)) 2))
       (setq startrow  (getstring (strcat "\nstartrow<" accnrow ">: ") ))
       (if (= startrow "")  (setq startrow accnrow)  )
       (ThirdRailReCount startrow)
)
;;ThirdRailReCount    -----------------------------------------------------;;
;;以座標重算導電軌零件數量。                                         ------;;

(defun ThirdRailReCount (startrow / x y ent nent pt startcell  );(getexcel)
       (while (setq x (getcell (strcat cn-XT startrow)))
	      (setq y (getcell (strcat cn-YT startrow)))
	      (setq z (getcell (strcat cn-ZT startrow)))
	      (command "zoom" "c" (list x y) '10)
	      (setq pt (list x y z))
	      (ThirdRailCount pt)
	      (setq startrow (nextrow startrow))
	)      
  (princ)
 )
;;ThirdRailCount    ------------------------------------------------------------------;;
(defun ThirdRailCount(pt / ent points ssf blkssf)
  (OsmodeOff)
  (setq ent (car (nentselp pt))) ;(entget ent)
  (if (= ent nil)
      (c:trc)
      (progn
          (if (= (setq enttype (cdr(assoc 0 (setq entdata (entget ent))))) "LWPOLYLINE")
              (if (=(setq entline (cdr(assoc 70 entdata))) 1)
	          (princ (setq errortext (strcat (AL:T "msg.row") row (AL:T "msg.theSelectedObjectIs") enttype (AL:T "msg.closedDoesNotMeetThe"))))
	          (progn
                        (setq points (MeasurePointsAlongPolyline ent))
                        (ZoomToPolyline points);Zoom
		        ;聚合線長度
		        (setq plen (vla-get-length (vlax-ename->vla-object ent))) 
		        (if cn-LH
			         (putcell (strcat cn-LH (substr (get-active-cellname) 2)) (rtos plen '2 '5))
			         (count:popup
                                             "Length will not put in excel" 64
                                             (princ"cn-LH is nil\nLength will not put in excel")
                                 )
			)
                        (setq ssf (ssget "f" points))
                        (setq blkssf (blkfiltered ssf))
                        (getblockNameMap)
                        (SpeedRampCounts)
                        (countAssemblyBlocks blkssf)
        	        (setq errortext nil)
    	           )
               )	  
               (princ (setq errortext (strcat (AL:T "msg.row") row (AL:T "msg.theSelectedObjectIs") enttype (AL:T "msg.doesNotMeetTheConditions"))))
	   )
       )	
  )
  (OsmodeReturn)
  (princ)
)
;ZoomToPoint                                                                 ;
(defun ZoomToPoint (points)
  (setq xMin (- (car points) 10) )
  (setq xMax (+ (car points) 10) )
  (setq yMin (- (cadr points) 10) )
  (setq yMax (+ (cadr points) 10) )
  (command "zoom" "w" (list xMin yMin) (list xMax yMax) "zoom" "s" "0.8X")
  (princ)
)
;blkfiltered                                                                 ;
(defun blkfiltered(ssgeted)
    (setq blkssf-filtered (ssadd)) ; 建立一個新的選集用於存儲圖塊

    (setq total-objs (sslength ssgeted)) ; 獲取 blkss 選集中的物件總數

    (setq i 0) ; 初始化計數器

    ; 遍歷 blkss 選集中的每個物件
    (while (< i total-objs)
           (setq ent (ssname ssgeted i)); 獲取選集中的物件
           (setq entType (cdr (assoc 0 (entget ent))))
           (if (equal "INSERT" entType) ; 檢查物件是否為圖塊
               (ssadd ent blkssf-filtered) ; 如果是圖塊，將物件添加到新的選集
           )
           (setq i (1+ i)) ; 增加計數器
    )
  blkssf-filtered
)
;SPEED RAMP Quantity Counts                                                  ;
(defun  SpeedRampCounts (/ count blockName item) 
     (setq FirstSRPoints (list (nth 0 points) (nth 1 points) (nth 2 points)))
     (setq revpoints(reverse points))
     (setq SecondSRPoints (list (nth 0 revpoints) (nth 1 revpoints) (nth 2 revpoints)))
     (setq Counts 0)
     (setq FirstSR (SR FirstSRPoints));(setq FirstSR "ST1")
     (setq SecondSR(SR SecondSRPoints));(setq SecondSR "ST1")
     (if (and FirstSR SecondSR)
         (setq SRamount 2)
         (if (and (null FirstSR) (null SecondSR))
	   (setq SRamount 0)
	   (setq SRamount 1)
	 )
     )
     (setq SRCounts (list(cons FirstSR 1)(cons SecondSR 1)) )
     (setq SRCounts (cobname SRCounts))
     (foreach item SRCounts
             (setq blockName (car item))
             (setq count (cdr item))
             (if (member blockName (list "ST1" "ST2" "ST3" "ST4" "ST5" "ST6" "ST7" "ST8" "ST9" "ST10" ))
	           (progn
	                 ;(prompt (strcat "\nBlock: " blockName ", Count: " (itoa count)))
	                           
	                 (cond
			      (   (= blockName "ST1") (if cn-R-ST1 (putcell (strcat cn-R-ST1 (substr (get-active-cellname) 2)) count)
							(count:popup "R-ST1 will not put in excel" 64 (princ"cn-R-ST1 is nil\nR-ST1 will not put in excel")))
                              )  
	                      (   (= blockName "ST2") (putcell (strcat cn-R-ST2 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST3") (putcell (strcat cn-R-ST3 (substr (get-active-cellname) 2)) count) )
	                      (   (= blockName "ST4") (putcell (strcat cn-R-ST4 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST5") (putcell (strcat cn-R-ST5 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST6") (putcell (strcat cn-R-ST6 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST7") (putcell (strcat cn-R-ST7 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST8") (putcell (strcat cn-R-ST8 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST9") (putcell (strcat cn-R-ST9 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST10") (putcell (strcat cn-R-ST10 (substr (get-active-cellname) 2)) count)  )
	                 )	    
	            )
	       )
       )
)
(defun SR (points / ssf blkssf idx lst blockCounts blockName count SR)
       (setq ssf (ssget "f" points));ssget "f" 籬選。
       (setq blkssf (blkfiltered ssf))
       (if blkssf
               (progn
                      (repeat (setq idx (sslength blkssf) )
	                      (setq lst (count:assoc++
			                             (count:effectivename (ssname blkssf (setq idx (1- idx))))
			                 lst
			                )
	                      )
                      )
		      (setq blockCounts lst)
		      (setq blockCounts (changename blockCounts  blockNameMap))
                      (foreach item blockCounts
                               (setq blockName (car item))
                               (setq count (cdr item))	
                               (if (member blockName (list "ST1" "ST2" "ST3" "ST4" "ST5" "ST6" "ST7" "ST8" "ST9" "ST10" ))
				   (setq SR blockName)
			       )
		      )
	       )
	)
  (setq lst nil)
  SR
 )
;countAssemblyBlocks                                                         ;
;----------------------------------------------------------------------------;
(defun countAssemblyBlocks (selSet / idx lst blockCounts blockName count SpliceAssemblyCount);(setq selSet blkssf);(setq lst nil)
  
  (if selSet
       (progn
            (repeat (setq idx (sslength selSet) )
	            (setq lst (count:assoc++
			              (count:effectivename (ssname selSet (setq idx (1- idx))))
			        lst
			       )
	             )
            )
           (setq blockCounts lst)
           ;-----將名稱轉換-----------
           (setq blockCounts (changename blockCounts  blockNameMap))
           ;---將重複名稱結合--
           (setq blockCounts (cobname blockCounts))
           ; Print the block names and their counts
           (foreach item blockCounts
               (setq blockName (car item))
               (setq count (cdr item))
	       (if (= blockName FirstSR) (setq count(- count 1) ) )
	       (if (= blockName SecondSR) (setq count(- count 1) ) )
               (if (member blockName (list "ST1" "ST2" "ST3" "ST4" "ST5" "ST6" "ST7" "ST8" "ST9" "ST10" "EXPANSION JOINT" "POWER FEED ASSEMBLY" "LOW SPEED RAMP" "HIGH SPEED RAMP" "ANCHOR ASSEMBLY" ))
	           (progn
	                 (prompt (strcat "\nBlock: " blockName ", Count: " (itoa count)))
	                           
	                 (cond
			      (   (= blockName "ST1") (putcell (strcat cn-ST1 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST2") (putcell (strcat cn-ST2 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST3") (putcell (strcat cn-ST3 (substr (get-active-cellname) 2)) count) )
	                      (   (= blockName "ST4") (putcell (strcat cn-ST4 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST5") (putcell (strcat cn-ST5 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST6") (putcell (strcat cn-ST6 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST7") (putcell (strcat cn-ST7 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST8") (putcell (strcat cn-ST8 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST9") (putcell (strcat cn-ST9 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "ST10") (putcell (strcat cn-ST10 (substr (get-active-cellname) 2)) count)  )
	                      (   (= blockName "EXPANSION JOINT") (putcell (strcat cn-EJ (substr (get-active-cellname) 2)) count)  )
            	              (   (= blockName "POWER FEED ASSEMBLY") (putcell (strcat cn-PF (substr (get-active-cellname) 2)) count)  )
			      (   (= blockName "LOW SPEED RAMP") (putcell (strcat cn-LSR (substr (get-active-cellname) 2)) count)  )
			      (   (= blockName "HIGH SPEED RAMP") (putcell (strcat cn-HSR (substr (get-active-cellname) 2)) count)  )
			      (   (= blockName "ANCHOR ASSEMBLY") (putcell (strcat cn-AA (substr (get-active-cellname) 2)) count)  )
	                 )	    
	            )
	       )
           )
	   ;;搭接組件Splice Assembly
	   (setq SpliceAssemblyCount(cdr (assoc "SPLICE ASSEMBLY" blockCounts)))
	   (setq EJCounts (cdr(assoc "EXPANSION JOINT" blockCounts)))
	   (if SpliceAssemblyCount
	       (if EJCounts
			   (setq SpliceAssemblyCount (+ SpliceAssemblyCount (* 2 EJCounts) SRamount) )  
			   (setq SpliceAssemblyCount (+ SpliceAssemblyCount  SRamount)  )      
               )                    
	       (setq SpliceAssemblyCount SRamount)		       
	   )
	   (putcell  (strcat cn-SA (substr (get-active-cellname) 2))  SpliceAssemblyCount);(prompt (strcat "\nBlock: " "SPLICE ASSEMBLY" ", Count: " (itoa SpliceAssemblyCount)))
           ;x y z point
	   (if cn-XT (putcell (strcat cn-XT (substr (get-active-cellname) 2)) (car pt)) (count:popup "Point X will not put in excel" 64 (princ"cn-XT is nil\nPoint X will not put in excel")))
           (if cn-YT(putcell (strcat cn-YT (substr (get-active-cellname) 2)) (cadr pt)) (count:popup "Point Y will not put in excel" 64 (princ"cn-YT is nil\nPoint Y will not put in excel")))
           (if cn-ZT(putcell (strcat cn-ZT (substr (get-active-cellname) 2)) (caddr pt)) (count:popup "Point Z will not put in excel" 64 (princ"cn-ZT is nil\nPoint Z will not put in excel")))
       )
       (prompt "\nNo selection found.")
  ) ;把cellname還原
  (ActiveCellDown)  ;將cellname設為下一排，下次使用便會從下一排開始
  (setq lst nil)
  (princ)
)
;ZoomToPolyline                                                              ;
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
  (command "zoom" "w" (list xMin yMin) (list xMax yMax) "zoom" "s" "0.8X")
  (princ)
)
;MeasurePointsAlongPolyline                                                  ;
;----------------------------------------------------------------------------;
(defun MeasurePointsAlongPolyline (ent) ;at about 1 meter interval
      (setq pline (vlax-ename->vla-object ent))
      (setq plength (vla-get-length pline))
      (setq num-interval (1+ (fix plength)))
      (setq num-points (1+ num-interval))
      (setq interval (/ plength num-interval))
      (setq dist 0.0)
      (setq points '())
      
      (repeat num-points
        (setq pt1 (vlax-curve-getpointatdist ent dist))
        (setq points (cons pt1 points))
        (setq dist (+ dist interval))
      )     
      (setq points (reverse points)) 
)
;;MaxRow    --------------------------------------------------------------;;
;;用以找尋有數值的範圍，例如: (MaxRow "T2")-->125 。代表T2 ~ T126皆有數值。 
(defun MaxRow (cell / times)
  (setq times 0)
  (while (getcell cell)
         (setq times (1+ times))
         (setq cell (NextRow cell))
  )times  
)
;----------------------------------------------------------------------------;
;c:setblockNameMap (縮寫:SBNM)                                               ;
;----------------------------------------------------------------------------;
(defun c:sbnm() (c:setblockNameMap))
(defun c:setblockNameMap () 	 
     (GetExcel)
     (setq ori-cellval (getcell (setq ori-cellname "A3")))
     (setq trn-cellval (getcell (setq trn-cellname "B3")))
     (setq blockNameMap nil)
     (while ori-cellval
           (progn
                 (setq ori-cellval (getcell ori-cellname))
                 (setq trn-cellval (getcell trn-cellname))
    
                 (if blockNameMap
                     (setq blockNameMap (cons (cons ori-cellval trn-cellval) blockNameMap))
	             (setq blockNameMap (list(cons ori-cellval trn-cellval)))
                 )
    
                 (setq ori-cellname (nextrow ori-cellname))
                 (setq trn-cellname (nextrow trn-cellname))
           )
      )
  (savesetting "ThirdRail" "Count" "blockNameMap" (vl-prin1-to-string blockNameMap) )
  (princ (AL:T "msg.blockNameMappingSetupCompleted"))
  (princ)
)

;getblockNameMap
(defun getblockNameMap ()
  (setq blockNameMap
   (read (getsetting "ThirdRail" "Count" "blockNameMap" "blockNameMap has not been set yet"))
  )
)

;鎖點設定----------------------------------------------------------------------------;
(defun OsmodeOff()
(setq oldm (getvar 'osmode)) ;存儲目前設定。
(setvar "osmode" '0) ; 關閉物件鎖點
)
(defun OsmodeReturn() (setvar "osmode" oldm) )

;;-------------------------------------------------------------------------;;
;;Function to change name and combine same names in list                   ;;
;;將名稱依轉換表轉換 以及 將清單內相同名稱的項目結合                       ;;
;---------------------------------------------------------------------------;
;changename                                                                 ;
;---------------------------------------------------------------------------;
(defun changename (lst namemap)
  (setq result '()) ; 初始化結果清單
  (foreach item lst
    (setq name (car item))
    (setq count (cdr item))
    ; 檢查 namemap 中是否存在對應的名稱轉換
    (setq mapped-name (cdr (assoc name namemap)))
    (if mapped-name
      ; 如果存在對應的名稱轉換，則將其用作名稱
      (setq name mapped-name))
    ; 將名稱和數量添加到結果清單
    (setq result (append result (list (cons name count))))
  )
  result ; 返回最終結果清單
)
;使用範例
;(setq namemap (list (cons "10" "ST1")(cons "20" "ST2")(cons "A" "STA")))
;(setq mylt '(("10" . 1)("A" . 2)("20" . 1)))
;(setq converted-list (changename mylt namemap))--->(("ST1" . 1) ("STA" . 2) ("ST2" . 1))

;----------------------------------------------------------------------------;
;cobname                                                                     ;
(defun cobname (lst)
  (setq result '()) ; 初始化結果清單

  (foreach item lst
    (setq name (car item))
    (setq count (cdr item))
    
    ; 檢查結果清單中是否已經有相同名稱的元素
    (setq existing-item (assoc name result))
    
    (if existing-item
      ; 如果已經有相同名稱的元素，則更新其數量
      (setq result (subst (cons name (+ count (cdr existing-item))) existing-item result))
      ; 否則，在結果中添加新的元素
      (setq result (append result (list (cons name count))))
    )
  )
  result ; 返回最終結果清單
)
;使用範例
;(setq mylist '(("ST6" . 1)("ST3" . 2)("ST6" . 2)("ST6" . 2)("ST3" . 1)("ST6" . 1)("ST5" . 1)))
;(setq combined-list (cobname mylist))--->(("ST6" . 6) ("ST3" . 3) ("ST5" . 1))

;set column setting
;                                
;                                                                                              
(defun c:Set-column-setting-3R (/ option);(c:Set-column-setting-3R)
  ;(reset-column-setting-3R)
  (setq continue 1)
  (while (= continue 1)
         (initget 128 "[Finish(FH) ST1(1) ST2(2) ST3(3) ST4(4) ST5(5) ST6(6) ST7(7) ST8(8) ST9(9) ST10(10) R-ST1(R1) R-ST2(R2) R-ST3(R3) R-ST4(R4) R-ST5(R5) R-ST6(R6) R-ST7(R7) R-ST8(R8) R-ST9(R9) R-ST10(R10)
                        EXPANSION JOINT(EJ) POWER FEED ASSEMBLY(PF) LOW SPEED RAMP(LSR) HIGH SPEED RAMP(HSR) ANCHOR ASSEMBLY(AA) SPLICE ASSEMBLY(SA) Length(LH) Xpt(XT) Ypt(YT) Zpt(ZT)]")
         (setq option (strcase (getkword
                "\nEnter an option:\n[Finish(FH)/ST1(1)/ST2(2)/ST3(3)/ST4(4)/ST5(5)/ST6(6)/ST7(7)/ST8(8)/ST9(9)/ST10(10)/R-ST1(R1)/R-ST2(R2)/R-ST3(R3)/R-ST4(R4)/R-ST5(R5)/R-ST6(R6)/R-ST7(R7)/R-ST8(R8)/R-ST9(R9)/R-ST10(R10)/EXPANSION JOINT(EJ)/POWER FEED ASSEMBLY(PF)/LOW SPEED RAMP(LSR)/HIGH SPEED RAMP(HSR)/ANCHOR ASSEMBLY(AA)/SPLICE ASSEMBLY(SA)/Length(LH)/Xpt(XT)/Ypt(YT)/Zpt(ZT)]"))) ;設定選項

         (cond ;set column
               ( (equal option "1")   (setq cn-ST1 (getstring"\ncolumn"))   )
               ( (equal option "2")   (setq cn-ST2 (getstring"\ncolumn"))   )
               ( (equal option "3")   (setq cn-ST3 (getstring"\ncolumn"))   )
               ( (equal option "4")   (setq cn-ST4 (getstring"\ncolumn"))   )
               ( (equal option "5")   (setq cn-ST5 (getstring"\ncolumn"))   )
	       ( (equal option "6")   (setq cn-ST6 (getstring"\ncolumn"))   )
	       ( (equal option "7")   (setq cn-ST7 (getstring"\ncolumn"))   )
	       ( (equal option "8")   (setq cn-ST8 (getstring"\ncolumn"))   )
	       ( (equal option "9")   (setq cn-ST9 (getstring"\ncolumn"))   )
	       ( (equal option "10")  (setq cn-ST10 (getstring"\ncolumn"))  )
	       ( (equal option "R1")  (setq cn-R-ST1 (getstring"\ncolumn")) )
               ( (equal option "R2")  (setq cn-R-ST2 (getstring"\ncolumn")) )
               ( (equal option "R3")  (setq cn-R-ST3 (getstring"\ncolumn")) )
               ( (equal option "R4")  (setq cn-R-ST4 (getstring"\ncolumn")) )
               ( (equal option "R5")  (setq cn-R-ST5 (getstring"\ncolumn")) )
	       ( (equal option "R6")  (setq cn-R-ST6 (getstring"\ncolumn")) )
	       ( (equal option "R7")  (setq cn-R-ST7 (getstring"\ncolumn")) )
	       ( (equal option "R8")  (setq cn-R-ST8 (getstring"\ncolumn")) )
	       ( (equal option "R9")  (setq cn-R-ST9 (getstring"\ncolumn")) )
	       ( (equal option "R10") (setq cn-R-ST10 (getstring"\ncolumn")))
	       ( (equal option "EJ")  (setq cn-EJ (getstring"\ncolumn"))    )
	       ( (equal option "PF")  (setq cn-PF (getstring"\ncolumn"))    )
	       ( (equal option "LSR") (setq cn-LSR (getstring"\ncolumn"))   )
	       ( (equal option "HSR") (setq cn-HSR (getstring"\ncolumn"))   )
	       ( (equal option "AA")  (setq cn-AA (getstring"\ncolumn"))    )
	       ( (equal option "SA")  (setq cn-SA (getstring"\ncolumn"))    )
	       ( (equal option "LH")  (setq cn-LH (getstring"\ncolumn"))    )
	       ( (equal option "XT")  (setq cn-XT (getstring"\ncolumn"))    )
	       ( (equal option "YT")  (setq cn-YT (getstring"\ncolumn"))    )
	       ( (equal option "ZT")  (setq cn-ZT (getstring"\ncolumn"))    )
	       
               ( (equal option "FH")  (setq continue 0)   )

               (  t    (princ "\nInvalid option. Please try again.\n")  )
         )
    )
  (setq settinglist (list (cons "cn-ST1" cn-ST1)(cons "cn-ST2" cn-ST2)(cons "cn-ST3" cn-ST3)(cons "cn-ST4" cn-ST4)(cons "cn-ST5" cn-ST5)(cons "cn-ST6" cn-ST6)(cons "cn-ST7" cn-ST7)(cons "cn-ST8" cn-ST8)(cons "cn-ST9" cn-ST9)(cons "cn-ST10" cn-ST10)
			  (cons "cn-R-ST1" cn-R-ST1)(cons "cn-R-ST2" cn-R-ST2)(cons "cn-R-ST3" cn-R-ST3)(cons "cn-R-ST4" cn-R-ST4)(cons "cn-R-ST5" cn-R-ST5)(cons "cn-R-ST6" cn-R-ST6)(cons "cn-R-ST7" cn-R-ST7)(cons "cn-R-ST8" cn-R-ST8)(cons "cn-R-ST9" cn-R-ST9)(cons "cn-R-ST10" cn-R-ST10)
			  (cons "cn-EJ" cn-EJ)(cons "cn-PF" cn-PF)(cons "cn-LSR" cn-LSR)(cons "cn-HSR" cn-HSR)(cons "cn-AA" cn-AA)(cons "cn-SA" cn-SA)(cons "cn-LH" cn-LH)(cons "cn-XT" cn-XT)(cons "cn-YT" cn-YT)(cons "cn-ZT" cn-ZT)))
  
  (savesetting "ThirdRail" "Putcolumn" (savesetting "ThirdRail" "Putcolumn" "settingname" (getstring"\nsetting name")) (vl-prin1-to-string settinglist))
  (princ)
)
;(c:change-column-setting)
(defun c:change-column-setting-3R ()
       (savesetting "ThirdRail" "Putcolumn" "settingname" (getstring"\nsetting name"))
       (princ)
)
;(get-column-setting-3R "0605")  
(defun get-column-setting-3R (setting-name);(setq setting-name "0605") (getsetting  "ThirdRail" "Putcolumn" "0605" "")
   (setq settinglist (read(getsetting  "ThirdRail" "Putcolumn" setting-name "")))
   (setq cn-ST1 (cdr(assoc "cn-ST1" settinglist)))(if cn-ST1 (prompt (strcat "\ncn-ST1 is " cn-ST1))(prompt"\ncn-ST1 is nil"))
   (setq cn-ST2 (cdr(assoc "cn-ST2" settinglist)))(if cn-ST2 (prompt (strcat "\ncn-ST2 is " cn-ST2))(prompt"\ncn-ST2 is nil"))           
   (setq cn-ST3 (cdr(assoc "cn-ST3" settinglist)))(if cn-ST3 (prompt (strcat "\ncn-ST3 is " cn-ST3))(prompt"\ncn-ST3 is nil"))           
   (setq cn-ST4 (cdr(assoc "cn-ST4" settinglist)))(if cn-ST4 (prompt (strcat "\ncn-ST4 is " cn-ST4))(prompt"\ncn-ST4 is nil"))            
   (setq cn-ST5 (cdr(assoc "cn-ST5" settinglist)))(if cn-ST5 (prompt (strcat "\ncn-ST5 is " cn-ST5))(prompt"\ncn-ST5 is nil"))	       
   (setq cn-ST6 (cdr(assoc "cn-ST6" settinglist)))(if cn-ST6 (prompt (strcat "\ncn-ST6 is " cn-ST6))(prompt"\ncn-ST6 is nil"))	       
   (setq cn-ST7 (cdr(assoc "cn-ST7" settinglist)))(if cn-ST7 (prompt (strcat "\ncn-ST7 is " cn-ST7))(prompt"\ncn-ST7 is nil"))	       
   (setq cn-ST8 (cdr(assoc "cn-ST8" settinglist)))(if cn-ST8 (prompt (strcat "\ncn-ST8 is " cn-ST8))(prompt"\ncn-ST8 is nil"))	       
   (setq cn-ST9 (cdr(assoc "cn-ST9" settinglist)))(if cn-ST9 (prompt (strcat "\ncn-ST9 is " cn-ST9))(prompt"\ncn-ST9 is nil"))	       
   (setq cn-ST10 (cdr(assoc "cn-ST10" settinglist)))(if cn-ST10 (prompt (strcat "\ncn-ST10 is " cn-ST10))(prompt"\ncn-ST10 is nil"))	       
   (setq cn-R-ST1 (cdr(assoc "cn-R-ST1" settinglist)))(if cn-R-ST1 (prompt (strcat "\ncn-R-ST1 is " cn-R-ST1))(prompt"\ncn-R-ST1 is nil"))             
   (setq cn-R-ST2 (cdr(assoc "cn-R-ST2" settinglist)))(if cn-R-ST2 (prompt (strcat "\ncn-R-ST2 is " cn-R-ST2))(prompt"\ncn-R-ST2 is nil"))            
   (setq cn-R-ST3 (cdr(assoc "cn-R-ST3" settinglist)))(if cn-R-ST3 (prompt (strcat "\ncn-R-ST3 is " cn-R-ST3))(prompt"\ncn-R-ST3 is nil"))
   (setq cn-R-ST4 (cdr(assoc "cn-R-ST4" settinglist)))(if cn-R-ST4 (prompt (strcat "\ncn-R-ST4 is " cn-R-ST4))(prompt"\ncn-R-ST4 is nil"))
   (setq cn-R-ST5 (cdr(assoc "cn-R-ST5" settinglist)))(if cn-R-ST5 (prompt (strcat "\ncn-R-ST5 is " cn-R-ST5))(prompt"\ncn-R-ST5 is nil"))
   (setq cn-R-ST6 (cdr(assoc "cn-R-ST6" settinglist)))(if cn-R-ST6 (prompt (strcat "\ncn-R-ST6 is " cn-R-ST6))(prompt"\ncn-R-ST6 is nil"))
   (setq cn-R-ST7 (cdr(assoc "cn-R-ST7" settinglist)))(if cn-R-ST7 (prompt (strcat "\ncn-R-ST7 is " cn-R-ST7))(prompt"\ncn-R-ST7 is nil"))	       
   (setq cn-R-ST8 (cdr(assoc "cn-R-ST8" settinglist)))(if cn-R-ST8 (prompt (strcat "\ncn-R-ST8 is " cn-R-ST8))(prompt"\ncn-R-ST8 is nil"))	       
   (setq cn-R-ST9 (cdr(assoc "cn-R-ST9" settinglist)))(if cn-R-ST9 (prompt (strcat "\ncn-R-ST9 is " cn-R-ST9))(prompt"\ncn-R-ST9 is nil"))	       
   (setq cn-R-ST10 (cdr(assoc "cn-R-ST10" settinglist)))(if cn-R-ST10 (prompt (strcat "\ncn-R-ST10 is " cn-ST1))(prompt"\ncn-R-ST10 is nil"))	       
   (setq cn-EJ (cdr(assoc "cn-EJ" settinglist)))(if cn-EJ (prompt (strcat "\ncn-EJ is " cn-EJ))(prompt"\ncn-EJ is nil"))	       
   (setq cn-PF (cdr(assoc "cn-PF" settinglist)))(if cn-PF (prompt (strcat "\ncn-PF is " cn-PF))(prompt"\ncn-PF is nil"))	       
   (setq cn-LSR (cdr(assoc "cn-LSR" settinglist)))(if cn-LSR (prompt (strcat "\ncn-LSR is " cn-LSR))(prompt"\ncn-LSR is nil"))	       
   (setq cn-HSR (cdr(assoc "cn-HSR" settinglist)))(if cn-HSR (prompt (strcat "\ncn-HSR is " cn-HSR))(prompt"\ncn-HSR is nil"))	       
   (setq cn-AA (cdr(assoc "cn-AA" settinglist)))(if cn-AA (prompt (strcat "\ncn-AA is " cn-AA))(prompt"\ncn-AA is nil"))	       
   (setq cn-SA (cdr(assoc "cn-SA" settinglist)))(if cn-SA (prompt (strcat "\ncn-SAis " cn-SA))(prompt"\ncn-SA is nil"))	       
   (setq cn-LH (cdr(assoc "cn-LH" settinglist)))(if cn-LH (prompt (strcat "\ncn-LH is " cn-LH))(prompt"\ncn-LH is nil"))
   (setq cn-XT (cdr(assoc "cn-XT" settinglist)))(if cn-XT (prompt (strcat "\ncn-XT is " cn-XT))(prompt"\ncn-XT is nil"))
   (setq cn-YT (cdr(assoc "cn-YT" settinglist)))(if cn-YT (prompt (strcat "\ncn-YT is " cn-YT))(prompt"\ncn-YT is nil"))
   (setq cn-ZT (cdr(assoc "cn-ZT" settinglist)))(if cn-ZT (prompt (strcat "\ncn-ZT is " cn-ZT))(prompt"\ncn-ZT is nil"))
)
;(reset-column-setting-3R)
(defun c:reset-column-setting-3R()(reset-column-setting-3R))
(defun reset-column-setting-3R()
   (setq cn-ST1 nil)
   (setq cn-ST2 nil)            
   (setq cn-ST3 nil)           
   (setq cn-ST4 nil)             
   (setq cn-ST5 nil)	       
   (setq cn-ST6 nil)	       
   (setq cn-ST7 nil)	       
   (setq cn-ST8 nil)	       
   (setq cn-ST9 nil)	       
   (setq cn-ST10 nil)	       
   (setq cn-R-ST1 nil)             
   (setq cn-R-ST2 nil)            
   (setq cn-R-ST3 nil)
   (setq cn-R-ST4 nil)
   (setq cn-R-ST5 nil)
   (setq cn-R-ST6 nil)
   (setq cn-R-ST7 nil)	       
   (setq cn-R-ST8 nil)	       
   (setq cn-R-ST9 nil)	       
   (setq cn-R-ST10 nil)	       
   (setq cn-EJ nil)	       
   (setq cn-PF nil)	       
   (setq cn-LSR nil)	       
   (setq cn-HSR nil)	       
   (setq cn-AA nil)	       
   (setq cn-SA nil)	       
   (setq cn-LH nil)
   (setq cn-XT nil)
   (setq cn-YT nil)
   (setq cn-ZT nil)
)
;(c:Set-column-setting-byExcel-3R)
(defun c:Set-column-setting-byExcel-3R (/ column val)
  (getexcel)
  (setq column (substr (get-active-cellname) 1 (- (first-digit(get-active-cellname)) 1)))
  (setq column-digit (Alpha2Number column))
  (while (> column-digit 0)
    (setq val (getcell (get-active-cellname)))
    (setq column (Number2Alpha column-digit))
    (cond ;set column
               ( (equal val "ST1")   (setq cn-ST1 column)   )
               ( (equal val "ST2")   (setq cn-ST2 column)   )
               ( (equal val "ST3")   (setq cn-ST3 column)   )
               ( (equal val "ST4")   (setq cn-ST4 column)   )
               ( (equal val "ST5")   (setq cn-ST5 column)   )
	       ( (equal val "ST6")   (setq cn-ST6 column)   )
	       ( (equal val "ST7")   (setq cn-ST7 column)   )
	       ( (equal val "ST8")   (setq cn-ST8 column)   )
	       ( (equal val "ST9")   (setq cn-ST9 column)   )
	       ( (equal val "ST10")  (setq cn-ST10 column)  )
	       ( (equal val "R-ST1")  (setq cn-R-ST1 column) )
               ( (equal val "R-ST2")  (setq cn-R-ST2 column) )
               ( (equal val "R-ST3")  (setq cn-R-ST3 column) )
               ( (equal val "R-ST4")  (setq cn-R-ST4 column) )
               ( (equal val "R-ST5")  (setq cn-R-ST5 column) )
	       ( (equal val "R-ST6")  (setq cn-R-ST6 column) )
	       ( (equal val "R-ST7")  (setq cn-R-ST7 column) )
	       ( (equal val "R-ST8")  (setq cn-R-ST8 column) )
	       ( (equal val "R-ST9")  (setq cn-R-ST9 column) )
	       ( (equal val "R-ST10") (setq cn-R-ST10 column))
	       ( (equal val "EXPANSION JOINT")  (setq cn-EJ column)    )
	       ( (equal val "POWER FEED ASSEMBLY")  (setq cn-PF column)    )
	       ( (equal val "LOW SPEED RAMP") (setq cn-LSR column)   )
	       ( (equal val "HIGH SPEED RAMP") (setq cn-HSR column)   )
	       ( (equal val "ANCHOR ASSEMBLY")  (setq cn-AA column)    )
	       ( (equal val "SPLICE ASSEMBLY")  (setq cn-SA column)    )
	       ( (equal val "LENGTH")  (setq cn-LH column)    )
	       ( (equal val "X")  (setq cn-XT column)    )
	       ( (equal val "Y")  (setq cn-YT column)    )
	       ( (equal val "Z")  (setq cn-ZT column)    )
    )
    (setq column-digit(- column-digit 1))
    (if (> column-digit 0) (ActiveCellLeft))
  )
  (setq settinglist (list (cons "cn-ST1" cn-ST1)(cons "cn-ST2" cn-ST2)(cons "cn-ST3" cn-ST3)(cons "cn-ST4" cn-ST4)(cons "cn-ST5" cn-ST5)(cons "cn-ST6" cn-ST6)(cons "cn-ST7" cn-ST7)(cons "cn-ST8" cn-ST8)(cons "cn-ST9" cn-ST9)(cons "cn-ST10" cn-ST10)
			  (cons "cn-R-ST1" cn-R-ST1)(cons "cn-R-ST2" cn-R-ST2)(cons "cn-R-ST3" cn-R-ST3)(cons "cn-R-ST4" cn-R-ST4)(cons "cn-R-ST5" cn-R-ST5)(cons "cn-R-ST6" cn-R-ST6)(cons "cn-R-ST7" cn-R-ST7)(cons "cn-R-ST8" cn-R-ST8)(cons "cn-R-ST9" cn-R-ST9)(cons "cn-R-ST10" cn-R-ST10)
			  (cons "cn-EJ" cn-EJ)(cons "cn-PF" cn-PF)(cons "cn-LSR" cn-LSR)(cons "cn-HSR" cn-HSR)(cons "cn-AA" cn-AA)(cons "cn-SA" cn-SA)(cons "cn-LH" cn-LH)(cons "cn-XT" cn-XT)(cons "cn-YT" cn-YT)(cons "cn-ZT" cn-ZT)))
  
  (savesetting "ThirdRail" "Putcolumn" (savesetting "ThirdRail" "Putcolumn" "settingname" (getstring"\nsetting name")) (vl-prin1-to-string settinglist))
  (princ)
)


;;--------------=={ SuperCount1.3.lsp  - Block Counter }==--------------;;
;;         這個程式提供兩種指令，blockcount和blockcountsettings。       ;;
;;          blockcount指令可以計算被選擇圖塊的數量，並整理輸出。        ;;
;;         blockcountsettings指令可以設定輸出的形式，和編排順序。       ;;
;;----------------------------------------------------------------------;;

;先將預設值設定好
(setq
    count:version "1-3"
    count:defaults
   '(
        (out "excel")
        (tg1 "1")
        (tg2 "1")
        (tg3 "1")
        (hdm "hed")
        (ed1 "Block Data")
        (ed2 "Preview")
        (ed3 "Block Name")
        (ed4 "Count")
        (srt "blk")
        (ord "asc")
    )
)
;;修正目錄字串中的斜杠---------------------------------------------------------;;
;;例:(count:fixdir "C:/Users/John/Documents/")-->"C:\\Users\\John\\Documents"  ;;
(defun count:fixdir ( dir )
    (vl-string-right-trim "\\" (vl-string-translate "/" "\\" dir))
)

;;獲取一個用於存儲檔案的路徑---------------------------------------------------;;
(defun count:getsavepath ( / tmp )
    (cond      
        (   (setq tmp (getvar 'roamablerootprefix))   (strcat (count:fixdir tmp) "\\Support")   )
        (   (setq tmp (findfile "acad.pat"))   (count:fixdir (vl-filename-directory tmp))   )
        (   (count:fixdir (vl-filename-directory (vl-filename-mktemp)))   )
    )
)
(setq count:savepath (count:getsavepath) ;; Save path for DCL & Config files
      count:dclfname (strcat count:savepath "\\DADA_count_V" count:version ".dcl")
      count:cfgfname (strcat count:savepath "\\DADA_count_V" count:version ".cfg")
)

;;c:blockcount (blkcount)------------------------------------------------------------;;
;;使用前可以先用blockcountsetting設定好輸出模式
(defun c:blkcount() (c:blockcount))
(defun c:blockcount

    (
        /
        *error*
        all
        col
        des dir
        ed1 ed2 ed3 ed4
        fil fnm fun
        hgt
        idx ins
        lst
        ord out
        row
        sel srt
        tab tg1 tg2 tg3 tmp
        xrf
    )
    ;定義*error*
    (defun *error* ( msg )
        (if (= 'file (type des));檢查des是否為file類型
            (close des);是的話關閉des
        )
        (if (and (= 'vla-object (type tab));以下五個條件都成立的話
                 (null (vlax-erased-p tab))
                 (= "AcDbTable" (vla-get-objectname tab))
                 (vlax-write-enabled-p tab)
                 (vlax-property-available-p tab 'regeneratetablesuppressed t)
            )
            (vla-put-regeneratetablesuppressed tab :vlax-false);將表格的regenerateta...屬性設置為vlax-false
        )
        (if (and (= 'vla-object (type count:wshobject))
                 (not (vlax-object-released-p count:wshobject))
            )
            (progn
                (vlax-release-object count:wshobject)
                (setq count:wshobject nil)
            )
        );這段程式碼確保了在特定條件下釋放 AutoCAD 中的 VLA 物件 count:wshobject
        (count:endundo (count:acdoc));確保撤銷
        (if (and msg (not (wcmatch (strcase msg t) "*break,*cancel*,*exit*")))
            (princ (strcat "\nError: " msg))
        )
        (princ)
    )
    ;如果count:cfgfname還沒有值，將預設值寫入
    (if (not (findfile count:cfgfname))
        (count:writecfg count:cfgfname (mapcar 'cadr count:defaults))
    )
    ;讀取cfg name 代數
    (count:readcfg count:cfgfname (mapcar 'car count:defaults))
    (foreach sym count:defaults
        (if (not (boundp (car sym))) (apply 'set sym))
    )
    (if (and (= "tab" out) (not (vlax-method-applicable-p (vla-get-modelspace (count:acdoc)) 'addtable)))
        (setq out "txt")
    )
    ;startundo
    (count:startundo (count:acdoc))

    (while (setq tmp (tblnext "block" (null tmp)))
        (if (= 4 (logand 4 (cdr (assoc 70 tmp))))
            (setq xrf (vl-list* "," (cdr (assoc 2 tmp)) xrf))
        )
    )
    (if xrf
        (setq fil  (list '(0 . "INSERT") '(-4 . "<NOT") (cons 2 (apply 'strcat (cdr xrf))) '(-4 . "NOT>")))
        (setq fil '((0 . "INSERT")))
    )
    ;得到選許範圍選集，預設為全部
    (cond
        (   (null (setq all (ssget "_X" fil)))
            (count:popup
                "No Blocks Found" 64
                (princ "No blocks were found in the active drawing.")
            )
        )
        (   (and (= "tab" out) (= 4 (logand 4 (cdr (assoc 70 (tblsearch "layer" (getvar 'clayer)))))))
            (count:popup
                "Current Layer Locked" 64
                (princ "Please unlock the current layer before using this program.")
            )
        )
        (   (progn
                (setvar 'nomutt 1)
                (princ "\nSelect blocks to count <all>: ")
                (setq sel
                    (cond
                        (   (null (setq sel (vl-catch-all-apply 'ssget (list fil))))
                            all
                        )
                        (   (null (vl-catch-all-error-p sel))
                            sel
                        )
                    )
                )
                (setvar 'nomutt 0)
                (null sel)
            )
        )
	;如果設定為輸出表格，用戶點選插入點
        (   (or (= "com" out)
		(= "excel" out)
                (and (=  "tab" out) (setq ins (getpoint "\nSpecify point for table: ")))
                (and (/= "tab" out)
                    (setq fnm
                        (getfiled "Create Output File"
                            (cond
                                (   (and (setq dir (getenv "LMac\\countdir"))
                                         (vl-file-directory-p (setq dir (count:fixdir dir)))
                                    )
                                    (strcat dir "\\")
                                )
                                (   (getvar 'dwgprefix))
                            )
                            out 1
                        )
                    )
                )
            )
	    ;處理計算清單lst
            (repeat (setq idx (sslength sel))
                (setq lst (count:assoc++ (count:effectivename (ssname sel (setq idx (1- idx)))) lst))
            )
	    ;圖塊順序照setting排序
            (if (= "blk" srt)
                (setq fun (eval (list 'lambda '( a b ) (list (if (= "asc" ord) '< '>) '(strcase (car a)) '(strcase (car b))))))
                (setq fun (eval (list 'lambda '( a b ) (list (if (= "asc" ord) '< '>) '(cdr a) '(cdr b)))))
            )
            (setq lst (vl-sort lst 'fun))
            (cond
	        ;輸出模式excel
	        (   (= "excel" out)   
                    (progn
              	          (princ (AL:T "msg.outputModeExcel"))
                          (GetExcel)
		          ;有標題Heading
		          (if (= "hed" hdm)
			      (progn
			            (setq startcell (getstring (AL:T "prm.nenterTheOutputStartCell")))
				    (if (or (not startcell) (= (strlen startcell) 0))
                                        (setq startcell "A1")
                                    )
				    (setq startcellABC (substr startcell 1 1))
				    (setq startcellABCnum (Alpha2Number startcellABC))
				    (setq startcellABC (Number2Alpha startcellABCnum))
				    (setq startcell123text  (substr startcell 2 999))
				    (setq startcell123  (atoi(substr startcell 2 999)))
				    (setq startcell (strcat startcellABC startcell123text))

				    (setq row startcell123)

				    (if (= tg1 "1") (putcell startcell (AL:TO "out.blockData"))(setq row (- row 1)))
				    (setq row (+ row 1))
				    (putcell (strcat startcellABC (itoa row)) (AL:TO "out.blockName"))
                                    (if (= tg3 "1") (putcell (strcat (Number2Alpha (+ 1 startcellABCnum)) (itoa row)) (AL:TO "out.count")))
                                    (if (= "1" tg3)
                                        (setq lst (mapcar '(lambda ( x ) (list (car x) (itoa (cdr x)))) lst))
                                        (setq lst (mapcar '(lambda ( x ) (list (car x))) lst))
                                    )
                                    (setq row (+ row 1))
                                    (repeat (length lst)
	                                    (setq nlst (car lst))
	                                    (putcell (strcat startcellABC (itoa row)) (car nlst))
	                                    (putcell (strcat (Number2Alpha (+ 1 startcellABCnum)) (itoa row)) (cadr nlst))
                                            (setq lst (cdr lst))
	                                    (setq row (+ row 1))      
			            )
			       )
			      ;無標題
                              (progn
				    (setq startcell (getstring (AL:T "prm.nenterTheOutputStartCell2")))
				    (setq startcellABC (substr startcell 1 1))
				    (setq startcellABCnum (Alpha2Number startcellABC))
				    (setq startcell123text  (substr startcell 2 999))
				    (setq startcell123  (atoi(substr startcell 2 999)))
				    (setq lst (mapcar '(lambda ( x ) (list (car x) (itoa (cdr x)))) lst))
				    (setq row startcell123)
                                    (repeat (length lst)
	                                    (setq nlst (car lst))
	                                    (putcell (strcat startcellABC (itoa row)) (car nlst))
	                                    (putcell (strcat (Number2Alpha (+ 1 startcellABCnum)) (itoa row)) (cadr nlst))
                                            (setq lst (cdr lst))
	                                    (setq row (+ row 1))     
			            )
			       )
                           )                          
                          (princ (AL:T "msg.dataWrittenToExcel"))
                     )
                 )
		;輸出模式com
                (   (= "com" out)
                    (defun prinn ( x ) (princ "\n") (princ x))
                    (prinn (count:padbetween "" "" "=" 60))
                    (if (= "1" tg1)
                        (progn
                            (prinn ed1)
                            (prinn (count:padbetween "" "" "-" 60))
                        )
                    )
                    (prinn (count:padbetween ed3 ed4 " " 55))
                    (prinn (count:padbetween "" "" "-"   60))
                    (if (= "1" tg3)
                        (foreach itm lst
                            (prinn (count:padbetween (car itm) (itoa (cdr itm)) "." 55))
                        )
                        (foreach itm lst (prinn (car itm)))
                    )
                    (prinn (count:padbetween "" "" "=" 60))
                    (textpage)
                )
		;輸出模式table
                (   (= "tab" out)
                    (if (= "1" tg3)
                        (setq lst (mapcar '(lambda ( x ) (list (car x) (itoa (cdr x)))) lst))
                        (setq lst (mapcar '(lambda ( x ) (list (car x))) lst))
                    )
                    (setq hgt
                        (vla-gettextheight
                            (vla-item
                                (vla-item (vla-get-dictionaries (count:acdoc)) "acad_tablestyle")
                                (getvar 'ctablestyle)
                            )
                            acdatarow
                        )
                    )
                    (setq tab
                        (vla-addtable
                            (vlax-get-property (count:acdoc) (if (= 1 (getvar 'cvport)) 'paperspace 'modelspace))
                            (vlax-3D-point (trans ins 1 0))
                            (+ (length lst) 2)
                            (+ 1 (atoi tg2) (atoi tg3))
                            (* 2.5 hgt)
                            (* hgt
                                (max
                                    (apply 'max
                                        (mapcar 'strlen
                                            (append
                                                (if (= "1" tg2) (list ed2))
                                                (if (= "1" tg3) (list ed4))
                                                (cons ed3 (apply 'append lst))
                                            )
                                        )
                                    )
                                    (if (= "1" tg1) (/ (strlen ed1) (+ 1 (atoi tg2) (atoi tg3))) 0)
                                )
                            )
                        )
                    )
                    (if (vlax-property-available-p tab 'regeneratetablesuppressed t)
                        (vla-put-regeneratetablesuppressed tab :vlax-true)
                    )
                    (vla-put-stylename tab (getvar 'ctablestyle))
                    (setq col 0)
                    (mapcar
                       '(lambda ( a b ) (if (= "1" a) (progn (vla-settext tab 1 col b) (setq col (1+ col)))))
                        (list tg2 "1" tg3)
                        (list ed2 ed3 ed4)
                    )
                    (setq row 2)
                    (foreach itm lst
                        (if (= "1" tg2)
                            (count:setblocktablerecord tab row (setq col 0) (car itm))
                            (setq col -1)
                        )
                        (foreach txt itm
                            (vla-settext tab row (setq col (1+ col)) txt)
                        )
                        (setq row (1+ row))
                    )
                    (if (= "1" tg1)
                        (vla-settext tab 0 0 ed1)
                        (vla-deleterows tab 0 1)
                    )
                )
                (   (setenv "LMac\\countdir" (count:fixdir (vl-filename-directory fnm)))
                    (if
                        (
                            (if (= "txt" out)
                                count:writetxt
                                count:writecsv
                            )
                            (append
                                (if (= "1" tg1)
                                    (list (list ed1))
                                )
                                (if (= "1" tg3)
                                    (cons (list ed3 ed4) (mapcar '(lambda ( x ) (list (car x) (itoa (cdr x)))) lst))
                                    (cons (list ed3)     (mapcar '(lambda ( x ) (list (car x))) lst))
                                )
                            )
                            fnm
                        )
                        (princ (strcat "\nBlock data written to " fnm))
                        (count:popup "Unable to Create Output File" 48
                            (princ
                                (strcat
                                    "The program was unable to create the following file:\n\n"
                                    fnm
                                    "\n\nPlease ensure that you have write-permissions for the above directory."
                                )
                            )
                        )
                    )
                )
            )
        )
    )
    (*error* nil)
    (princ)
)

;;c:blockcountsettings---------------------------------------------------;;
(defun c:blkcountsettings() (c:blockcountsettings))
(defun c:blockcountsettings

    (
        /
        *error*
        dch des
        ord out out-fun
        srt
        tg1 tg1-fun tg2 tg2-fun tg3 tg3-fun
        hdm
    )

    (defun *error* ( msg )
        (if (= 'file (type des))
            (close des)
        )
        (if (and (= 'int (type dch))
                 (< 0 dch)
            )
            (unload_dialog dch)
        )
        (if (and (= 'vla-object (type count:wshobject))
                 (not (vlax-object-released-p count:wshobject))
            )
            (progn
                (vlax-release-object count:wshobject)
                (setq count:wshobject nil)
            )
        )
        (if (and msg (not (wcmatch (strcase msg t) "*break,*cancel*,*exit*")))
            (princ (strcat "\nError: " msg))
        )
        (princ)
    )
    (if (not (findfile count:cfgfname))
        (count:writecfg count:cfgfname (mapcar 'cadr count:defaults))
    )
    (count:readcfg count:cfgfname (mapcar 'car count:defaults))
    (foreach sym count:defaults
        (if (not (boundp (car sym))) (apply 'set sym))
    )
    (cond
        (   (not (count:writedcl count:dclfname))
            (count:popup "DCL file could not be written" 48
                (princ
                    (strcat
                        "The DCL file required by this program could not be written to the following location:\n\n"
                        count:dclfname
                        "\n\nPlease ensure that you have write-permissions for the above directory."
                    )
                )
            )
        )
        (   (<= (setq dch (load_dialog count:dclfname)) 0)
            (count:popup "DCL file could not be loaded" 48
                (princ
                    (strcat
                        "The following DCL file required by this program could not be loaded:\n\n"
                        count:dclfname
                        "\n\nPlease verify the integrity of this file."
                    )
                )
            )
        )
        (   (not (new_dialog "dia" dch))
            (count:popup "DCL file contains an error" 48
                (princ
                    (strcat
                        "The program dialog could not be displayed as the following DCL file file contains an error:\n\n"
                        count:dclfname
                        "\n\nPlease verify the integrity of this file."
                    )
                )
            )
        )
        (   t
            (set_tile "dcl"
                (strcat
                    "Count.lsp Version "
                    (vl-string-translate "-" "." count:version)
                    " \\U+00A9 Lee Mac "
                    (menucmd "m=$(edtime,0,yyyy)")
                )
            )
            (if (and (= "tab" out) (not (vlax-method-applicable-p (vla-get-modelspace (count:acdoc)) 'addtable)))
                (progn
                    (mode_tile "tab" 1)
                    (setq out "txt")
                )
            )	 
            (   (setq tg1-fun (lambda ( val ) (mode_tile "ed1" (- 1 (atoi (setq tg1 val)))))) (set_tile "tg1" tg1))
            (action_tile "tg1" "(tg1-fun $value)")

            (   (setq tg2-fun (lambda ( val ) (mode_tile "ed2" (- 1 (atoi (setq tg2 val)))))) (set_tile "tg2" tg2))
            (action_tile "tg2" "(tg2-fun $value)")

            (   (setq tg3-fun (lambda ( val ) (mode_tile "ed4" (- 1 (atoi (setq tg3 val)))))) (set_tile "tg3" tg3))
            (action_tile "tg3" "(tg3-fun $value)")
            (foreach key '("ed1" "ed2" "ed3" "ed4")
                (set_tile key (eval (read key)))
                (action_tile key (strcat "(setq " key " $value)"))
            )
            (set_tile out "1")
            (   (setq out-fun
                    (lambda ( val )
                        (if (= "tab" (setq out val))
                            (if  (= hdm "hed") 
			         (progn
                                    (mode_tile "tg2" 0)
                                    (mode_tile "ed2" (- 1 (atoi tg2)))
				 )
                            )
                            (progn
                                (mode_tile "tg2" 1)
                                (mode_tile "ed2" 1)
                            )
                        )		        
                    )
                )
                out
            )
	 (set_tile hdm "1")
            (   (setq hdm-fun
                    (lambda ( val )
                        (if (= "hed" (setq hdm val))
                            (progn
                                (mode_tile "tg1" 0)
                                (mode_tile "ed1" (- 1 (atoi tg1)))
			        (mode_tile "tg3" 0)
                                (mode_tile "ed4" (- 1 (atoi tg3)))
			        (mode_tile "ed3" 0)
			        (if  (= out "tab") 
			             (progn
                                           (mode_tile "tg2" 0)
                                           (mode_tile "ed2" (- 1 (atoi tg2)))
				     )
                                )
                            )
                            (progn
                                (mode_tile "tg1" 1)
                                (mode_tile "ed1" 1)
			        (mode_tile "tg3" 1)
                                (mode_tile "ed4" 1)
                                (mode_tile "ed3" 1)
			      	(if (= out "tab") (progn (mode_tile "tg2" 1)(mode_tile "ed2" 1)))
                            )
                        )		        
                    )
                )
                hdm
            )
            (foreach key '("tab" "txt" "csv" "com" "excel")
                (action_tile key "(out-fun $key)")
            )
	    (foreach key '("hed" "nhd")
                (action_tile key "(hdm-fun $key)")
            )
            (set_tile srt "1")
            (foreach key '("blk" "qty")
                (action_tile key "(setq srt $key)")
            )
            (set_tile ord "1")
            (foreach key '("asc" "des")
                (action_tile key "(setq ord $key)")
            )
            (if (= 1 (start_dialog))
                (count:writecfg count:cfgfname (mapcar 'eval (mapcar 'car count:defaults)))
            )
        )
    )
    (*error* nil)
    (princ)
)
;;                    End of Supercount.ver1.3.lsp                      ;;
;;----------------------------------------------------------------------;;

;FUNCTION
;;----------------------------------------------------------------------;;
(defun count:popup ( ttl flg msg / err )
    (setq err (vl-catch-all-apply 'vlax-invoke-method (list (count:wsh) 'popup msg 0 ttl flg)))
    (if (null (vl-catch-all-error-p err))
        err
    )
)
 
;;----------------------------------------------------------------------;;
(defun count:wsh nil
    (cond (count:wshobject) ((setq count:wshobject (vlax-create-object "wscript.shell"))))
)

;;----------------------------------------------------------------------;;
(defun count:tostring ( arg / dim )
    (cond
        (   (= 'int (type arg))
            (itoa arg)
        )
        (   (= 'real (type arg))
            (setq dim (getvar 'dimzin))
            (setvar 'dimzin 8)
            (setq arg (rtos arg 2 15))
            (setvar 'dimzin dim)
            arg
        )
        (   (vl-prin1-to-string arg))
    )
)
 
;;----------------------------------------------------------------------;;
(defun count:writecfg ( cfg lst / des )
    (if (setq des (open cfg "w"));使用 open 函式以寫入模式（"w"）打開配置檔案 cfg
        (progn
;count:tostring將 lst 清單中的每個項目轉換成字串,並write-line到配置檔案 cfg 中。
            (foreach itm lst (write-line (count:tostring itm) des))
            (setq des (close des)); 關閉檔案描述器
            t
        )
    )
)

;;----------------------------------------------------------------------;;
(defun count:readcfg ( cfg lst / des itm )
    (if
        (and
            (setq cfg (findfile cfg))
            (setq des (open cfg "r"))
        )
        (progn
            (foreach sym lst
                (if (setq itm (read-line des))
                    (set  sym (read itm))
                )
            )
            (setq des (close des))
            t
        )
    )
)

;;setting的關鍵----------------------------------------------------------------------;;
(defun count:writedcl ( dcl / des )
    (cond
        (   (findfile dcl))
        (   (setq des (open dcl "w"))
            (foreach itm
               '(
                    "//--------------------=={ Count Dialog Definition }==-------------------//"
                    "//                                                                      //"
                    "//  Dialog definition file for use in conjunction with Count.lsp        //"
                    "//----------------------------------------------------------------------//"
                    "//  Author:  Lee Mac, Copyright ?2014  -  www.lee-mac.com              //"
                    "//----------------------------------------------------------------------//"
                    ""
                    "b15 : edit_box"
                    "{"
                    "    edit_width = 16;"
                    "    edit_limit = 1024;"
                    "    fixed_width = true;"
                    "    alignment = centered;"
                    "    horizontal_margin = none;"
                    "    vertical_margin = none;"
                    "}"
                    "b30 : edit_box"
                    "{"
                    "    edit_width = 52;"
                    "    edit_limit = 1024;"
                    "    fixed_width = true;"
                    "    alignment = centered;"
                    "    horizontal_margin = none;"
                    "    vertical_margin = none;"
                    "}"
                    "tog : toggle"
                    "{"
                    "    vertical_margin = none;"
                    "    horizontal_margin = 0.2;"
                    "}"
                    "rwo : row"
                    "{"
                    "    fixed_width = true;"
                    "    alignment = centered;"
                    "}"
                    "rrw : radio_row"
                    "{"
                    "    fixed_width = true;"
                    "    alignment = centered;"
                    "}"
                    "dia : dialog"
                    "{"
                    "    key = \"dcl\";"
                    "    spacer_1;"
                    "    : boxed_column"
                    "    {"
                    "        label = \"Output\";"
                    "        : rrw"
                    "        {"
		    "            : radio_button { key = \"tab\"; label = \"Table\"; }"
                    "            : radio_button { key = \"txt\"; label = \"Text File\"; }"
                    "            : radio_button { key = \"csv\"; label = \"CSV File\"; }"
                    "            : radio_button { key = \"com\"; label = \"Command line\"; }"
                    "            : radio_button { key = \"excel\"; label = \"Excel\"; }"
                    "        }"
                    "        spacer;"
                    "    }"
                    "    : boxed_column"
                    "    {"
                    "        label = \"Headings\";"
	            "	     :rrw"
                    "        {"
		    "            : radio_button { key = \"hed\"; label = \"Headings\"; }"
		    "            : radio_button { key = \"nhd\"; label = \"None headings\"; }"
		    "        }"
                    "        spacer_1;"
                    "        : rwo"
                    "        {"
                    "            : tog { key = \"tg1\"; }"
                    "            : b30 { key = \"ed1\"; }"
                    "            : spacer"
                    "            {"
                    "                fixed_width = true;"
                    "                vertical_margin = none;"
                    "                width = 2.5;"
                    "            }"
                    "        }"
                    "        : rwo"
                    "        {"
                    "            spacer;"
                    "            : tog { key = \"tg2\"; }"
                    "            : b15 { key = \"ed2\"; }"
                    "            : b15 { key = \"ed3\"; }"
                    "            : b15 { key = \"ed4\"; }"
                    "            : tog { key = \"tg3\"; }"
                    "            spacer;"
                    "        }"
                    "        spacer_1;"
                    "    }"
                    "    : row"
                    "    {"
                    "        : boxed_column"
                    "        {"
                    "            label = \"Sort By\";"
                    "            : rrw"
                    "            {"
                    "                : radio_button { key = \"blk\"; label = \"Block Name\"; }"
                    "                : radio_button { key = \"qty\"; label = \"Quantity\"; }"
                    "            }"
                    "            spacer;"
                    "        }"
                    "        : boxed_column"
                    "        {"
                    "            label = \"Sort Order\";"
                    "            : rrw"
                    "            {"
                    "                : radio_button { key = \"asc\"; label = \"Ascending\"; }"
                    "                : radio_button { key = \"des\"; label = \"Descending\"; }"
                    "            }"
                    "            spacer;"
                    "        }"
                    "    }"
                    "    spacer_1; ok_cancel;"
                    "}"
                    ""
                    "//----------------------------------------------------------------------//"
                    "//                             End of File                              //"
                    "//----------------------------------------------------------------------//"
                )
                (write-line itm des)
            )
            (setq des (close des))
            (while (not (findfile dcl))) ;; for slow HDDs
            dcl
        )
    )
)
;;----------------------------------------------------------------------;;
(defun count:writecsv ( lst csv / des sep )
    (if (setq des (open csv "w"))
        (progn
            (setq sep (cond ((vl-registry-read "HKEY_CURRENT_USER\\Control Panel\\International" "sList")) (",")))
            (foreach row lst (write-line (count:lst->csv row sep) des))
            (close des)
            t
        )
    )
)
 
;;----------------------------------------------------------------------;; 
(defun count:lst->csv ( lst sep )
    (if (cdr lst)
        (strcat (count:csv-addquotes (car lst) sep) sep (count:lst->csv (cdr lst) sep))
        (count:csv-addquotes (car lst) sep)
    )
)

;;----------------------------------------------------------------------;; 
(defun count:csv-addquotes ( str sep / pos )
    (cond
        (   (wcmatch str (strcat "*[`" sep "\"]*"))
            (setq pos 0)    
            (while (setq pos (vl-string-position 34 str pos))
                (setq str (vl-string-subst "\"\"" "\"" str pos)
                      pos (+ pos 2)
                )
            )
            (strcat "\"" str "\"")
        )
        (   str   )
    )
)
 
;;----------------------------------------------------------------------;;
(defun count:writetxt ( lst txt / des )
    (if (setq des (open txt "w"))
        (progn
            (foreach itm lst (write-line (count:lst->str itm "\t") des))
            (close des)
            t
        )
    )
)
 
;;----------------------------------------------------------------------;; 
(defun count:lst->str ( lst del )
    (if (cdr lst)
        (strcat (car lst) del (count:lst->str (cdr lst) del))
        (car lst)
    )
)

;;----------------------------------------------------------------------;;
(defun count:padbetween ( s1 s2 ch ln )
    (
        (lambda ( a b c )
            (repeat (- ln (length b) (length c)) (setq c (cons a c)))
            (vl-list->string (append b c))
        )
        (ascii ch)
        (vl-string->list s1)
        (vl-string->list s2)
    )
)

;;----------------------------------------------------------------------;;
(defun count:setblocktablerecord ( obj row col blk )
    (eval
        (list 'defun 'count:setblocktablerecord '( obj row col blk )
            (cons
                (if (vlax-method-applicable-p obj 'setblocktablerecordid32)
                    'vla-setblocktablerecordid32
                    'vla-setblocktablerecordid
                )
                (list
                    'obj 'row 'col
                    (list 'count:objectid (list 'vla-item (vla-get-blocks (count:acdoc)) 'blk))
                    ':vlax-true
                )
            )
        )
    )
    (count:setblocktablerecord obj row col blk)
)

;;----------------------------------------------------------------------;;
(defun count:objectid ( obj )
    (eval
        (list 'defun 'count:objectid '( obj )
            (cond
                (   (not (wcmatch (getenv "PROCESSOR_ARCHITECTURE") "*64*"))
                   '(vla-get-objectid obj)
                )
                (   (= 'subr (type vla-get-objectid32))
                   '(vla-get-objectid32 obj)
                )
                (   (list 'vla-getobjectidstring (vla-get-utility (count:acdoc)) 'obj ':vlax-false))
            )
        )
    )
    (count:objectid obj)
)

;;----------------------------------------------------------------------;;
(defun count:assoc++ ( key lst / itm )
    (if (setq itm (assoc key lst))
        (subst (cons key (1+ (cdr itm))) itm lst)
        (cons  (cons key 1) lst)
    )
)

;;----------------------------------------------------------------------;;
(defun count:effectivename ( ent / blk rep )
    (if (wcmatch (setq blk (cdr (assoc 2 (entget ent)))) "`**")
        (if
            (and
                (setq rep
                    (cdadr
                        (assoc -3
                            (entget
                                (cdr
                                    (assoc 330
                                        (entget
                                            (tblobjname "block" blk)
                                        )
                                    )
                                )
                               '("AcDbBlockRepBTag")
                            )
                        )
                    )
                )
                (setq rep (handent (cdr (assoc 1005 rep))))
            )
            (setq blk (cdr (assoc 2 (entget rep))))
        )
    )
    blk
)

;;----------------------------------------------------------------------;;
(defun count:startundo ( doc )
    (count:endundo doc)
    (vla-startundomark doc)
)

;;----------------------------------------------------------------------;;
(defun count:endundo ( doc )
    (while (= 8 (logand 8 (getvar 'undoctl)))
        (vla-endundomark doc)
    )
)

;;----------------------------------------------------------------------;;
(defun count:acdoc nil
    (eval (list 'defun 'count:acdoc 'nil (vla-get-activedocument (vlax-get-acad-object))))
    (count:acdoc)
)


;----------------------------------------------------------------------------------------------------------------------
;                                                                                                                     ;
;FUNCTION ABOUT PUT TO EXCEL ------------------------------------------------------------------------------------------
;                                                                                                                     ;
;----------------------------------------------------------------------------------------------------------------------

;OpenNewExcel----------------------------------------------------------------------------------------------------------;;
;(創建一個新的 Excel 。)
(defun OpenNewExcel ()
      (setq myxl (vlax-get-or-create-object "excel.Application"))
      (vlax-invoke-method (vlax-get-property myXL 'WorkBooks) 'Add);這行程式碼在 Excel 中創建一個新的sheet。
      (vla-put-visible myXL :vlax-true)
      (princ (AL:T "msg.newExcelCreated"))
      (princ)
)

;GetExcel------------------------------------------------------------------------------------------------------------
;(用於取得 Excel 應用程式，如果 Excel 尚未打開，則會創建一個新的 Excel 。)
(defun GetExcel ( /  )
  (if (= (setq myxl (vlax-get-object "Excel.Application") ) nil)
    (OpenNewExcel)
  )
  (setq workbooks (vlax-get-property myxl 'ActiveWorkbook))
   ; 如果有多個活頁簿，這裡的索引可能需要調整
  (if (setq fileName (vlax-get-property workbooks 'FullName)) (setq fileName fileName) (setq filename "unknown") )
  (princ (AL:T "msg.excelObtained"))(princ fileName)
  ;excel visiable(可見或背景運行)
  (vla-put-visible myXL :vlax-true)
  ;excel screenupdating(顯示更新畫面)
  (vlax-put-property myxl 'ScreenUpdating :vlax-true)
  ;excel display alerts(出現警告或提示時顯示彈出視窗)
  (vlax-put-property myXL 'DisplayAlerts :vlax-true)  
  (princ)
)

;;putcell----------------------------------------------------------------------;;
;用於將資料放置到 Excel 的指定儲存格中。
;使用前需先使用(AH:opennew)取得Excel

(defun putcell (cellname val1 / ) 
;使用方式ex:(putcell "A1" "a123") *cellname及val1需為文字
  (setq myRange (vlax-get-property  (vlax-get-property myxl "ActiveSheet") "Range" cellname))
  (vlax-put-property myRange 'Value2 val1);myRange=設定對象，'Value2=設定的儲存格的值，val1=設定新值 
)

;-putcells-
(defun putcells (cellname2 val2 / )
;使用方式ex:(putcells "A1" '(("A1" "B1" "C1")("A2" "B2" "第三列第二排" "D2" "E2")("第一列第三排" "32"))) *清單內容需為文字 
        (setq times (length val2))
        (repeat times
	  (progn
	       (setq rowval (car val2))
	       (setq newcell cellname2)
	       (setq times2 (length rowval))	    
	       (repeat times2
	              (progn
		            (setq newval (car rowval))
		            (putcell newcell newval)
		            (setq rowval (cdr rowval))
	            	    (setq newcell (NextColumn newcell))
	              )
	       )	       
	       (setq val2 (cdr val2))
	       (setq cellname2 (NextRow cellname2))
	    )
	 )
  )
;-getcell-
(defun getcell(cellname / myRange cellValue)
  (setq myRange (vlax-get-property (vlax-get-property myxl "ActiveSheet") "Range" cellname))
  (setq cellValue (vlax-get-property myRange 'Value2))
  (setq cellValue (vlax-variant-value cellValue)) 
  cellValue ; 返回字串
)
	
;以下為換排換列相關功能----------------------------------------------
;- first-digit -
(defun first-digit (cellname) ;ex:(first-digit "ASSSSSSSS13") = 10
  (setq ABCLength '1)
  (setq 123Length '0)
  (repeat (strlen cellname)
          (setq char (substr cellname ABCLength '1))
          (if (member char '("0" "1" "2" "3" "4" "5" "6" "7" "8" "9"))
              (setq 123Length (1+ 123Length) )
              (setq ABCLength (1+ ABCLength) )
         )
   )
  ABCLength
)
;-NextColumn-
(defun NextColumn (OriginCellName  / );ex:(NextColumn "C3") = "D3" ,(NextColumn "AB34") = "AC34" 
       (setq OriginCellNameABCText (substr OriginCellName '1 (- (first-digit OriginCellName) '1))) 
       (setq CellNameABCText (Number2Alpha (1+ (Alpha2Number OriginCellNameABCText))))	      
       (setq CellName123Text (substr OriginCellName (first-digit OriginCellName) '99))
       (setq NextColumnCellName(strcat CellNameABCText CellName123Text))
       (setq OriginCellName NextColumnCellName)
)
;-NextRow-
(defun NextRow (OriginCellName / );ex:(NextRow "S2") = "S3"
       (setq CellNameABCText (substr OriginCellName '1 (- (first-digit OriginCellName) '1)))
       (setq CellName123Text (itoa (setq CellName123 (1+ (setq OriginCellName123 (atoi (setq OriginCellName123Text (substr OriginCellName (first-digit OriginCellName) '99))))))))
       (setq NextRowCellName(strcat CellNameABCText CellName123Text))
       (setq OriginCellName NextRowCellName)
)
;-NextColumns-
(defun NextColumns (OriginCellName num / );ex:(NextColumns "C3" 1) = "D3" ,(NextColumns "AB34" 2) = "AD34" 
       (setq OriginCellNameABCText (substr OriginCellName '1 (- (first-digit OriginCellName) '1))) 
       (setq CellNameABCText (Number2Alpha (+ (Alpha2Number OriginCellNameABCText) num)))	      
       (setq CellName123Text (substr OriginCellName (first-digit OriginCellName) '99))
       (setq NextColumnsCellName(strcat CellNameABCText CellName123Text))
       (setq OriginCellName NextColumnsCellName)
)
;-NextRows-
(defun NextRows (OriginCellName num / );ex:(NextRows "S2" 5) = "S7"
       (setq CellNameABCText (substr OriginCellName '1 (- (first-digit OriginCellName) '1)))
       (setq CellName123Text (itoa (setq CellName123 (+ (setq OriginCellName123 (atoi (setq OriginCellName123Text (substr OriginCellName (first-digit OriginCellName) '99)) ))num))))
       (setq NextRowsCellName(strcat CellNameABCText CellName123Text))
       (setq OriginCellName NextRowsCellName)
)
;-PreviousColumn-
(defun PreviousColumn (OriginCellName  / );ex:(PreviousColumn "C3") = "B3" ,(PreviousColumn "AB34") = "AA34" 
       (setq OriginCellNameABCText (substr OriginCellName '1 (- (first-digit OriginCellName) '1))) 
       (setq CellNameABCText (Number2Alpha (1- (Alpha2Number OriginCellNameABCText))))	      
       (setq CellName123Text (substr OriginCellName (first-digit OriginCellName) '99))
       (setq PreviousColumnCellName(strcat CellNameABCText CellName123Text))
       (setq OriginCellName PreviousColumnCellName)
)
;-PreviousRow-
(defun PreviousRow (OriginCellName / );ex:(PreviousRow "S2") = "S1"
       (setq CellNameABCText (substr OriginCellName '1 (- (first-digit OriginCellName) '1)))
       (setq CellName123Text (itoa (setq CellName123 (1- (setq OriginCellName123 (atoi (setq OriginCellName123Text (substr OriginCellName (first-digit OriginCellName) '99))))))))
       (setq PreviousRowCellName(strcat CellNameABCText CellName123Text))
       (setq OriginCellName PreviousRowCellName)
)
;-PreviousColumns-
(defun PreviousColumns (OriginCellName num / );ex:(PreviousColumns "C3" 2) = "A3" ,(PreviousColumns "AB34" 2) = "Z34" 
       (setq OriginCellNameABCText (substr OriginCellName '1 (- (first-digit OriginCellName) '1))) 
       (setq CellNameABCText (Number2Alpha (- (Alpha2Number OriginCellNameABCText) num)))	      
       (setq CellName123Text (substr OriginCellName (first-digit OriginCellName) '99))
       (setq PreviousColumnsCellName(strcat CellNameABCText CellName123Text))
       (setq OriginCellName PreviousColumnsCellName)
)
;-PreviousRows-
(defun PreviousRows (OriginCellName num / );ex:(PreviousRows "S5" 3) = "S2"
       (setq CellNameABCText (substr OriginCellName '1 (- (first-digit OriginCellName) '1)))
       (setq CellName123Text (itoa (setq CellName123 (- (setq OriginCellName123 (atoi (setq OriginCellName123Text (substr OriginCellName (first-digit OriginCellName) '99)) ))num))))
       (setq PreviousRowsCellName(strcat CellNameABCText CellName123Text))
       (setq OriginCellName PreviousRowsCellName)
)
;以下為cellname換列相關功能----------------------------------------------
;-c:ResetCellName-
(defun c:resetcellname()
       (setq newcellname (getstring "\nEnter a Cellname<B2>: "))
       (if (= newcellname "")
           (setq newcellname "B2")
       )
       (savesetting "function" "putcell" "cellname" newcellname)
  (princ "\nnow cellname reset to " )(princ newcellname)
  (princ)
)  
;c:getcellname
(defun c:getcellname ()
     (princ "\nNow cellname is ")(princ (getsetting "function" "putcell" "cellname" "nil"))
     (princ)
)
;savecellname
(defun savecellname(cellname)
  (savesetting "function" "putcell" "cellname" cellname)
)
;getcellname
(defun getcellname (/ cellname)
  (setq cellname (getsetting "function" "putcell" "cellname" "A1"))
cellname
)
(defun get-active-cell () (getcell(get-active-cellname)))
(defun get-active-cellname ()
      (setq now-excel-active-cellname (vlax-get-property (vlax-get-property myxl "ActiveCell") "Address" '0 '0 '1 '0 '0))
)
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

(defun SetActiveCellAs (cellname / ac);(setq cellname "B2")(SetActiveCellAs "B2")
  (setq ac (get-active-cellname))
  (setq ac-alpha(Alpha2Number(substr ac 1 (- (first-digit ac) 1))))
  (setq ac-number (atoi(substr ac (first-digit ac) 999)))
  (setq cellname-alpha(Alpha2Number(substr cellname 1 (- (first-digit cellname) 1))))
  (setq cellname-number (atoi(substr cellname (first-digit cellname) 999)))
  (if (> ac-alpha cellname-alpha)
      (repeat (- ac-alpha cellname-alpha) (ActiveCellLeft))
      (repeat (- cellname-alpha ac-alpha) (ActiveCellRight))
  )
  (if (> ac-number cellname-number)
      (repeat (- ac-number cellname-number) (ActiveCellUp))
      (repeat (- cellname-number ac-number) (ActiveCellDown))
  )
)
  
;(get-active-cellname)
;(ActiveCellRight)
;(ActiveCellLeft)
;(ActiveCellUp)
;(ActiveCellDown)
;(GetActiveCell '0 '0 "Text") return type always String
;(GetActiveCell '0 '0 "Value") return type depend on Cell value.
;(SetActiveCell '0 '0 "123.456") input shall be string, ex. "123.456", only.
;數字英文轉換函數----------------------------------------------------------------------
;;Number2Alpha-----------------------------------------------------------------------;;
(defun Number2Alpha (Num# / Val#);ex:(Number2Alpha 200123456) = "PUXDOZ"
  (if (< Num# 27)
      (chr (+ 64 Num#))
      (if (= 0 (setq Val# (rem Num# 26)))
            (strcat (Number2Alpha (1- (/ Num# 26))) "Z")
            (strcat (Number2Alpha (/ Num# 26)) (chr (+ 64 Val#)))
      )
   )
)

;;Alpha2Number-----------------------------------------------------------------------;;
(defun Alpha2Number (letter );ex: (Alpha2Number "PUXDOZ" ) = 200123456
  (setq letter (strcase letter)); 將字母轉換成大寫
  (setq power (- (strlen letter) 1))
  (setq int 0)
  (setq totalint 0)
	(setq ABClist(vl-string->list letter))
	(repeat (length ABClist)
	  (setq alp (- (car ABClist) 64))
	  (setq int (* alp (expt 26 power)))
	  (setq ABClist (cdr ABClist))
	  (setq totalint (+ totalint int))
	  (setq power (- power 1))
	)
    (setq an totalint)
)

;----------------------------------------------------------------------------------------------------------------------
;FUNCTION ABOUT PUT TO EXCEL --- END ----------------------------------------------------------------------------------
;----------------------------------------------------------------------------------------------------------------------

(vl-load-com)
(princ  "\nSupertool is ready.")
(princ)

;;                             End                                      ;;
;;----------------------------------------------------------------------;;











;;                           -supertool by Sharon-                         ;;
;;-------------------------------------------------------------------------;;
;;指令 newucs :將圖框轉正。
;;指令 hblock :將模型內建立的圖框選取後以兩個為一組按照順序生成配置。
;;--------------------------------------------------------------------------;;

;;步驟一 繪製好長寬為 140.2*56.4的框框並依序將圖面排入框框內(框框中的內容為顯示在圖框內的範圖)
;;步驟二 輸入newucs指令並點選想轉正之圖框
;;步驟三 於配置一中手動設置好圖面排版第一頁
;;步驟四 輸入hblock指令
;;步驟五 選取模型中第一個圖框
;;步驟六 所有配置及視埠生成完成
;;以下為code編碼

;;--------------------------------------------------------------------------;;
(defun ListPolylineVertices(ent)
  (setq entdata (entget ent))
  (setq pts '())
  (while (setq pt (assoc '10 entdata))
	  (setq entdata (cdr (member pt entdata)))
  	(setq pts (append pts (list (cdr pt))))
  )
  pts
)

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

(defun getFrameSize(blkName)
(setq ent (cdr (assoc '-2 (tblsearch "BLOCK" blkName))))
(while ent
  (if (= (cdr (assoc '0 (entget ent))) "LWPOLYLINE")
    (progn (setq plEnt ent) (setq ent 'nil))
    (setq ent (entnext ent)))
)

(setq pts (ListPolylineVertices plEnt))
(BoundingBoxofPts pts))

;(getFrameSize "圖框")

(defun C:newucs()
  (setq a1 (entsel "select a block: "))    ;選取圖塊
  (setq ss (entget (car a1)))            ;取得選取圖塊的詳細資料
  (setq block (assoc '2 ss))             ;取得選定圖塊的名稱
  (setq Framesize (getFrameSize (cdr block)))
  (command "ucs" "ob" a1 "plan" "" "ZOOM" "W" '(0 0) Framesize) ;將圖框轉正
)

(defun C:newucs2()
  (setq a1 (entsel "select a block: "))    ;選取圖塊
  (setq ss (entget (car a1)))            ;取得選取圖塊的詳細資料
  (setq block (assoc '2 ss))             ;取得選定圖塊的名稱
  (setq Framesize (getFrameSize (cdr block)))
  (command "ucs" "ob" a1 "plan" "" "ZOOM" "W" '(0 0) Framesize) ;將圖框轉正
)
;;----------------------------------------------------------------------;;

(defun C:hblock()                           ;指令名稱為hblock
     (setq a1 (entsel "select a block: "))    ;選取圖塊
     (setq ss (entget (car a1)))            ;取得選取圖塊的詳細資料
     (setq block (assoc '2 ss))             ;取得選定圖塊的名稱
     (setq Framesize (getFrameSize (cdr block)))
     (setq bssget (ssget "X" (list block))) ;使用篩選條件進行選擇建立選集
     (setq snum 0)                          ;設snum為0
     (setq flag '1)                         ;設變數為1時
     (setq anum (sslength bssget))  
      (repeat '5 ;(sslength bssget)
          (setq blocknum (strcat "M"(format (1+ (/ snum 2))"000"))) ;編號順序(一配置內排列兩個圖框為一視埠)
          (if (= flag 1)                                               ;如果變數為1時
              (progn                                                         ;將以下編碼囊括在內
                (command "layout" "c" "" blocknum "layout" "s" blocknum)  ;複製配置 並設定為blocknum
                (command "mspace")                                        ;再配置中跳入視埠畫面
                (setvar 'cvport '2)                                       ;將系統變量的值設為2
                (command "ucs" "ob" (ssname bssget (- anum snum '1)) "plan" "" "ZOOM" "W" '(0 0) Framesize "pspace")  ;cvport '循環選取
                (setq flag '0)                                            ;設變數為0時
              )
              (progn                                                         ;將以下編碼囊括在內
		            (command "mspace")
                (setvar 'cvport '3)                                       ;將系統變量的值設為3
                (command "ucs" "ob" (ssname bssget (- anum snum '1)) "plan" "" "ZOOM" "W" '(0 0) Framesize "pspace")  ;cvport '3 循環
                (setq flag '1)                                            ;將此動作再設定回1
              )
          )
          (setq snum (1+ snum))                                     ;配置名稱中的數字皆往上加一
      )
)

(defun C:hblock1()                           ;指令名稱為hblock
     (setq a1 (entsel "select a block: "))    ;選取圖塊
     (setq ss (entget (car a1)))            ;取得選取圖塊的詳細資料
     (setq block (assoc '2 ss))             ;取得選定圖塊的名稱
     (setq Framesize (getFrameSize (cdr block)))
     (setq bssget (ssget "X" (list block))) ;使用篩選條件進行選擇建立選集
     (setq snum 0)                          ;設snum為0
     (setq flag '1)                         ;設變數為1時
     (setq anum (sslength bssget))  
      (repeat (sslength bssget)
          (setq blocknum (strcat "M"(format snum "000"))) ;編號順序(一配置內排列兩個圖框為一視埠)
                (command "layout" "c" "" blocknum "layout" "s" blocknum)  ;複製配置 並設定為blocknum
                (command "mspace")                                        ;再配置中跳入視埠畫面
                ;(setvar 'cvport '2)                                       ;將系統變量的值設為2
                (command "ucs" "ob" (ssname bssget (- anum snum '1)) "plan" "" "ZOOM" "W" '(0 0) Framesize "pspace")  ;cvport '循環選取
                (setq flag '0)                                            ;設變數為0時
          
          (setq snum (1+ snum))                                     ;配置名稱中的數字皆往上加一
      )
)

;; Set Attribute Values  -  Lee Mac
;; Sets the block attributes whose tags are found in the supplied
;; assocation list to their associated values.
;; Arguments:
;; blk - [ent] Block (Insert) Entity Name
;; lst - [lst] Association list of ((<TAG> . <Value>) ... )
;; Returns: nil


(defun c:RenView() ;Rename the VIEWNAME
     (setq a1 (entsel "select a block"))    ;選取圖塊
     (setq ss (entget (car a1)))            ;取得選取圖塊的詳細資料
     (setq block (assoc '2 ss))             ;取得選定圖塊的名稱
  (setq ss (ssget "X" (list block)))
  (setq i 0)
  (setq tv (1- (sslength ss)))
  (repeat (sslength ss)
    (LM:SetAttributeValues (ssname ss (- tv i)) (list (cons "VIEWNAME" (strcat "X" (format (1+ i) "000")))))
    (setq i (1+ i))
  )
     (setq snum (1+ snum))                                     ;配置名稱中的數字皆往上加一
)




;;                                 End                                  ;;
;;----------------------------------------------------------------------;;









;  使用說明     ;
; 1.輸入指令:MkRL
; 2.依關鍵字選取設定標註內容，標註型式順序為"軌道代號" "編號" = 線段長度 "單位"     ;
; 3.設定完成後，直接點選要標註的線段                          ;
; 4.選取線段後， 再選取標註所要放置的位置，程式自動將設定過的標註型式及選取線段長度標示上去 ;
;  !!注意事項!!     ;
; 1.各標註參數皆有預設值，使用者也可依自行需求做更改                                ;
; 2.使用者可自行建立標註樣式，但標註文字部分必須為圖塊，且文字部分必須為屬性標籤       ;
; 3.預設圖塊的圖塊單位為公尺，且為動態圖塊，將會自動平行於線型方向                   ;


(defun C:MKRL() (c:MarkRailLen));MarkRailLen指令縮寫
(defun c:MarkRailLen (/ option);設定drawMarkRailLen參數，圖塊一定要是動態圖塊，只要是pline都可以標記長度
  (setq nextA t)
  
  (while   (equal nextA t)

  (initget 128 "U R M Y N X B G") ; 初始化選項字串
  (setq option  (entsel(strcat
                   (AL:T "txt.selectASettingRRail")))) ; 請求用戶輸入選項
       
     
     (cond

      ((equal option "U") (setq unit (getstring (AL:T "prm.enterTheUnit")))
       (setq unit (saveSetting "AlignmentTools" "raillengthData" "unit" unit)));savesetting覆蓋預設
      ((equal option "R") (setq railname (getstring (AL:T "prm.enterAName")))
       (setq railname (saveSetting "AlignmentTools" "raillengthData" "railname" railname)))
      ((equal option "M") (setq number (getstring (AL:T "prm.enterTheStartingNumber")))
       (setq number (saveSetting "AlignmentTools" "raillengthData" "number" number)))
      ((equal option "X") (quit)) ; 輸入x結束迴圈
      ((equal option "Y") (setq count "Y")(princ (AL:T "msg.numberingIncrements"))
       (setq count (saveSetting "AlignmentTools" "raillengthData" "count" count)))
      ((equal option "N") (setq count "N")(princ (AL:T "msg.numberingDoesNotIncrement"))
       (setq count (saveSetting "AlignmentTools" "raillengthData" "count" count)))
      ((equal option "B") (setq block (getstring (AL:T "prm.enterTheBlockName")));圖塊插入
       (setq block (saveSetting "AlignmentTools" "raillengthData" "block" block)))
      ((equal option "G") (setq nextA abc ))

      ((equal option nil)(princ (AL:T "msg.selectionError"))(c:MarkRailLen))
       (t (drawMarkRailLen))
     )
     )
  
)
  







(defun drawMarkRailLen();;polyline-length and mark,可利用指令MarkRailLen呼叫
  (setq oldm (getvar 'attdia))
  (setvar "attdia" 0)
  (command "_.-INSERT"  (strcat (AL:Root) "\\Blocks\\LengthMarkBlock.dwg") 1 1 "" "" "1" "erase" (entlast) "");從外部插入參考圖塊
  (setvar "attdia" oldm)
  (vl-load-com)


  (setq railname (getSetting "AlignmentTools" "raillengthData" "railname" "TK"));設定預設值
  (setq number (getSetting "AlignmentTools" "raillengthData" "number" "001"))
  (setq count (getSetting "AlignmentTools" "raillengthData" "count" "N"))
  (setq unit (getSetting "AlignmentTools" "raillengthData" "unit" "m"))
  (setq block (getSetting "AlignmentTools" "raillengthData" "block" "\U+6A19\U+793A\U+8ECC\U+689D\U+9577\U+5EA6"));預設圖塊單位為公尺
(cond
  ((equal count "N")
   

   (if (and option (setq option (vlax-ename->vla-object (car option))))

    (progn
      (setq len (vla-get-length option))
    )
  )
  (setq len1 (rtos len 2 3 ));取小數點三位

  	
    (setq number (getSetting "AlignmentTools" "raillengthData" "number" "001"))
    (setq newStr (strcat railname  "=" len1 unit ));加單位
    
    
    (setq oldm (getvar 'attdia));儲存原本屬設定
  (setq oldm1 (getvar 'osmode))
  (setvar "attdia" 0);切換屬性輸入
  (setvar "osmode" '0) ; 關閉物件鎖點 
  (command "insert"  block pause "" "" "" newStr )
  (setvar "attdia" oldm);恢復原本屬性設定
  (setvar "osmode" oldm1)
  (c:MarkRailLen)
   
  
)

  ((equal count "Y")
   
  (if (and option (setq option (vlax-ename->vla-object (car option))))
    (progn
      (setq len (vla-get-length option))
    )
  )
  (setq len1 (rtos len 2 3 ));取小數點三位
        
    (setq number (getSetting "AlignmentTools" "raillengthData" "number" "001"))
    (setq newStr (strcat railname number "=" len1 unit ));加單位
   
    (setq xstr (itoa (1+ (atoi number))));將字元轉換成數字
        (while (< (strlen xstr) (strlen number))
        (setq xstr (strcat "0" xstr)));使數字可以遞增，並補0
    (setq number xstr)
    (saveSetting "AlignmentTools" "raillengthData" "number" number)
    (setq oldm (getvar 'attdia));儲存原本屬設定
  (setq oldm1 (getvar 'osmode))
  (setvar "attdia" 0);切換屬性輸入
  (setvar "osmode" '0) ; 關閉物件鎖點 
  (command "insert"  block pause "" "" "" newStr )
  (setvar "attdia" oldm);恢復原本屬性設定
  (setvar "osmode" oldm1)
  (c:MarkRailLen)


)
  
)

)

;########################################################################################################################
;Following Code by Jack 
;FST Slab cross section generator @ 2D XY plane.
;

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
;(replaceAt '1 6 cfglst)
;(replaceAt '1 7 cfglst)


;Inverse Sine Arcsin(X) = Atn(X / Sqr(-X * X + 1)) 
;
(defun arcsin (sn)
  (cond
    ((> (abs sn) 1.0) (prompt " Arc-sine error."))
    ((equal (abs sn) 1.0 0.000000001)
       (* sn (/ pi 2)))
    ((zerop sn)
       0.0)
    (t
       (atan (/ sn (sqrt (- 1 (* sn sn))))))))

(defun r2d(rad) ;radians 轉 degrees 弳度轉角度
  (* (/ rad pi) 180.0))

(defun d2r(deg) ;degrees 轉 radians 角度轉弳度
  (* (/ deg 180) pi))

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

(defun Bgnpt(ent)
  (trans (cdr (assoc '10 (entget ent))) '0 '1)
  )

(defun Endpt(ent)
  (trans (cdr (assoc '10 (reverse (entget ent)))) '0 '1)
)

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
    (prompt "\nError: Invalid input.")
  )
  prjPoint
)

;middle point
(defun midPoint(pt1 pt2)
  (mapcar '(lambda (x y) (/ (+ x y) 2.0)) pt1 pt2)
)



;(vl-load-com)
;(setq pt (getpoint "\nEnter the point to project: "))
;(setq line (car (entsel "\nSelect the line entity: ")))
;(ProjectionPoint pt line)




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

  	;(if bYQL (command "chamfer" pt1-1 ptL1))
  	;(if bYQR (command "chamfer" pt1-1 ptR1))
  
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
  (setq pt (getpoint "Enter the point near the Track centerline: "))
  ;(setq pt '(281708.0 2.76426e+06 0.0)) ;For debug
  (setq p (car (getpw pt)))
  (setq wp (getpoint "Work point: "))
  ;(setq wp '(281737.0 2.76424e+06 0.0)) ;For debug 
  (setq offset (/ (getH p) 1000.0)) ;override the given offset.
(GetFSTCrossSection1 slab slabChk CFL Track Tunnel offset wwLR 3rdLR p wp)
)

;(GetFSTEdges "FSTSlabTR-258" "FSTSlabTR-338" "TR-700FL" "3RLeftTrack" "FSTInvertTR-700" '-0.060 '-1 '1)
(defun GetFSTEdges(slab slabChk CFL Track Tunnel offset wwLR 3rdLR)
  ;initial the edge points list
  (setq Lplinepts 'nil Rplinepts 'nil)
  
  (setq pt (getpoint "Enter the strat point near the Track centerline: "))
  (setq p1 (car (getpw pt)))
  (setq pt (getpoint "Enter the end point near the Track centerline: "))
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
  (setq p p2)
  (setq wp '(281737.0 2.76424e+06 0.0)) ;For debug
  (setq offset (/ (getH p) 1000.0)) ;override the given offset.
  (setq entMark (entlast)) ;A mark for deletion from the next created entity.
  (GetFSTCrossSection1 slab slabChk CFL Track Tunnel offset wwLR 3rdLR p wp)
  (delEnts entMark)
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
  (setvar "cmdecho" '0)

  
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
  (Setq msgstr (strcat 
          "Chainage = " (CSFormat p "0+000.000")
          "\nCANT = " (rtos cant 2 0) " mm"
          "\nTunnel offset = " (rtos (* 1000 offset) 2 0) " mm")
  )

  (command "-mtext" '(-1 -1.2) "H" '0.15  '(1.8 -2.3) msgstr "")

  (command "ucs" "w")
  (setvar "cmdecho" '1)
  (setvar "osmode" oldm)
)
(defun MakeFSTEdges(slab slabChk CFL Track Tunnel offset wwLR 3rdLR) ;(MakeFST "FSTSlabTR-258" "FSTSlabTR-338" "TR-700FL" "3RLeftTrack" "FSTInvertTR-700" -0.060 -1 1)
  (if (= myxl nil) (GetExcel)) (if (= lym nil)(setq lym 0))
  (while (get-active-cell)
    (if (= lym 0) (command "layer" "s" "FSTA" "")(command "layer" "s" "FSTA1" ""))
         (MakeFST slab slabChk CFL Track Tunnel offset wwLR 3rdLR)
    (if (= lym 0) (setq lym 1)(setq lym 0))
   )
)
;makefst可以做到使用EXCEL繪製道版平面圖
(defun MakeFST (slab slabChk CFL Track Tunnel offset wwLR 3rdLR)
  (if (= myxl nil) (GetExcel))
  (setq Lplinepts 'nil Rplinepts 'nil)
  
  (setq p1 (get-active-cell))
  (ActiveCellRight)
  (setq p2 (get-active-cell))
  (setq p p1)
  (ActiveCellLEFT)(ActiveCellDOWN)
  
  (while (< p p2) 
    (setq wp '(281737.0 2.76424e+06 0.0)) ;For debug
    (setq offset (/ (getH p) 1000.0)) ;override the given offset.
    (setq entMark (entlast)) ;A mark for deletion from the next created entity.
    (GetFSTCrossSection1 slab slabChk CFL Track Tunnel offset wwLR 3rdLR p wp)
    (delEnts entMark)
    (setq p (+ 3 p))
  )
  (setq p p2)
  (setq wp '(281737.0 2.76424e+06 0.0)) ;For debug
  (setq offset (/ (getH p) 1000.0)) ;override the given offset.
  (setq entMark (entlast)) ;A mark for deletion from the next created entity.
  (GetFSTCrossSection1 slab slabChk CFL Track Tunnel offset wwLR 3rdLR p wp)
  (delEnts entMark)
  
  (command "ucs" "w")
  (command "zoom" "c" (car Lplinepts) "50")
  
  (OsmodeOff)

  (setq  Uplinepts (list (car Lplinepts)(car Rplinepts))
	 Dplinepts (list (car (reverse Lplinepts))(car (reverse Rplinepts))) )

  (drawFSTedge Uplinepts)(setq Upline (entlast))
  (drawFSTedge Dplinepts)(setq Dpline (entlast))
  (drawFSTedge Lplinepts)(setq Lpline (entlast))
  (drawFSTedge Rplinepts)(setq Rpline (entlast))
  (command "join" Upline Dpline Lpline Rpline "")
  
  (OsmodeReturn)
)
;Make command line options
(defun c:FXn() (c:FSTCrossSection))
(defun c:FSTCrossSection()
  (setq option T)
  (setq configstr (getsetting "FST" "CrossSection" "configStr" "(\"FSTSlabTR-258\" \"FSTSlabTR-338\" \"TR-700FL\" \"3RLeftTrack\" \"FSTInvertTR-700\" -0.060 -1 1)"))
  (setq cfglst (read configstr))
  (setq msg (AL:T "txt.1FirstSelectTheAlignment"))
  (while option

    (initget 128 (AL:T "prm.settingsSShowSettingsV"))
    (if (null (setq option (getkword (AL:T "prm.enterAnOptionSettingsS"))))

      (setq option "Enter")
    )
    (setq option (strcase option))
    (cond ;根據選擇執行相應的程式。
      ((equal option "S")
        (progn
          (setq configStr (getstring (AL:T "prm.enterTheSettingValue")))
	  (savesetting "FST" "CrossSection" "configStr" configStr)
        )
       )
      ((equal option "V")
       (princ configstr))
      ((equal option "R")
      	(setq configstr "(\"FSTSlabTR-258\" \"FSTSlabTR-338\" \"TR-700FL\" \"3RLeftTrack\" \"FSTInvertTR-700\" -0.060 -1 1)")
       	(savesetting "FST" "CrossSection" "configStr" configStr)
       	(princ configstr))
      ((equal option "G")
      (alert msg)(command "fileopen" (strcat (AL:Root) "\\Samples\\GM01FSTSlabEdges.dwg")))
      ((equal option "E")
        (eval (cons 'GetFSTEdges (read configstr))))

      ((equal option "O")
        (eval (cons 'MakeFST (read configstr))))
      ((equal option "M")
        (eval (cons 'MakeFSTEdges (read configstr))))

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

;See U:\教育訓練\05 AutoLisp\ACAD-ALN-HOR-BRN+5_-Model_套繪道岔.dwg for example.
; GetFSTCrossSection(slab slabChk CFL Track Tunnel offset wwLR 3rdLR) 3rdLR, wwLR=-1 (Left) 1(Right)
;(GetFSTCrossSection "FSTSlabTR-258" "FSTSlabTR-338" "TR-700FL" "3RLeftTrack" "FSTInvertTR-700" '-0.202 '-1 '1)
;FST版單製作o和FST版多重製作m使用方式 
;1.在EXCEL點選要製作的起始里程格子
;2.使用FXN指令的單製作或多製作功能
;*ACOPTION要設定
;*座標為世界座標
;***要先把步道及導電軌設定好

;---------------------------------------------- Beautiful separation line ----------------------------------------------
;U:\GM01 桃園捷運綠線\技術文件\導電軌佈設測試
(defun c:BAT() (C:BLKALONGTRACK))
(defun C:BlkAlongTrack () ;BAT
  (defun str-to-bool (str)  (if (equal str "True") T nil))
  (defun bool-to-str (b) (if b "True" "False"))
  
  (setq PrjName (GetSetting "AlignmentTools" "PrjName" "PrjName" "other"))
  (setq AldName (GetSetting "AlignmentTools" "PrjALD" PrjName "X101H.ALD"))
  (setq ComboRouteValue (GetSetting "AlignmentTools" "AppData" "Route" "\U+6843\U+5712\U+7DA0\U+7DDA\U+4E3B\U+7DDA"))
  (setq Block1 (GetSetting "AlignmentTools" "InsertBlock" "Block1" "D5"))
  (setq Block2 (GetSetting "AlignmentTools" "InsertBlock" "Block2" "DST5"))
  (setq BlockDF (GetSetting "AlignmentTools" "InsertBlock" "BlockDF" "PLD1"))
  (setq BlockSplice (GetSetting "AlignmentTools" "InsertBlock" "BlockSplice" "S1"))
  (setq LR (atoi (GetSetting "AlignmentTools" "InsertBlock" "LR" "-1")))
  (setq bIncrease (atoi (GetSetting "AlignmentTools" "InsertBlock" "bIncrease" "1")))
  (setq Interval (atof (GetSetting "AlignmentTools" "InsertBlock" "Interval" "2.9")))
  (setq DFd1 (atof (GetSetting "AlignmentTools" "InsertBlock" "DFd1" "0.28")))
  (setq DFd2 (atof (GetSetting "AlignmentTools" "InsertBlock" "DFd2" "0.23")))
  (setq Spliced1 (atof (GetSetting "AlignmentTools" "InsertBlock" "Spliced1" "0.6")))
  (setq BlkAngle (atof (GetSetting "AlignmentTools" "InsertBlock" "BlkAngle" "-90")))
  (setq CurrentBlock (GetSetting "AlignmentTools" "InsertBlock" "CurrentBlock" "D5"))
  (setq bAlter (str-to-bool (GetSetting "AlignmentTools" "InsertBlock" "bAlter" "True")))
  (setq bColisionChk (str-to-bool (GetSetting "AlignmentTools" "InsertBlock" "bColisionChk" "True")))
  (setq RLH (list (AL:T "txt.leftSide") nil (AL:T "txt.rightSide")))  ;; Creates a list with positions 0 and 2 filled
  (setq AD  (list (AL:T "txt.decreasing") nil (AL:T "txt.increasing")))   ;; Creates a list with positions 0 and 2 filled
  (setq ch (atof (GetSetting "AlignmentTools" "InsertBlock" "CurrentCH" "0.000")))

  
  (setq objList nil)
  (setq chsList nil)

  (setq keywordList 
        (strcat (AL:T "txt.vViewSSelectald1")
                (AL:T "txt.aFwdDBackJ") Block1 (AL:T "txt.kSet") Block2
                (AL:T "txt.nNoaltYAltP")
                (AL:T "txt.wSetchain0AngcorrT") CurrentBlock (AL:T "txt.uUndoXExit")))

  (setq option T)
  (while option
    (initget 128 keywordList)  
    
    (if (null (setq p1 (getpoint (strcat (AL:T "prm.point") 
                (AL:T "txt.vViewSSelectald12") Block1 
                (AL:T "txt.2Block2") Block2 
                (AL:T "txt.3Blockdf") BlockDF 
                (AL:T "txt.4Spliceblock") BlockSplice 
                (AL:T "txt.lLeftRRightA") Block1 
                (AL:T "txt.kSet2") Block2 
                (AL:T "txt.nNoaltYAltP2") 
                (AL:T "txt.wChainage0AnglecorrT") CurrentBlock 
                (AL:T "txt.uUndoXExitEnter")))))
        (setq option "Enter")
        (setq option p1))
     
   (if (not (listp option))
    (setq option (strcase option)))
    (cond ;根據選擇執行相應的程式。
        ((equal option "I")
	  (setq Interval (getdist (AL:T "prm.interval"))))
        ((equal option "V")
          ;; Start printing the messages
          (princ "\n*--------------------------*")
          (princ (AL:T "msg.currentSettings"))
          (princ (strcat (AL:T "msg.1AlignmentFile") AldName (AL:T "msg.text")))
          (princ (strcat (AL:T "msg.2Block1") Block1 (AL:T "msg.block2") Block2 (AL:T "msg.blockAngleCorrection") (rtos BlkAngle 2 0) (AL:T "msg.degrees")))
          (princ (strcat (AL:T "msg.3BlocksArePlacedOn") (nth (+ LR 1) RLH) (AL:T "msg.text")))
          (princ (strcat (AL:T "msg.4PlacingAlongTheAlignment") (nth (+ bIncrease 1) AD) (AL:T "msg.chainageDirection")))
          (princ (strcat (AL:T "msg.5BlockInterval") (rtos Interval 2 3) (AL:T "msg.m")))
          (princ (strcat (AL:T "msg.6CurrentBlock") CurrentBlock (AL:T "msg.text")))

          ;; Block alternation logic
          (if bAlter
            (princ (AL:T "msg.7BlocksAlternate"))
            (princ (AL:T "msg.7BlocksDoNotAlternate"))
          )

          ;; Route spacing regulation
          (princ (strcat (AL:T "msg.8FastenerSpacingRuleIn") ComboRouteValue (AL:T "msg.text2")))

          ;; DF Block and Splice
          (princ (strcat (AL:T "msg.9BlockDf") BlockDF (AL:T "msg.spliceBlock") BlockSplice (AL:T "msg.text")))

          ;; Bracket distances
          (princ (strcat (AL:T "msg.10WithTheBracketOn") (rtos DFd1 2 2) (AL:T "msg.mBaseplateRearGap") (rtos DFd2 2 2) (AL:T "msg.m2")))

          ;; Distance to splice centerline
          (princ (strcat (AL:T "msg.11BracketToSpliceComponent") (rtos Spliced1 2 2) (AL:T "msg.mOrMore")))

          ;; Collision check logic
          (if bColisionChk
            (princ (AL:T "msg.12ThirdRailBracketPlacement"))
            (princ (AL:T "msg.12ThisIsNotA"))
          )
	  (princ (strcat (AL:T "msg.13CurrentChainage") (csFormat ch "0+000.000")))

          ;; End
          (princ "\n*--------------------------*\n")

          ;; Use (alert) to display the message summary
          (setq msgstr (strcat
                (AL:T "txt.currentSettings")
                (AL:T "msg.1AlignmentFile") AldName (AL:T "msg.text")
                (AL:T "msg.2Block1") Block1 (AL:T "msg.block2") Block2 (AL:T "msg.blockAngleCorrection") (rtos BlkAngle 2 0) (AL:T "msg.degrees")
                (AL:T "msg.3BlocksArePlacedOn") (nth (+  LR 1) RLH) (AL:T "msg.text")
                (AL:T "msg.4PlacingAlongTheAlignment") (nth (+  bIncrease 1) AD) (AL:T "msg.chainageDirection")
                (AL:T "msg.5BlockInterval") (rtos Interval 2 3) (AL:T "msg.m")
                (AL:T "msg.6CurrentBlock") CurrentBlock (AL:T "msg.text")
                (if bAlter (AL:T "msg.7BlocksAlternate") (AL:T "msg.7BlocksDoNotAlternate"))
                (AL:T "msg.8FastenerSpacingRuleIn") ComboRouteValue (AL:T "msg.text2")
                (AL:T "msg.9BlockDf") BlockDF (AL:T "msg.spliceBlock") BlockSplice (AL:T "msg.text")
                (AL:T "msg.10WithTheBracketOn") (rtos DFd1 2 2) (AL:T "msg.mBaseplateRearGap") (rtos DFd2 2 2) (AL:T "msg.m2")
                (AL:T "msg.11BracketToSpliceComponent") (rtos Spliced1 2 2) (AL:T "msg.mOrMore")
                (if bColisionChk
                  (AL:T "msg.12ThirdRailBracketPlacement")
                  (AL:T "msg.12ThisIsNotA"))
		(AL:T "msg.13CurrentChainage") (csFormat ch "0+000.000")))          

          (alert msgstr)); "沿線形插入圖塊") ;; Alert box with the summary
        ((equal option "0")
          (setq BlkAngle (getreal (strcat (AL:T "prm.blockAngleCorrectionCurrent") (rtos BlkAngle 2 2) (AL:T "prm.deg")))))
        ((equal option "W")
          (setq ch (car (getpw (getpoint (AL:T "prm.point2")))))
          (setq chsList (cons ch chsList))
	  (princ ch))
	((equal option "1")
          (setq selectedBlock (entsel (AL:T "prm.selectBlock1")))
          (if selectedBlock
              (setq Block1 (cdr (assoc 2 (entget (car selectedBlock)))))))
        ((equal option "2")
          (setq selectedBlock (entsel (AL:T "prm.selectBlock2")))
          (if selectedBlock
              (setq Block2 (cdr (assoc 2 (entget (car selectedBlock)))))))
        ((equal option "3")
          (setq selectedBlock (entsel (AL:T "prm.selectBlockDf")))
          (if selectedBlock
              (setq BlockDF (cdr (assoc 2 (entget (car selectedBlock)))))))
        ((equal option "4")
          (setq selectedBlock (entsel (AL:T "prm.selectBlockSplicejoint")))
          (if selectedBlock
              (setq BlockSplice (cdr (assoc 2 (entget (car selectedBlock)))))))
        ((equal option "L")
	 (setq LR -1)
	 (princ (strcat (AL:T "msg.blocksArePlacedOnThe") (nth (+  LR 1) RLH))))
        ((equal option "R")
	 (setq LR 1)
	 (princ (strcat (AL:T "msg.blocksArePlacedOnThe") (nth (+  LR 1) RLH))))
        ((equal option "A")
	 (setq bIncrease 1)
	 (princ (strcat (AL:T "msg.placingAlongTheAlignmentIn") (nth (+ bIncrease 1) AD) (AL:T "msg.chainageDirection2"))))
        ((equal option "D")
	 (setq bIncrease -1)
	 (princ (strcat (AL:T "msg.placingAlongTheAlignmentIn") (nth (+ bIncrease 1) AD) (AL:T "msg.chainageDirection2"))))
        ((equal option "J")
	 (setq CurrentBlock Block1))
        ((equal option "K")
	 (setq CurrentBlock Block2))
        ((equal option "N")
	 (setq bAlter nil)
	 (princ (AL:T "msg.blocksDoNotAlternate")))
        ((equal option "Y")
	 (setq bAlter T)
	 (princ (AL:T "msg.blocksAlternate")))

        ((equal option "S")
          (command "acoptions")
          (setq PrjName (GetSetting "AlignmentTools" "PrjName" "PrjName" "other"))
          (setq AldName (GetSetting "AlignmentTools" "PrjALD" PrjName "X101H.ALD"))
          (setq ComboRouteValue (GetSetting "AlignmentTools" "AppData" "Route" "\U+6843\U+5712\U+7DA0\U+7DDA\U+4E3B\U+7DDA")))
        ((equal option "T")
	  (InsertBlocksAtRange))
        ((equal option "C")
	  (ReplaceByBlk))
        ((equal option "E")
	  (EvenlyLaidBlk))
        ((equal option "U")
	  (entdel (car objList))
	  (setq objList (cdr objList))
	  (setq chsList (cdr chsList))
	  (if chsList (progn (setq ch (car chsList))
			(if bAlter
                           (if (equal CurrentBlock Block1)
                           (setq CurrentBlock Block2)  
                           (setq CurrentBlock Block1))  
          ))))
        ((equal option "P")
	  (setq bCollisionChk nil))
        ((equal option "Q")
	  (setq bCollisionChk T))
        ((equal option "F")
	  (setq DFd1 (getdist (AL:T "prm.baseplateFrontGapBracketOn"))))
        ((equal option "H")
	  (setq DFd2 (getdist (AL:T "prm.baseplateRearGapBracketOn"))))
        ((equal option "B")
	  (setq Spliced1 (getdist (AL:T "prm.spliceComponentFrontRearGap"))))
        ((equal option "X")
          (setq option 'nil)
	  (sssetfirst nil nil)) ;unhilight selections.
        (t
          (if (and p1 (listp p1)) (setq ch (InsBlkAtPt p1 insertionPnt LR BlockDF BlockSplice Block1 Block2
		   BlkAngle Interval bIncrease bColisionChk bAlter ch))
	 (setq ch (InsBlkAtCH LR BlockDF BlockSplice Block1 Block2
		   BlkAngle Interval bIncrease bColisionChk bAlter ch))))))
  
  (SaveSetting "AlignmentTools" "InsertBlock" "Block1" Block1)
  (SaveSetting "AlignmentTools" "InsertBlock" "Block2" Block2)
  (SaveSetting "AlignmentTools" "InsertBlock" "BlockDF" BlockDF)
  (SaveSetting "AlignmentTools" "InsertBlock" "BlockSplice" BlockSplice)
  (SaveSetting "AlignmentTools" "InsertBlock" "LR" (itoa LR))
  (SaveSetting "AlignmentTools" "InsertBlock" "bIncrease" (itoa bIncrease))
  (SaveSetting "AlignmentTools" "InsertBlock" "Interval" (csFormat Interval "0.000"))
  (SaveSetting "AlignmentTools" "InsertBlock" "DFd1" (csFormat DFd1 "0.000"))
  (SaveSetting "AlignmentTools" "InsertBlock" "DFd2" (csFormat DFd2 "0.000"))
  (SaveSetting "AlignmentTools" "InsertBlock" "Spliced1" (csFormat Spliced1 "0.000"))
  (SaveSetting "AlignmentTools" "InsertBlock" "BlkAngle" (csFormat BlkAngle "0.000"))
  (SaveSetting "AlignmentTools" "InsertBlock" "CurrentBlock" CurrentBlock)
  (SaveSetting "AlignmentTools" "InsertBlock" "bAlter" (bool-to-str bAlter))
  (SaveSetting "AlignmentTools" "InsertBlock" "bColisionChk" (bool-to-str bColisionChk))
  (SaveSetting "AlignmentTools" "InsertBlock" "CurrentCH" (csFormat ch "0.000"))
  (princ)
)

;(bool-to-str (= 1 1))

;Insert block at given chainge = ch
(defun InsBlkAtCH (LR BlockDF BlockSplice Block1 Block2
		   BlkAngle Interval bIncrease bColisionChk bAlter ch)
  (setq resultCH ch)
  (if bColisionChk
    (progn
      (setq resultCH (CheckTRP resultCH (+ resultCH (* Interval bIncrease) bIncrease) LR Interval DFd1 DFd2 Spliced1 BlockDF BlockSplice))  ; Call CheckTRP function
      (setq insertionPnt (getxy resultCH 0))
      (setq Azimuth (geta resultCH)))  ; Call CalXYA function
    (progn (setq insertionPnt (getxy (+ resultCH (* Interval bIncrease)) 0))
      (setq Azimuth (geta (+ resultCH (* Interval bIncrease))))))  ; Else block
  (setq insertionAng (d2r (+ 90 (- (r2d Azimuth)) (* 90 (1+ (- LR))) BlkAngle)))  ; Equivalent to WorksheetFunction.Radians

  (InsBlk insertionPnt insertionAng Block1 Block2 bAlter)
  (setq chsList (cons resultCH chsList))
  resultCH
)
;Insert block at given point p1 = (car (getpw p1))
(defun InsBlkAtPt (p1 insertionPnt LR BlockDF BlockSplice Block1 Block2
		   BlkAngle Interval bIncrease bColisionChk bAlter ch)
  (setq resultCH (car (getpw p1)))  ; Call getpw function
  (setq Xd (abs (* (1+ (fix (/ (- resultCH ch) 0.05))) 0.05)))
  (if bColisionChk
    (progn
      (setq resultCH (CheckTRP ch (+ resultCH 0.5) LR Xd DFd1 DFd2 Spliced1 BlockDF BlockSplice))  ; Call CheckTRP function
      (setq insertionPnt (getxy resultCH 0))
      (setq Azimuth (geta resultCH)))  ; Call CalXYA function
    (progn (setq insertionPnt (getxy (+ resultCH (* Interval bIncrease)) 0))
      (setq Azimuth (geta (+ resultCH (* Interval bIncrease))))))  ; Else block
  (setq insertionAng (d2r (+ 90 (- (r2d Azimuth)) (* 90 (1+ (- LR))) BlkAngle)))  ; Equivalent to WorksheetFunction.Radians

  (InsBlk insertionPnt insertionAng Block1 Block2 bAlter)
  (setq chsList (cons resultCH chsList))
    resultCH
 )

 (defun InsBlk (insertionPnt insertionAng Block1 Block2 bAlter)
 
  ;; Convert the angle calculation
  
  ;; Insert the block
  (setq anObj (Blk-entMake CurrentBlock insertionPnt insertionAng))  ; Equivalent to ThisDrawing.ModelSpace.InsertBlock
  
  ;; Call addTrackData
  ;(addTrackData anObj (+ ch (* Interval bIncrease)) insertionPnt)
    ;; Check if block alternation is needed
  (if bAlter
    (if (equal CurrentBlock Block1)
      (setq CurrentBlock Block2)  ; Switch to Block2 if CurrentBlock is Block1
      (setq CurrentBlock Block1))  ; Else, switch to Block1
  )
  
  ;(setq objList nil)
  ;(setq objList (cons (vlax-vla-object->ename anObj) objList))
  ;(setq objList (cdr objList))
  ;(command "erase" (car objList) "")<---ok.
  ;(entdel (car objList))<---Also ok.
  ;(entdel (entlast))
  ;(vlax-vla-object->ename anObj)
  ;; Add the object handle to the object list
  ;(setq objList (strcat objList (vla-get-Handle anObj)))
  (setq objList (cons anObj objList))
   
  ;; Prompt the user with the result
  (prompt (strcat (AL:T "msg.blockPlacedAtChainage") (csFormat resultCH "0k+000.000") (AL:T "msg.interval")
		  (csFormat (- resultCH ch) "0.000") (AL:T "msg.m2")))
  ;; Update the chainage
  (setq ch resultCH)
)


 ;/ ss ss1 filterType filterData Interval ptCount pts Azimuth BasePlateBlk ptIns
;SpliceCH UnknowOffset ULimit1 LLimit1 chs bSolved resultCH ULimit LLimit i j)

(defun CheckTRP (ch1 ch2 LR d1 d2 d3 d4 BlockDF BlockSplice)
  ; Calculate interval and point count
  (setq Interval (/ (- ch2 ch1) (1+ (fix (- ch2 ch1))) bIncrease))
  (setq ptCount (/ (- ch2 ch1) Interval))

  ; Generate points for the first polygon
  (setq pts '())
  (setq a 0);(setq ch1 (- resultCH 0.5))
  (while (<= a ptCount)
    (setq pt (getxy (+ ch1 (* Interval a)) (* -0.7175 LR)))
    (setq pts (append pts (list (append pt '(0))))) ; Z-coordinate is 0
    (setq a (1+ a))
  )

  ; Create the first selection set
  (setq ss (ssget "F" pts (list '(0 . "INSERT") (cons 2 BlockDF))))

  ; Highlight the selection set
  ;(HighlightEntities ss)
  ;(sssetfirst nil ss)

  ; Generate points for the second polygon
  (setq pts '())
  (setq a 0)
  (while (<= a ptCount)
    (setq pt (getxy (+ ch1 (* Interval a)) (* 1.4175 LR)))
    (setq pts (append pts (list (append pt '(0))))) ; Z-coordinate is 0
    (setq a (1+ a))
  )

  ; Create the second selection set
  (setq ss1 (ssget "F" pts (list '(0 . "INSERT") (cons 2 BlockSplice))))

  ; Highlight two selection set
  (setq twoSS (CombineSelectionSets ss ss1))
  (sssetfirst nil twoSS)

  ; Process the splice joints if one is found
  (if ss1 ; (if the selection set exists)
    (progn
      (setq SpliceBlk (ssname ss1 0)) ; get the entity name from the selection set
      (setq blkData (entget SpliceBlk)) ; get the entity data using entget
      (if (= (cdr (assoc 0 blkData)) "INSERT") ; check if the entity is a block reference ("INSERT" for block reference)
        (progn
          (setq ptIns (cdr (assoc 10 blkData))) ; get the insertion point (assoc 10 for point data)
          (setq SpliceCH (car (getpw ptIns)))   ; get the x-coordinate of the insertion point
          (setq ULimit1 (+ SpliceCH d4))        ; upper limit calculation
          (setq LLimit1 (- SpliceCH d4))        ; lower limit calculation
        )
      )
    )
  )

  ; Extract the chainage of the base plates in ss
  (setq chs nil)
  (setq i 0)
  (while (< i (sslength ss))
    (setq BasePlateBlk (ssname ss i))
    (if (= (cdr (assoc 0 (entget BasePlateBlk))) "INSERT")
      (progn
        (setq ptIns (cdr (assoc 10 (entget BasePlateBlk))))
        (setq chs (append chs (list (car (getpw ptIns)))))
      )
    )
    (setq i (1+ i))
  )

  ; Initialize flag
  (setq bSolved nil)

  ; Loop through ss to solve the resultCH
  (setq i (- (sslength ss) 1))
  (while (and (>= i 1) (not bSolved))
    ; Define limits based on LR
    (if (= LR 1)
      (progn
        (setq ULimit (- (nth i chs) ch1 (* d3 bIncrease)))
        (setq LLimit (+ (nth (1- i) chs) (- ch1) (* d2 bIncrease)))
      )
      (progn
        (setq ULimit (- (nth i chs) ch1 (* d2 bIncrease)))
        (setq LLimit (+ (nth (1- i) chs) (- ch1) (* d3 bIncrease)))
      )
    )

    ; Loop for checking
    (setq j (* d1 bIncrease))
    (while (and (>= (* j bIncrease) 0) (not bSolved))
      (if (<= (* (- j ULimit) (- j LLimit)) 0)
        (progn
          (setq resultCH (+ j ch1))
          (if ss1
            (if (>= (* (- resultCH ULimit1) (- resultCH LLimit1)) 0)
              (setq bSolved t)
            )
            (setq bSolved t)
          )
        )
      )
      (setq j (- j (* 0.05 bIncrease)))
    )

    (setq i (1- i))
  )

  ; Clean up the selection set
  ;(if ss (vla-Delete ss))

  resultCH
)

(defun CombineSelectionSets (ss1 ss2)
  ;; Create a new selection set
  (setq twoSS (ssadd))

  ;; Loop through ss1 and add its entities to ss
  (if ss1
    (progn
      (setq i 0)
      (while (< i (sslength ss1))
        (setq ent (ssname ss1 i))
        (setq twoSS (ssadd ent twoSS))
        (setq i (1+ i))
      )
    )
  )

  ;; Loop through ss2 and add its entities to ss
  (if ss2
    (progn
      (setq i 0)
      (while (< i (sslength ss2))
        (setq ent (ssname ss2 i))
        (setq twoSS (ssadd ent twoSS))
        (setq i (1+ i))
      )
    )
  )

  ;; Return the combined selection set
  twoSS
)

;test entmake of block reference
;(setq insertionPnt (getpoint))
;(setq insertionAng (d2r (getangle)))
(defun Blk-entMake(CurrentBlock insertionPnt insertionAng)
  (entmake
    (list
      '(0 . "INSERT")                  ; Specifies that we are inserting a block reference
      (cons 2 CurrentBlock)             ; Name of the block to insert
      (cons 10 insertionPnt)            ; Insertion point (must be a list of 3 numbers like '(x y z))
      (cons 41 1)                       ; X scale factor (1 means no scaling)
      (cons 42 1)                       ; Y scale factor (1 means no scaling)
      (cons 43 1)                       ; Z scale factor (1 means no scaling)
      (cons 50 insertionAng)            ; Rotation angle in radians
    )
  )
  (entlast)
)

(defun InsertBlocksAtRange ( / Interval)
  (setq Interval (/ (GetSpacing ch) 1000.0))  ; Get spacing interval in meter unit
  (setq Chstart ch)  ; Start chainage
  (setq ch (+ ch (* Interval bIncrease)))
  ; Prompt for point input
  (setq p2 (getpoint (AL:T "prm.point2")))

  ; Call a function to calculate chainage and offset (ChainageOffset)
  (setq Chend (car (getpw p2)))

  ; Main loop to insert blocks at intervals
  (setq bContinue T)
  (while bContinue
    (setq Interval (/ (GetSpacing ch) 1000.0))  ; Get spacing interval in meter unit
    (setq BlkColor (GetColor (* Interval 1000))) ; Get block color

    ; Calculate insertion point and azimuth
    (setq insertionPnt (append (getxy ch 0) '(0.0)))
    (setq Azimuth (geta ch))
    ; Calculate block insertion angle
    (setq insertionAng (d2r (+ 90 (- (r2d Azimuth)) (* 90 (1+ (- LR))) BlkAngle)))

    ; Insert the block
    (setq blk (Blk-entMake CurrentBlock insertionPnt insertionAng))
    (setq chsList (cons ch chsList))

    ; Set block color
    (SetColor blk BlkColor)

    ; Call function to add track data to the block
    ;(addTrackData blk (+ ch (* Interval bIncrease)) insertionPnt)

    ; Alternate block if needed
    (if bAlter
      (if (equal CurrentBlock Block1)
        (setq CurrentBlock Block2)
        (setq CurrentBlock Block1)))

    ; Update chainage
    (setq ch (+ ch (* Interval bIncrease)))

    ; Append the block handle to objList
    (setq objList (cons blk objList))

    ; Prompt the user with feedback
    (princ (strcat (AL:T "msg.blockPlacedAtChainage2") (csFormat ch "0+000.000")
                   (AL:T "txt.interval") (rtos (* Interval 1000) 2 0) "mm"))
    (setq bContinue (>= (* (- ch Chstart) (- Chend ch)) 0))
  )

  (princ)
)

(defun GetColor (Interval)
  (cond
    ((>= Interval 750) 1)  ; Red
    ((and (>= Interval 675) (< Interval 750)) 3)  ; Green
    ((and (>= Interval 525) (< Interval 675)) 5)  ; Blue
    ((< Interval 525) 4)  ; Cyan
  )
)

(defun SetColor (blk BlkColor)
  (setq blkEnt (entget blk))                   ; Get the entity's data
  (if (assoc 62 blkEnt)   
    (setq blkEnt (subst (cons 62 BlkColor)     ; Change the color (DXF code 62)
                      (assoc 62 blkEnt)        ; Find the color code (if any)
                      blkEnt))                 ; In the entity's data list
    (setq blkEnt (append blkEnt (list (cons 62 BlkColor)))))                 

  (entmod blkEnt)                              ; Apply the modified entity data
  (entupd blk)                                 ; Update the entity in the drawing
)

(defun ReplaceByBlk ()
  ;; Prompt user to select objects
  (prompt (AL:T "msg.selectAnObject"))

  ;; Create a selection set
  (setq sset (ssget))

  ;; If selection set is valid
  (if sset
    (progn
      ;; Loop through selected objects
      (setq count 0)
      (while (< count (sslength sset))
        ;; Get entity name from selection set
        (setq obj (ssname sset count))

        ;; Get the object's data using entget
        (setq objData (entget obj))

        ;; Get insertion point and rotation from the object
        (setq insPt (cdr (assoc 10 objData)))  ;; InsertionPoint is group code 10


	(setq ch (car (getpw insPt)))
	
	(setq newitem (cons 2 CurrentBlock))
        (setq objData (subst newitem (assoc 2 objData) objData))
	(entmod objData)

        ;; Display a message
        (prompt (strcat (AL:T "msg.blockPlacedAtChainage") (csFormat ch "0+000.000") (AL:T "msg.text")))

        ;; Increment the counter for the selection set
        (setq count (1+ count))
      )
    )
  )
  (princ)
)

(defun EvenlyLaidBlk ( / Interval)
  ;; Prompt the user to select objects
  (princ (AL:T "msg.selectTheObjectsInOrder"))
  (setq sset (ssget)) ;; Select objects

  ;; Get the insertion point of the first object in the selection set
  (setq firstObj (ssname sset 0))
  (setq insPt (cdr (assoc 10 (entget firstObj))))
  (setq ch (car (getpw inspt))) ;; Call getpw function
  (setq BeginCh ch EndCh ch)

  ;; Loop through the selection set to find BeginCh and EndCh
  (setq i 0)
  (while (< i (sslength sset))
    (setq bp (ssname sset i))
    (setq insPt (cdr (assoc 10 (entget bp))))
    (setq ch (car (getpw inspt)))
    (if (> ch EndCh) (setq EndCh ch))
    (if (< ch BeginCh) (setq BeginCh ch))
    (setq i (1+ i))
  )

  ;; Calculate the interval between objects
  (setq Interval (/ (- EndCh BeginCh) (- (sslength sset) 1)))

  ;; Get the block color based on the interval
  (setq BlkColor (GetColor (* Interval 1000)))

  ;; Loop through the objects and place them at calculated chainage positions
  (setq ch BeginCh)
  (setq i 1)
  (while (< i (- (sslength sset) 1))
    (setq ch (+ ch Interval))
    (setq insertionPnt (append (getxy ch 0) '(0.0))) ;; Call CalXYA to get insertionPnt and Azimuth
    (setq Azimuth (geta ch))
    ; Calculate block insertion angle
    (setq insertionAng (d2r (+ 90 (- (r2d Azimuth)) (* 90 (1+ (- LR))) BlkAngle)))
    (entmod (subst (cons 10 insertionPnt) (assoc 10 (entget (ssname sset i))) (entget (ssname sset i))))
    (entmod (subst (cons 50 insertionAng) (assoc 50 (entget (ssname sset i))) (entget (ssname sset i))))
    (entmod (subst (cons 62 BlkColor) (assoc 62 (entget (ssname sset i))) (entget (ssname sset i))))
    (princ (strcat (AL:T "msg.blockPlacedAtChainage") (csFormat ch "0+000.000")   
                   (AL:T "txt.interval") (csFormat (* Interval 1000) "0") "mm"))
    (setq i (1+ i))
  )

  ;; Final prompt for the beginning and ending chainages
  (princ (strcat "\n" (itoa (sslength sset)) (AL:T "msg.blocksPlacedAtChainage") (csFormat BeginCh "0+000.000") "-->" (csFormat EndCh "0+000.000") " "
                 (itoa (- (sslength sset) 1)) "@" (csFormat (* Interval 1000) "0") "mm"))

  ;; Delete the selection set
  (setq sset nil)
  (princ)
)


; Above Code by Jack 
;########################################################################################################################

;(c:Copylayout)批量複製配置
;Copylayout可以複製你指定的配置，並將於每次複製後，配置名稱尾數+1，複製數量可以自行決定。
;此指令目前適用於，配置名稱尾數為數字的配置。(ex:配置名稱=TRACK-0 -->可以，配置名稱=TRACK-->不可以)
;使用步驟
;1.已有一個配置(ex:TRACK-3001)
;2.使用指令Copylayout
;3.輸入要複製的配置名稱(配置名稱尾數需為數字)
;4.輸入要複製的次數(ex:5)
;5.執行後將得到TRACK-3002~TRAC-3006的配置。
(defun c:Colayout+1()(c:layout-Copy))
(defun c:Copylayout()(c:layout-Copy))
(defun c:Colayout()(c:layout-Copy))
(defun c:layout-Copy() ;(setq a "03-02" b 5)
  (setq a (getstring (AL:T "prm.enterTheNameOfThe")) 
        b (atoi (getstring (AL:T "prm.numberOfCopies")))
  )
  (if (= (digit?(substr a (strlen a))) 1);判斷尾數是否為數字
    (if (= (digit? a) 1)
      (progn;純數字
	(setq ia (atoi a ))
	(repeat b ;重複複製
         (setq a2 (itoa (+ ia b))) ;從大到小
             ;補0
        (while (< (strlen a2) (strlen a))
         (setq a2 (strcat "0" a2))
        )
        (command "layout" "c" a a2)
        (setq ia (- ia 1)) ;從大到小
        )
       )
       (progn;包含文字
	  (setq tl (first-digit-reverse a))
	  (setq tt (substr a 1 (1- tl)))
	  (setq numtext(substr a (first-digit-reverse a) ))
          (setq num(atoi numtext))
	
 	  (repeat b ;重複複製
             (setq new-num (+ num b)) ;從大到小
	     (setq new-num-text(itoa new-num))
             ;補0
             (while (< (strlen new-num-text) (strlen numtext))
                    (setq new-num-text (strcat "0" new-num-text))
             )
	     (setq nname (strcat tt new-num-text))
             (command "layout" "c" a nname)
             (setq num (1- num)) ;從大到小
           )
       )  
     )
     (count:popup
        (AL:T "txt.theLayoutNameMustEnd") 64                  ;Windows Title
        (princ(AL:T "msg.theLayoutNameMustEnd"));contents
      )
    )
)
;判斷此文字是為純數字，若為純數字結果為1，反之為0。
(defun digit? (str) ;ex:(digit? "666")-->1 (digit? "66A66")-->0
  (setq ex '1)
  (setq answer 1)
  (repeat (strlen str)
          (setq char (substr str ex '1))
          (if (member char '("0" "1" "2" "3" "4" "5" "6" "7" "8" "9"))
	      (princ)
              (setq answer 0))
          (setq ex (1+ ex) )
         
   )answer
)
;指令 RotateText180 、 RT180
;該指令會將選取的單行文字（TEXT）和多行文字（MTEXT）對象的旋轉角度增加 180 度。
(defun c:RT180()  (c:RotateText180))
(defun c:RotateText180 (/ ss i ent data rotation new-rotation)
  ;; 讓用戶選擇文字對象
  (setq ss (ssget '((0 . "TEXT,MTEXT"))))
  
  ;; 檢查是否選擇了任何對象
  (if ss
    (progn
      ;; 循環處理選取集中的每個對象
      (setq i 0)
      (while (< i (sslength ss))
        (setq ent (ssname ss i))
        (setq data (entget ent))
        
        ;; 取得文字對象的當前旋轉值
        (setq rotation (cdr (assoc 50 data)))
        
        ;; 計算新的旋轉值，將其增加 180 度（PI 弧度）
        (setq new-rotation (+ rotation pi))
        
        ;; 更新數據列表中的旋轉值
        (setq data (subst (cons 50 new-rotation) (assoc 50 data) data))
        
        ;; 修改文字對象的旋轉角度
        (entmod data)
        
        ;; 增加計數器
        (setq i (1+ i))
      )
      (princ (AL:T "msg.textRotated180Degrees"))
    )
    (princ (AL:T "msg.noTextObjectsWereSelected"))
  )
  (princ)
)

;;取得配置資訊並統整成清單                                                                          
(defun get-valid-layout-info ()
  ;; 取得圖形文檔對象
  (setq doc (vla-get-ActiveDocument (vlax-get-acad-object)))
  
  ;; 取得布局管理器對象
  (setq layouts (vla-get-Layouts doc))
  
  ;; 初始化有效布局信息列表
  (setq valid-layout-info-list '())
  
  ;; 遍歷每個布局
  (vlax-for layout layouts
    (if (and layout (not (vlax-erased-p layout)))
      (progn
        ;; 取得布局名稱
        (setq layout-name (vla-get-Name layout))
        
        ;; 取得布局順序
        (setq layout-order (vla-get-TabOrder layout))
        
        ;; 將有效布局信息添加到列表中
        (setq valid-layout-info-list (cons (list layout-order layout-name) valid-layout-info-list))
      )
    )
  )  
  ;; 返回有效布局信息列表
  valid-layout-info-list
)

;save-as-layouts將清單內的配置另存                                                                                
(defun save-as-layouts (info-list);(setq info-list valid-layout-info)
  (setq infolst info-list)
  (repeat  (length info-list) 
    (setq layout-name (cadar infolst)) ;; 構造完整文件路徑
    (command-s "layout" "set" layout-name)
    (save-as-layout layout-name)
    (setq infolst (cdr infolst))
  )
)
;save-as-layout將目前檔案另存成指定的名稱                                                                        
(defun save-as-layout (layout-name);(setq path full-path)
    (setq doc (vla-get-ActiveDocument (vlax-get-acad-object)))
    (setq oidname (vla-get-Name doc))
    (setq oldFullName(vla-get-FullName doc))
    (setq path (substr oldFullName 1 (-(strlen oldFullName)(strlen oidname))))
    (setq FullName (strcat path layout-name ".dwg"))
    ;; 另存新檔
    (if (/= oldFullName  FullName) (vla-SaveAs doc FullName))    
    ;; 讓用戶知道已保存
    (princ (strcat (AL:T "msg.savedAs") FullName))
    (princ)
)

;remove-assoc-lst 依照指定開頭群碼 remove from list                                                               
(defun remove-assoc-lst (assocn lst)
  (setq ulst lst)
  (setq nlst '())
  (if ulst
    (repeat (length ulst)
       (if (= (car (car ulst)) assocn)
           (cdr ulst)
           (setq nlst(cons (car ulst)  nlst)) 
       )
      (setq ulst(cdr ulst))
    )
  )
  nlst
)

;(c:SaveLayouts)將所有配置另存新檔，檔名同配置名稱                                                             
(defun c:SLayouts ()(c:SaveLayouts))
(defun c:SaveLayouts ()
  ;; 取得有效布局信息
  (setq valid-layout-info (remove-assoc-lst 0 (get-valid-layout-info)))
  
  ;; 根據有效布局信息另存新檔
  (save-as-layouts valid-layout-info)
)
;(c:DeleteLayouts) 刪除所有跟檔名不同名稱的配置                                              
(defun c:DLayouts ()(c:DeleteLayouts))
(defun c:DeleteLayouts () 
  ;; 取得有效布局信息
  (setq valid-layout-info (remove-assoc-lst 0 (get-valid-layout-info))) ;將0開頭的modle
  (setq file-name (vla-get-Name doc))
  (setq layout-name(substr file-name 1 (-(strlen file-name) 4)))
    (foreach layout valid-layout-info
    (if (/=  (cadr layout)layout-name)
      (progn
        (command "layout" "d" (cadr layout) )  ; 刪除佈局  (vla-delete "TRACKTT6522")
        (princ (strcat "\nDeleted layout: " (cadr layout)))
      )
    )
    )
  (princ (strcat (AL:T "msg.allLayoutsDeletedExceptModel") layout-name (AL:T "msg.layout")))
)
(defun c:DeleteLayoutRESET ()
  (savesetting "layout" "delete" "mode" "0")
  (savesetting "layout" "delete" "warning" "1")
  (princ (AL:T "msg.layoutDeletionModeIsOff"))(princ))
(defun c:DeleteLayoutWarningTurnoff ()
  (savesetting "layout" "delete" "warning" "0")
  (princ (AL:T "msg.safetyWarningTurnedOffAfter"))(princ))

(if (= (getsetting "layout" "delete" "mode" "") "1")
    (progn
      (setq ldm "Y")
      (if (/= (getsetting "layout" "delete" "warning" "") "0")
	  (progn
            (count:popup
             "Layout Delete Mode is 1.Layouts will be Delete." 64                  ;Windows Title
            (princ(AL:T "msg.layoutDeletionIsOnAll"));contents
            )
	    (setq ldm (getstring(AL:T "prm.deleteTheLayoutsYOr")))
	  )
	)
      (if (= ldm "Y")
	(progn
          (c:deletelayouts)
          (setq doc (vla-get-ActiveDocument (vlax-get-acad-object)))
          (vla-Save doc)
	)
	  (c:DeleteLayoutRESET)
      )
    )
)

(defun open-dwg-file (filename)
  (setq acadApp (vlax-get-acad-object))  ; 獲取 AutoCAD 應用對象
  (setq documents (vla-get-Documents acadApp))  ; 獲取文件管理對象
  (setq dwg (vla-Open documents filename))  ; 打開指定的 DWG 文件
  (princ (strcat "\n" filename (AL:T "msg.hasBeenOpened")))
)

;c:OneLayoutOneDwg 一圖一檔
(defun c:OneLayoutOneDwg ()
  (setq valid-layout-info (remove-assoc-lst 0 (get-valid-layout-info)))
  (setq list-fullname '())
  (setq fnum (1-(length valid-layout-info)))
  (repeat  (length valid-layout-info) 
    (setq layout-name (cadr(nth fnum valid-layout-info))) ;; 構造完整文件路徑
    (save-as-layout layout-name)
    (setq list-fullname(cons fullname list-fullname))
    (setq fnum (1- fnum))
  )
  (setq doc (vla-get-ActiveDocument (vlax-get-acad-object)))
  (setq oldFullName(vla-get-FullName doc))
  (progn(savesetting "layout" "delete" "mode" "1")(princ (AL:T "msg.layoutDeletionModeIsOn"))(princ))
  (foreach fullname list-fullname
           (if (/= oldFullName  FullName) (open-dwg-file fullname))
    )
  (c:DeleteLayoutRESET)
  (c:deletelayouts)(vla-Save doc)
  (princ "OneLayoutOneDwg Success")
  (princ)
)
;;                             End of File                              ;;
;;----------------------------------------------------------------------;;  