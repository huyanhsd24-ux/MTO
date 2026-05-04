;;; ================================================================
;;; ExportMTO_Universal.lsp   (v2.0)
;;; Xuat MTO tu ban ve Isometric AutoCAD sang CSV
;;;
;;; TU DONG nhan dien - khong can cai dat gi:
;;;   - Tim layer MTO (layer co "FABRICATION MATERIALS")
;;;   - Tim toa do X cac cot (PT No, Description, Size, QTY)
;;;   - Phan vung FABRICATION / ERECTION MATERIALS
;;;   - Xu ly continuation lines (dong mo ta thu 2)
;;;   - Tim Line Number tu title block
;;;
;;; Lenh:
;;;   MTO       -> Xuat MTO ra file CSV
;;;   MTODEBUG  -> Kiem tra auto-detect truoc khi xuat
;;; ================================================================

(vl-load-com)

;;; ================================================================
;;; PHAN 1: DOC TEXT TU BAN VE
;;; ================================================================

;; Lay X,Y tu entity
(defun _xy (enx / pt)
  (setq pt (cdr (assoc 10 enx)))
  (if (listp pt)
    (list (car pt) (cadr pt))
    (list pt (cdr (assoc 20 enx)))
  )
)

;; Lay tat ca TEXT tu mot layer -> list (text x y)
(defun _texts-in (layer / ss n i ent enx txt xy acc)
  (setq acc nil)
  (setq ss (ssget "X" (list (cons 0 "TEXT") (cons 8 layer))))
  (if ss
    (progn
      (setq n (sslength ss)  i 0)
      (while (< i n)
        (setq ent (ssname ss i)
              enx (entget ent)
              txt (cdr (assoc 1 enx))
              xy  (_xy enx))
        (if (and txt (car xy) (cadr xy))
          (setq acc (cons (list txt (car xy) (cadr xy)) acc))
        )
        (setq i (1+ i))
      )
    )
  )
  acc
)

;; Lay tat ca TEXT (moi layer) -> list (layer text x y)
(defun _all-texts ( / ss n i ent enx lyr txt xy acc)
  (setq acc nil)
  (setq ss (ssget "X" '((0 . "TEXT"))))
  (if ss
    (progn
      (setq n (sslength ss)  i 0)
      (while (< i n)
        (setq ent (ssname ss i)
              enx (entget ent)
              lyr (cdr (assoc 8 enx))
              txt (cdr (assoc 1 enx))
              xy  (_xy enx))
        (if (and lyr txt (car xy) (cadr xy))
          (setq acc (cons (list lyr txt (car xy) (cadr xy)) acc))
        )
        (setq i (1+ i))
      )
    )
  )
  acc
)

;;; ================================================================
;;; PHAN 2: AUTO-DETECT CAU TRUC BANG MTO
;;; ================================================================

;; Tim layer MTO: layer ngan nhat co text "FABRICATION MATERIALS"
(defun _find-layer (all / item best blen lyr)
  (setq best nil  blen 9999)
  (foreach item all
    (setq lyr (car item))
    (if (= (cadr item) "FABRICATION MATERIALS")
      (if (< (strlen lyr) blen)
        (setq best lyr  blen (strlen lyr))
      )
    )
  )
  best
)

;; Tu header row "COMPONENT DESCRIPTION", doc X cac cot
;; Tra ve: (x-no x-desc x-size x-qty tolerance)
(defun _detect-cols (texts / item tv tx ty besty
                             x-desc x-no x-size x-qty xtol hrow)
  ;; Tim Y cao nhat cua "COMPONENT DESCRIPTION"
  (setq besty -9999  x-desc nil)
  (foreach item texts
    (if (= (car item) "COMPONENT DESCRIPTION")
      (if (> (caddr item) besty)
        (setq besty (caddr item)  x-desc (cadr item))
      )
    )
  )
  (if (null x-desc)
    (progn (princ "\n[ERR] Khong tim thay 'COMPONENT DESCRIPTION'") (exit))
  )

  ;; Lay tat ca text cung hang Y (+-3 units)
  (setq hrow nil)
  (foreach item texts
    (if (< (abs (- (caddr item) besty)) 3.0)
      (setq hrow (cons item hrow))
    )
  )

  ;; Doc X tung cot tu header row
  (setq x-no nil  x-size nil  x-qty nil)
  (foreach item hrow
    (setq tv (car item)  tx (cadr item))
    (cond
      ((= tv "PT")   (setq x-no   tx))
      ((= tv "N.S.") (if (> tx x-desc) (setq x-size tx)))
      ((= tv "QTY")  (setq x-qty  tx))
    )
  )

  ;; Fallback neu khong tim duoc
  (if (null x-no)   (setq x-no   (- x-desc 8.5)))
  (if (null x-size) (setq x-size (+ x-desc 138.5)))
  (if (null x-qty)  (setq x-qty  (+ x-desc 157.5)))

  ;; Tolerance = 40% khoang cach nho nhat giua cac cot
  (setq xtol (min 12.0 (* 0.4 (abs (- x-desc x-no)))))

  (list x-no x-desc x-size x-qty xtol)
)

;; Tim Y ranh gioi FABRICATION va ERECTION
(defun _detect-secs (texts / item tv ty yf ye)
  (setq yf -9999  ye -9999)
  (foreach item texts
    (setq tv (car item)  ty (caddr item))
    (if (= tv "FABRICATION MATERIALS") (if (> ty yf) (setq yf ty)))
    (if (= tv "ERECTION MATERIALS")    (if (> ty ye) (setq ye ty)))
  )
  (if (= ye -9999) (setq ye (- yf 90.0)))
  (list yf ye)
)

;; Tim Line Number tu title block
(defun _find-lineno (texts / item tv ty best best-score score ndash)
  ;; Dung scoring: nhieu '-', co chu+so, co dau inch, do dai
  (setq best "UNKNOWN"  best-score -9999)
  (foreach item texts
    (setq tv (car item)  ty (caddr item))
    (if (and (< ty 50) (> ty -100) (> (strlen tv) 5))
      (progn
        (setq score 0)
        ;; +10 moi dau '-' (dung vl-string-search loop)
        (setq ndash 0  _pos 0)
        (while (setq _pos (vl-string-search "-" tv _pos))
          (setq ndash (1+ ndash)  _pos (1+ _pos))
        )
        (setq score (+ score (* ndash 10) (strlen tv)))
        ;; +20 co ca chu va so
        (if (and (wcmatch tv "*[A-Za-z]*") (wcmatch tv "*[0-9]*"))
          (setq score (+ score 20))
        )
        ;; +15 co dau " (inch)
        (if (vl-string-search (chr 34) tv)
          (setq score (+ score 15))
        )
        ;; Loai tru: N/A, OF, so thuan, ky tu dac biet
        (if (or (= tv "N/A") (= tv "OF") (= tv "Y") (= tv "-")
                (vl-string-search "%%" tv)
                (and (not (wcmatch tv "*[A-Za-z]*"))
                     (not (vl-string-search (chr 34) tv))))
          (setq score -999)
        )
        (if (> score best-score)
          (setq best tv  best-score score)
        )
      )
    )
  )
  best
)

;;; ================================================================
;;; PHAN 3: TIM GIA TRI TRONG BANG
;;; ================================================================

;; Sort list (text x y) theo Y giam dan - dung vl-sort
(defun _sort-y (lst)
  (vl-sort lst (function (lambda (a b) (> (caddr a) (caddr b)))))
)

;; Tim text gan nhat tai (tx, ty) trong tolerance
(defun _find-at (texts tx ty ytol xtol / item ix iy best bd d)
  (setq best nil  bd 999999)
  (foreach item texts
    (setq ix (cadr item)  iy (caddr item))
    (if (and (< (abs (- iy ty)) ytol)
             (< (abs (- ix tx)) xtol))
      (progn
        (setq d (+ (* (- ix tx)(- ix tx)) (* (- iy ty)(- iy ty))))
        (if (< d bd) (setq best (car item)  bd d))
      )
    )
  )
  best
)

;; Tim continuation line: text tai cot tx, DUOI main-y tu 1.5 den 6 units
(defun _find-cont (texts tx main-y xtol ytol main-txt no-list x-no
                   / item ix iy gap best bd tv has-ptno)
  ;; Tim continuation line: DUOI main-y 2.5-7.5 units
  ;; Loai tru neu o cung Y co PT No (tuc la DESC cua PT khac)
  (setq best nil  bd 999999)
  (foreach item texts
    (setq ix (cadr item)  iy (caddr item)  tv (car item))
    (setq gap (- main-y iy))
    (if (and (> gap 2.5)
             (< gap 7.5)
             (< (abs (- ix tx)) xtol)
             (/= tv main-txt))
      (progn
        ;; Kiem tra: co PT No nao o cung Y nay khong?
        (setq has-ptno nil)
        (foreach pt no-list
          (if (and (< (abs (- (caddr pt) iy)) 1.0)
                   (< (abs (- (cadr pt) x-no)) 6.0))
            (setq has-ptno T)
          )
        )
        ;; Chi lay neu KHONG co PT No cung Y (tuc la cont that su)
        (if (and (not has-ptno) (< gap bd))
          (setq best tv  bd gap)
        )
      )
    )
  )
  best
)

;; Tim phan thu 2 cua SIZE chi khi la don vi (INS, MM...)
;; Chi tim text DUOI main-y (gap 2-6), X rat sat (+-4)
;; VA phai la chu (don vi), khong phai so thuan tuy
(defun _find-sz2 (texts x-size main-y / item ix iy gap best bd tv)
  (setq best nil  bd 999999)
  (foreach item texts
    (setq ix (cadr item)  iy (caddr item)  tv (car item))
    (setq gap (- main-y iy))
    ;; Chi lay neu: duoi 2-6 units, X sat (+-4), la don vi chu khong phai so
    (if (and (> gap 2.0) (< gap 6.0)
             (< (abs (- ix x-size)) 4.0)
             (not (wcmatch tv "#,#*,##*,###*")))  ; khong phai so nguyen
      (if (< gap bd) (setq best tv  bd gap))
    )
  )
  best
)

;; Kiem tra chuoi la PT No (so nguyen: "1","2","10"...)
(defun _is-ptno (s / st)
  ;; Trim leading/trailing spaces roi kiem tra la so nguyen
  (if (and s (/= s ""))
    (progn
      (setq st (vl-string-trim " " s))
      (and (/= st "") (wcmatch st "#,##,###,####"))
    )
    nil
  )
)

;; Tra ve chuoi da trim space
(defun _trim (s)
  (if s (vl-string-trim " " s) "")
)

;;; Tim Y range cua vung du lieu MTO
;;; Y_top    = FABRICATION MATERIALS y (tren cung)
;;; Y_bottom = PIECE marker y - 5 (cuoi bang, truoc bang cut list)
;;; Fallback: Y_top=9999, Y_bottom=50 (chap nhan moi Y)
(defun _detect-y-range (texts y-fab / item tv ty y-piece y-top y-bot)
  (setq y-piece 9999)
  ;; Tim Y nho nhat cua "PIECE" (dau bang cut list - duoi bang MTO)
  (foreach item texts
    (setq tv (car item)  ty (caddr item))
    (if (= tv "PIECE")
      (if (< ty y-piece) (setq y-piece ty))
    )
  )
  ;; Y_top: cho phep them 20 units phia tren y-fab (lay ca header)
  (setq y-top (+ y-fab 20.0))
  ;; Y_bottom: ngay tren bang PIECE, hoac fallback = 0
  (setq y-bot (if (< y-piece 9999) (- y-piece 5.0) 0.0))
  (list y-top y-bot)
)

;;; Xac dinh sub-section tu description
(defun _get-subsec (desc / du)
  (setq du (strcase desc))
  (cond
    ((or (vl-string-search "VALVE;"  du)
         (vl-string-search "VALVE "  du)
         (vl-string-search "PSV"     du)
         (vl-string-search "PRV"     du)
         (vl-string-search "RELIEF"  du)) "VALVES / IN-LINE ITEMS")
    ((or (vl-string-search "PIPE;SEAMLESS" du)
         (vl-string-search "PIPE;ERW"      du)
         (vl-string-search "PIPE;WELDED"   du)) "PIPE")
    ((or (vl-string-search "ELBOW"    du)
         (vl-string-search "TEE;"     du)
         (vl-string-search "REDUCER"  du)
         (vl-string-search "OLET"     du)
         (vl-string-search "CAP;"     du)
         (vl-string-search "COUPLING" du)
         (vl-string-search "UNION"    du)) "FITTINGS")
    ((vl-string-search "FLANGE" du) "FLANGES")
    ((vl-string-search "GASKET" du) "GASKETS")
    ((or (vl-string-search "STUD BOLT" du)
         (vl-string-search " BOLT "    du)
         (vl-string-search "NUT;"      du)) "BOLTS")
    ((or (vl-string-search "PIPE SHOE"        du)
         (vl-string-search "PIPE SUPPORT"      du)
         (vl-string-search "GUIDE FOR"         du)
         (vl-string-search "LINE STOP"         du)
         (vl-string-search "PROTECTION SHIELD" du)
         (vl-string-search "T-POST"            du)
         (vl-string-search "PORTAL"            du)
         (vl-string-search "SPRING SUPPORT"    du)
         (vl-string-search "ANCHOR"            du)
         (vl-string-search "CLAMP"             du)) "SUPPORTS")
    (t "OTHERS")
  )
)

;;; Xac dinh don vi (UNIT)
(defun _get-unit (desc qty / du qu)
  (setq du (strcase desc)  qu (strcase (if qty qty "")))
  (cond
    ((or (vl-string-search "STUD BOLT" du)
         (vl-string-search " BOLT "    du)) "SET")
    ((and (= (_get-subsec desc) "PIPE")
          (or (vl-string-search "M"  qu)
              (vl-string-search "FT" qu))) "M")
    (t "EA")
  )
)

;;; Tim text tai cot X, cung hang Y voi PT No
;;; ytol duoc tinh tu khoang cach den PT ke ben -> khong lay nhầm
(defun _find-col (texts target-x pt-y ytol / item ix iy best bd d)
  (setq best nil  bd 999999)
  (foreach item texts
    (setq ix (cadr item)  iy (caddr item))
    (if (and (< (abs (- iy pt-y)) ytol)
             (< (abs (- ix target-x)) 15.0))
      (progn
        (setq d (+ (* (- ix target-x)(- ix target-x))
                   (* (- iy pt-y)(- iy pt-y))))
        (if (< d bd) (setq best (car item)  bd d))
      )
    )
  )
  best
)

;;; Tinh ytol cho moi PT dua tren gap den PT lien ke
;;; Tra ve list (ytol1 ytol2 ... ytoln) tuong ung voi sorted no-list
(defun _calc-ytols (no-list / n i y yp yn gap-above gap-below ytol result)
  (setq n (length no-list)  result nil  i 0)
  (foreach item no-list
    (setq y (caddr item))
    ;; Gap den PT phia tren (index i-1) va phia duoi (index i+1)
    (setq gap-above (if (> i 0)
                      (- (caddr (nth (1- i) no-list)) y)
                      999.0))
    (setq gap-below (if (< i (1- n))
                      (- y (caddr (nth (1+ i) no-list)))
                      999.0))
    ;; ytol = half of min gap, cap at 4.0, floor at 1.5
    (setq ytol (max 1.5 (min 4.0 (/ (min gap-above gap-below) 2.0))))
    (setq result (append result (list ytol)))
    (setq i (1+ i))
  )
  result
)

;;; ================================================================
;;; PHAN 4: XUAT CSV
;;; ================================================================

(defun _csv (s)
  (if (or (null s) (= s "")) (setq s ""))
  (if (or (vl-string-search "," s) (vl-string-search "\"" s))
    (strcat "\"" (vl-string-translate "\"" "'" s) "\"")
    s
  )
)

(defun _row (fp cols / r i n)
  (setq r ""  i 0  n (length cols))
  (foreach c cols
    (setq i (1+ i)  r (strcat r (_csv (if c c ""))))
    (if (< i n) (setq r (strcat r ",")))
  )
  (write-line r fp)
)

;;; ================================================================
;;; LENH CHINH: MTO
;;; ================================================================
(defun c:MTO (/ AT ML MT
                C XN XD XS XQ XT
                SEC YF YE
                LN NL
                item tv tx ty no
                d1 d2 s1 s2 q sz
                fpath fp rc)

  (princ "\n================================================")
  (princ "\n  EXPORT MTO  -  Universal Auto-Detect  v2.0")
  (princ "\n================================================")

  ;; 1. Quet ban ve
  (princ "\nBuoc 1: Quet ban ve... ")
  (setq AT (_all-texts))
  (if (null AT) (progn (alert "Khong co TEXT nao trong ban ve!") (exit)))
  (princ (strcat (itoa (length AT)) " texts"))

  ;; 2. Tim layer MTO
  (princ "\nBuoc 2: Tim layer MTO... ")
  (setq ML (_find-layer AT))
  (if (null ML)
    (progn
      (alert (strcat
        "Khong tim thay layer MTO!\n"
        "Can co text 'FABRICATION MATERIALS' trong ban ve.\n\n"
        "Thu chay lenh XPLODE neu bang MTO nam trong BLOCK."))
      (exit)
    )
  )
  (princ (strcat "'" ML "'"))

  ;; 3. Lay text trong layer MTO
  (setq MT (_texts-in ML))
  (princ (strcat "  [" (itoa (length MT)) " texts]"))

  ;; 4. Nhan dien cot
  (princ "\nBuoc 3: Nhan dien cot... ")
  (setq C  (_detect-cols MT)
        XN (nth 0 C)
        XD (nth 1 C)
        XS (nth 2 C)
        XQ (nth 3 C)
        XT (nth 4 C))
  (princ (strcat "NO=" (rtos XN 2 1)
    " DESC=" (rtos XD 2 1)
    " SIZE=" (rtos XS 2 1)
    " QTY="  (rtos XQ 2 1)))

  ;; 5. Phan vung FAB/EREC
  (princ "\nBuoc 4: Phan vung FAB/EREC... ")
  (setq SEC (_detect-secs MT)
        YF  (car SEC)
        YE  (cadr SEC))
  (princ (strcat "FAB y>=" (rtos YE 2 1) "  EREC y<" (rtos YE 2 1)))

  ;; Tinh Y range chinh xac cua vung du lieu
  (setq YRANGE  (_detect-y-range MT YF)
        Y-TOP   (car YRANGE)
        Y-BOT   (cadr YRANGE))
  (princ (strcat "  [Data Y: " (rtos Y-BOT 2 1) " - " (rtos Y-TOP 2 1) "]"))

  ;; 6. Line Number
  (princ "\nBuoc 5: Line Number... ")
  (setq LN (_find-lineno MT))
  (princ LN)

  ;; 7. Loc PT No rows - loai tru QTY va SIZE co gia tri so
  (princ "\nBuoc 6: Loc muc MTO... ")
  (setq NL nil)
  (foreach item MT
    (setq tv (_trim (car item))  tx (cadr item)  ty (caddr item))
    (if (and (_is-ptno tv)
             (< (abs (- tx XN)) 6.0)
             (> (abs (- tx XS)) 6.0)
             (> (abs (- tx XQ)) 6.0)
             (> ty Y-BOT)
             (< ty Y-TOP))
      (setq NL (cons item NL))
    )
  )
  (setq NL (_sort-y NL))
  (princ (strcat (itoa (length NL)) " muc"))

  (if (null NL)
    (progn
      (alert (strcat
        "Khong tim thay dong MTO!\n\n"
        "Auto-detect:\n"
        "  Layer : " ML "\n"
        "  X PT No: " (rtos XN 2 1) "\n"
        "  Y FAB : " (rtos YF 2 1) "\n\n"
        "Chay MTODEBUG de xem chi tiet."))
      (exit)
    )
  )

  ;; 8. Chon file luu
  (setq fpath (getfiled "Luu MTO (CSV)" "" "csv" 1))
  (if (null fpath) (progn (princ "\nHuy.") (exit)))

  ;; 9. Ghi CSV
  (setq fp (open fpath "w"))
  (if (null fp) (progn (alert "Khong mo duoc file!") (exit)))

  (_row fp (list "LINE NUMBER" "PT NO"
                 "COMPONENT DESCRIPTION"
                 "NOM. SIZE (MM)" "QTY" "UNIT" "SECTION" "SUB-SECTION"))

    ;; Tinh ytol rieng cho tung PT
  (setq YTOLS (_calc-ytols NL))

  (setq rc 0  _idx 0)
  (princ "\nDang xuat tung dong:")
  (foreach item NL
    (setq no (_trim (car item))  tx (cadr item)  ty (caddr item))
    (setq _yt (nth _idx YTOLS))
    (setq _idx (1+ _idx))

    (princ (strcat "\n  [PT=" no "  Y=" (rtos ty 2 1) "  ytol=" (rtos _yt 2 2) "]"))


    (setq d1 (_find-col MT XD ty _yt))
    (setq _mt (if d1 d1 ""))
    (setq d2 (_find-cont MT XD ty 15.0 _yt _mt NL XN))
    (setq s1 (_find-col MT XS ty _yt))
    (setq s2 (_find-sz2 MT XS ty))
    (setq q  (_find-col MT XQ ty _yt))

    (setq sz (cond ((and s1 s2) (strcat (_trim s1) " " (_trim s2)))
                    (s1 (_trim s1))
                    (t "")))
    (setq sec (if (>= ty YE) "FABRICATION MATERIALS" "ERECTION MATERIALS"))
    (if d1 (setq d1 (_trim d1)))
    (if d2 (setq d2 (_trim d2)))
    (if q  (setq q  (_trim q)))

    ;; Gop DESC + CONTINUATION thanh 1 o (ngan cach bang " / ")
    (setq full-desc
      (cond ((and d1 d2 (/= d2 "")) (strcat d1 " / " d2))
            (d1 d1)
            (t "")))

    ;; Phan loai sub-section va unit
    (setq subsec (_get-subsec full-desc))
    (setq unit   (_get-unit   full-desc q))

    (princ (strcat " " (substr full-desc 1 (min 25 (strlen full-desc)))
                   " SZ=" sz " QTY=" (if q q "-")))

    (if (or d1 s1 q)
      (progn
        (_row fp (list LN no full-desc sz (if q q "") unit sec subsec))
        (setq rc (1+ rc))
      )
    )
  )

  (close fp)
  (princ "\n================================================")
  (princ (strcat "\n  XONG!  " (itoa rc) " dong MTO da xuat."))
  (princ (strcat "\n  Line  : " LN))
  (princ (strcat "\n  File  : " fpath))
  (princ "\n  Mo Excel: File->Open->Delimited->Comma->OK")
  (princ "\n================================================")
  (princ)
)

;;; ================================================================
;;; LENH PHU: MTODEBUG
;;; ================================================================
(defun c:MTODEBUG (/ AT ML MT C SEC LN cnt item)

  (princ "\n=== MTODEBUG: Auto-Detect Report ===")

  (princ "\nQuet ban ve... ")
  (setq AT (_all-texts))
  (if (null AT) (progn (princ "KHONG CO TEXT!") (exit)))
  (princ (strcat (itoa (length AT)) " texts tong cong"))

  ;; Liet ke layers
  (princ "\n\n--- Cac layer co TEXT ---")
  (setq lmap nil)
  (foreach item AT
    (setq lyr (car item))
    (setq ld (assoc lyr lmap))
    (if ld
      ;; Tang dem: tao list moi thay vi setcar
      (setq lmap
        (subst (list lyr (1+ (cadr ld))) ld lmap))
      (setq lmap (cons (list lyr 1) lmap))
    )
  )
  (foreach ld lmap
    (princ (strcat "\n  [" (car ld) "]  " (itoa (cadr ld)) " texts"))
  )

  ;; MTO Layer
  (princ "\n\n--- Ket qua Auto-Detect ---")
  (setq ML (_find-layer AT))
  (if ML
    (progn
      (princ (strcat "\n  MTO Layer    : '" ML "'"))
      (setq MT (_texts-in ML))
      (princ (strcat "  (" (itoa (length MT)) " texts)"))

      (setq C (_detect-cols MT))
      (princ (strcat "\n  X PT No      : " (rtos (nth 0 C) 2 2)))
      (princ (strcat "\n  X Description: " (rtos (nth 1 C) 2 2)))
      (princ (strcat "\n  X Size       : " (rtos (nth 2 C) 2 2)))
      (princ (strcat "\n  X QTY        : " (rtos (nth 3 C) 2 2)))
      (princ (strcat "\n  Tolerance    : +-" (rtos (nth 4 C) 2 2)))

      (setq SEC (_detect-secs MT))
      (princ (strcat "\n  Y FABRICATION: " (rtos (car SEC)  2 2)))
      (princ (strcat "\n  Y ERECTION   : " (rtos (cadr SEC) 2 2)))

      (setq LN (_find-lineno MT))
      (princ (strcat "\n  Line Number  : " LN))

      ;; Dem PT No voi Y range dong
      (setq _yr (_detect-y-range MT (car (_detect-secs MT))))
      (setq _ybot (cadr _yr)  _ytop (car _yr))
      (princ (strcat "\n  Y Data range : " (rtos _ybot 2 1) " - " (rtos _ytop 2 1)))
      (setq cnt 0)
      (foreach item MT
        (setq itv (_trim (car item))  itx (cadr item)  ity (caddr item))
        (if (and (_is-ptno itv)
                 (< (abs (- itx (nth 0 C))) 6.0)
                 (> (abs (- itx (nth 2 C))) 6.0)
                 (> (abs (- itx (nth 3 C))) 6.0)
                 (> ity _ybot)
                 (< ity _ytop))
          (setq cnt (1+ cnt))
        )
      )
      (princ (strcat "\n  PT No found  : " (itoa cnt) " muc"))

      ;; Sample data
      (princ "\n\n--- Sample (top 12 rows) ---")
      (setq cnt 0)
      (foreach row (_sort-y MT)
        (if (and (< cnt 12) (> (caddr row) 100))
          (progn
            (princ (strcat "\n  y=" (rtos (caddr row) 2 1)
                           "  x=" (rtos (cadr row)  2 1)
                           "  '" (car row) "'"))
            (setq cnt (1+ cnt))
          )
        )
      )
    )
    (progn
      (princ "\n  [LOI] Khong tim thay layer MTO!")
      (princ "\n  -> Can co text 'FABRICATION MATERIALS' trong ban ve.")
    )
  )

  (princ "\n\n=====================================")
  (princ "\nNeu OK -> Chay lenh MTO de xuat CSV")
  (princ "\n=====================================")
  (princ)
)

;;; ================================================================
;;; LENH: MTO2XLSX - Chuyen CSV -> XLSX dep
;;; Yeu cau: Python 3 + openpyxl da cai dat
;;; Script mto2xlsx.py dat cung thu muc voi file LISP nay
;;; ================================================================
(defun c:MTO2XLSX (/ csv-path xlsx-path script-path py-cmd result)
  (princ "\n=== MTO2XLSX: Chuyen CSV -> Excel dinh dang dep ===")

  ;; Chon file CSV dau vao
  (setq csv-path (getfiled "Chon file CSV MTO" "" "csv" 0))
  (if (null csv-path) (progn (princ "\nHuy.") (exit)))

  ;; Output xlsx = cung vi tri, doi duoi
  (setq xlsx-path
    (strcat (substr csv-path 1 (- (strlen csv-path) 3)) "xlsx"))

  ;; Duong dan script Python (cung thu muc voi LISP)
  ;; User co the chinh sua bien nay neu can
  (if (null *MTO-SCRIPT-PATH*)
    (setq *MTO-SCRIPT-PATH* "mto2xlsx.py")
  )

  (princ (strcat "\nCSV  : " csv-path))
  (princ (strcat "\nXLSX : " xlsx-path))
  (princ "\nDang chuyen doi...")

  ;; Chay Python script
  (setq py-cmd
    (strcat "python "" *MTO-SCRIPT-PATH* """
            " "" csv-path """
            " "" xlsx-path """))

  (setq result (startapp "cmd" (strcat "/c " py-cmd)))

  (princ "\nDone! Mo file Excel de kiem tra.")
  (princ (strcat "\nFile: " xlsx-path))

  ;; Mo file Excel
  (startapp "EXCEL" xlsx-path)
  (princ)
)

;;; Dat duong dan script Python
(defun c:SETMTOSCRIPT (/ p)
  (setq p (getfiled "Chon file mto2xlsx.py" "" "py" 0))
  (if p
    (progn (setq *MTO-SCRIPT-PATH* p)
           (princ (strcat "\n-> Script: " *MTO-SCRIPT-PATH*)))
    (princ "\nGiu nguyen.")
  )
  (princ)
)

;;; ================================================================
;;; THONG BAO KHI LOAD
;;; ================================================================
(princ "\n")
(princ "+================================================+")
(princ "\n|   ExportMTO_Universal.lsp  v2.0  LOADED OK    |")
(princ "\n+================================================+")
(princ "\n|   MTO        ->  Xuat MTO ra file CSV          |")
(princ "\n|   MTODEBUG   ->  Kiem tra auto-detect          |")
(princ "\n|                                                 |")
(princ "\n|   Tu dong nhan dien - khong can cai dat!        |")
(princ "+================================================+")
(princ)
