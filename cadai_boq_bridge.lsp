;;; ==========================================================================
;;; cadai_boq_bridge.lsp - Cad AI Connect MEP BOQ & Audit Bridge
;;; Tuong thich: AutoCAD & ZWCAD (an toan nth/nil, vl-catch-all-apply)
;;; Quet dong bo 5 he MEP tu XDATA va xuat JSON cho MCP Server:
;;;   1. PIPE3_DRAW   (QQ1-QQ4 / PIPE3_XDATA.lsp)
;;;   2. T4_TRAY      (T4 / dtray_v2.lsp)
;;;   3. PIPE1_DRAW   (ONG1 / ONG1NET.lsp + THONGKEONG.lsp)
;;;   4. ISO_DRAW     (ISO / ISO_DRAW.lsp + THONGKEISO.lsp)
;;;   5. BILL_CONDUIT (EE / CHB / H000097-99.lsp)
;;;
;;; Ham API cho MCP goi ngam (khong hoi nguoi dung, khong mo hop thoai):
;;;   (cadai:boq-all out_path scope_layer)
;;;   (cadai:boq-pipe3 out_path scope_layer)
;;;   (cadai:boq-t4 out_path)
;;;   (cadai:boq-ong1 out_path scope_layer)
;;;   (cadai:boq-iso out_path)
;;;   (cadai:boq-conduit out_path)
;;;   (cadai:highlight-missing handles_list color_idx)
;;;   (cadai:clear-highlights)
;;;   (cadai:check-loaded out_path)
;;;
;;; Lenh test thu cong trong CAD:
;;;   CADAI_BOQ_EXPORT  - Xuat JSON toan bo 5 he ra %TEMP%\cadai_boq.json
;;;   CADAI_CLEAR_HL    - Xoa vong tron danh dau loi (layer CADAI_AUDIT_HL)
;;; ==========================================================================
(vl-load-com)

(setq *ca:hl-lay* "CADAI_AUDIT_HL")
(setq *cadai:bridge-ver* 9)

;;; ---------------- TIEN ICH AN TOAN AUTOCAD & ZWCAD ----------------
(defun ca:nth (n lst)
  (if (and lst (listp lst) (>= n 0) (< n (length lst))) (nth n lst) nil))

(defun ca:str (v)
  (cond
    ((null v) "")
    ((= (type v) 'STR) v)
    ((= (type v) 'INT) (itoa v))
    ((= (type v) 'REAL) (rtos v 2 4))
    (t (vl-princ-to-string v))))

(defun ca:num (v / r)
  (cond
    ((numberp v) (float v))
    ((and (= (type v) 'STR) (/= (vl-string-trim " " v) ""))
     (setq r (distof (vl-string-trim " " v) 2))
     (if (numberp r) (float r) nil))
    (t nil)))

(defun ca:space ()
  (if (and (/= (getvar "CTAB") "Model") (= (getvar "CVPORT") 1))
    (getvar "CTAB")
    "Model"))

(defun ca:handle (en / ed)
  (if (and en (setq ed (entget en))) (cdr (assoc 5 ed)) ""))

(defun ca:effname (en / obj r ed)
  (setq ed (entget en))
  (setq obj (vl-catch-all-apply 'vlax-ename->vla-object (list en)))
  (if (and (not (vl-catch-all-error-p obj))
           (vlax-property-available-p obj 'EffectiveName))
    (progn
      (setq r (vl-catch-all-apply 'vla-get-EffectiveName (list obj)))
      (if (vl-catch-all-error-p r) (cdr (assoc 2 ed)) r))
    (cdr (assoc 2 ed))))

(defun ca:starts (s pre)
  (and (= (type s) 'STR) (= (type pre) 'STR)
       (>= (strlen s) (strlen pre))
       (= (strcase (substr s 1 (strlen pre))) (strcase pre))))

(defun ca:v (sym def / val)
  (if (and (boundp sym) (setq val (vl-symbol-value sym))) val def))

(defun ca:ld (dict key / r)
  (setq r (vl-catch-all-apply 'vlax-ldata-get (list dict key nil)))
  (if (vl-catch-all-error-p r) nil r))

(defun ca:getxd (en app / ed xd a)
  (if (and en (setq ed (entget en (list app))) (setq xd (assoc -3 ed)))
    (if (setq a (assoc app (cdr xd)))
      (mapcar 'cdr (cdr a))
      nil)
    nil))

(defun ca:curve-len (en / typ ed pts tot p1 p2 r)
  (setq ed (entget en) typ (cdr (assoc 0 ed)))
  (cond
    ((= typ "LINE")
     (distance (cdr (assoc 10 ed)) (cdr (assoc 11 ed))))
    ((= typ "MLINE")
     (setq pts nil tot 0.0)
     (foreach d ed (if (= (car d) 11) (setq pts (cons (cdr d) pts))))
     (setq pts (reverse pts))
     (while (cadr pts)
       (setq p1 (car pts) p2 (cadr pts)
             tot (+ tot (distance p1 p2))
             pts (cdr pts)))
     tot)
    (t
     (setq r (vl-catch-all-apply
               '(lambda () (vlax-curve-getDistAtParam en (vlax-curve-getEndParam en)))
               nil))
     (if (and (not (vl-catch-all-error-p r)) (numberp r)) (float r) 0.0))))

(defun ca:insunits-name (u)
  (cond ((= u 0) "Unitless") ((= u 1) "Inches") ((= u 2) "Feet")
        ((= u 4) "Millimeters") ((= u 5) "Centimeters") ((= u 6) "Meters")
        (t (itoa u))))

;;; ---------------- JSON SERIALIZER AN TOAN ----------------
(defun ca:jstr (s / i n ch code out)
  (setq s (ca:str s) i 1 n (strlen s) out "\"")
  (while (<= i n)
    (setq ch (substr s i 1) code (ascii ch))
    (cond
      ((= ch "\\") (setq out (strcat out "\\\\")))
      ((= ch "\"") (setq out (strcat out "\\\"")))
      ((= code 10) (setq out (strcat out "\\n")))
      ((= code 13) (setq out (strcat out "\\r")))
      ((= code 9)  (setq out (strcat out "\\t")))
      ((< code 32) (setq out (strcat out " ")))
      (t           (setq out (strcat out ch))))
    (setq i (1+ i)))
  (strcat out "\""))

(defun ca:jnum (v / s)
  (cond
    ((null v) "null")
    ((= (type v) 'INT) (itoa v))
    ((= (type v) 'REAL)
     (setq s (rtos v 2 4))
     (if (= (substr s 1 1) ".") (setq s (strcat "0" s)))
     (if (= (substr s 1 2) "-.") (setq s (strcat "-0." (substr s 3))))
     s)
    (t "0")))

(defun ca:jbool (v) (if v "true" "false"))

(defun ca:jarr-str (lst / out first x)
  (setq out "[" first T)
  (foreach x lst
    (setq out (strcat out (if first "" ",") (ca:jstr x)) first nil))
  (strcat out "]"))

(defun ca:write-arr (fp items)
  (write-line "[" fp)
  (if items
    (progn
      (while (cdr items)
        (write-line (strcat "  " (car items) ",") fp)
        (setq items (cdr items)))
      (write-line (strcat "  " (car items)) fp)))
  (write-line "]" fp))

(defun ca:def-path ()
  (strcat (getvar "TEMPPREFIX") "cadai_boq.json"))

;;; ---------------- HELPER PHAN TICH BLOCK (FALLBACK DOC LAP) ----------------
;; 1. T4_TRAY fallback parsers
(defun ca:t4-parse-straight (bname / up pos_w pos_l typ w_val l_val)
  (setq up (strcase (ca:str bname)))
  (cond
    ((wcmatch up "LADDER_W#*L#*") (setq typ "LADDER"))
    ((wcmatch up "TRAY_W#*L#*")   (setq typ "TRAY"))
    ((wcmatch up "TRUNK_W#*L#*")  (setq typ "TRUNK")))
  (if (and typ
           (setq pos_w (vl-string-search "_W" up))
           (setq pos_l (vl-string-search "L" up pos_w)))
    (progn
      (setq w_val (atof (substr up (+ pos_w 3) (- pos_l (+ pos_w 2))))
            l_val (atof (substr up (+ pos_l 2))))
      (if (and (> w_val 0.0) (> l_val 0.0)) (list typ w_val l_val)))))

(defun ca:t4-parse-fit (bname / lo ttype rest pos_u raw_type dim_str pos_x w1 w2 ftype)
  (setq lo (strcase (ca:str bname) T))
  (cond
    ((wcmatch lo "cabletray_*") (setq ttype "TRAY"   rest (substr lo 11)))
    ((wcmatch lo "ladder_*")    (setq ttype "LADDER" rest (substr lo 8)))
    ((wcmatch lo "trunk_*")     (setq ttype "TRUNK"  rest (substr lo 7))))
  (if (and rest (setq pos_u (vl-string-search "_" rest)))
    (progn
      (setq raw_type (substr rest 1 pos_u)
            dim_str  (substr rest (+ pos_u 2))
            ftype (cond
                    ((= raw_type "elbow90") "ELBOW90")
                    ((= raw_type "elbow45") "ELBOW45")
                    ((= raw_type "tee") "TEE")
                    ((= raw_type "cross") "CROSS")
                    ((= raw_type "reducer") "REDUCER")
                    ((or (= raw_type "up") (= raw_type "elbowup")) "ELBOWUP")
                    ((or (= raw_type "down") (= raw_type "elbowdown")) "ELBOWDOWN")))
      (if ftype
        (progn
          (if (setq pos_x (vl-string-search "x" dim_str))
            (setq w1 (atof (substr dim_str 1 pos_x))
                  w2 (atof (substr dim_str (+ pos_x 2))))
            (setq w1 (atof dim_str) w2 w1))
          (if (and (> w1 0.0) (> w2 0.0)) (list ttype ftype w1 w2)))))))

;; 2. PIPE1_DRAW composite fitting splitter (giong tko:fitparts trong THONGKEONG.lsp)
(defun ca:p1-parts (kind s1 s2 / sb raw)
  (setq sb (if (and s2 (/= s2 "")) s2 s1))
  (setq raw
    (cond
      ((= kind "ELBOWBELOW") (list (list "CUT90" s1 "" 2)))
      ((= kind "ELBOW2")     (list (list "CUT90" s1 "" 2)))
      ((member kind '("ELBOWDN" "ELBOWUP")) (list (list "CUT90" s1 "" 1)))
      ((member kind '("TEEELBOWA" "TEEELBOWB"))
       (list (list "TEE" s1 s2 1) (list "CUT90" sb "" 1)))
      ((= kind "TEEHEAD") (list (list "TEE" s1 s2 1)))
      (t (list (list kind s1 s2 1)))))
  (mapcar
    '(lambda (p)
       (if (or (member (car p) '("CUT90" "CUT45" "VALVE" "CAP"))
               (and (cadr p) (caddr p) (= (strcase (caddr p)) (strcase (cadr p)))))
         (list (car p) (cadr p) "" (cadddr p))
         p))
    raw))

;; 3. ISO_DRAW block parser (giong iso:parse-blk trong THONGKEISO.lsp)
(defun ca:iso-parse-elb (s / up ty i)
  (setq up (strcase s) ty "ELBOW90")
  (cond
    ((wcmatch up "*_45")
     (setq ty "ELBOW45" s (substr s 1 (- (strlen s) 3))))
    ((wcmatch up "*_45H#,*_45H##,*_45H###,*_90H#,*_90H##,*_90H###")
     (setq i (strlen up))
     (while (and (> i 1) (/= (substr up i 1) "H")) (setq i (1- i)))
     (if (and (> i 3) (= (substr up (- i 2) 2) "45")) (setq ty "ELBOW45"))
     (setq s (substr s 1 (max 1 (- i 4)))))
    ((wcmatch up "*_90D") (setq s (substr s 1 (- (strlen s) 4))))
    ((wcmatch up "*_U")   (setq s (substr s 1 (- (strlen s) 2)))))
  (list ty s))

(defun ca:iso-parse-blk (bname / elb tee red vlv)
  (setq elb (strcat (ca:v '*iso:blk-elb* "ISO_ELB") "_")
        tee (strcat (ca:v '*iso:blk-tee* "ISO_TEE") "_")
        red (strcat (ca:v '*iso:blk-red* "ISO_REDUCER") "_")
        vlv (strcat (ca:v '*iso:blk-valve* "ISO_BALLVALVE") "_"))
  (cond
    ((ca:starts bname elb) (ca:iso-parse-elb (substr bname (1+ (strlen elb)))))
    ((ca:starts bname tee) (list "TEE"     (substr bname (1+ (strlen tee)))))
    ((ca:starts bname red) (list "REDUCER" (substr bname (1+ (strlen red)))))
    ((ca:starts bname vlv) (list "VALVE"   (substr bname (1+ (strlen vlv)))))
    (t (list "OTHER" bname))))

;; 4. BILL_CONDUIT E-HOPCHIA parser (giong parse-ebox trong H000099.lsp)
(defun ca:parse-ebox (bname / up pos size tc)
  (setq up (strcase (ca:str bname)))
  (if (and (wcmatch up "E-HOPCHIA*-*") (setq pos (vl-string-search "-" up 9)))
    (progn
      (setq size (substr up 10 (- pos 9))
            tc   (substr up (+ pos 2)))
      (list
        (cond ((= tc "1")  "BOX_1WAY")
              ((= tc "2V") "BOX_2WAY_90")
              ((= tc "2T") "BOX_2WAY_STR")
              ((= tc "3")  "BOX_3WAY")
              ((= tc "4")  "BOX_4WAY")
              (t "BOX_OTHER"))
        (strcat "D" size)))
    (list "OTHER" bname)))

;;; ---------------- ACCUMULATOR ----------------
(defun ca:acc-add (tbl key val / old)
  (if (setq old (assoc key tbl))
    (subst (cons key (+ (cdr old) val)) old tbl)
    (cons (cons key val) tbl)))

;;; ==========================================================================
;;; 1. QUET HE ONG 3 NET (PIPE3_DRAW)
;;; ==========================================================================
;; Doi duong kinh ngoai (OD) ong thep sang size danh nghia
(defun ca:dn1 (s / u n v dn)
  (setq u (strcase s)
        n (cond ((wcmatch u "DN#*") (substr u 3)) ((wcmatch u "D#*") (substr u 2)) (t u)))
  (if (setq v (distof n 2))
    (foreach p '((21.7 15) (27.2 20) (34.0 25) (42.7 32) (48.6 40) (60.5 50) (76.3 65)
                 (89.1 80) (114.3 100) (139.8 125) (165.2 150) (216.3 200) (267.4 250)
                 (318.5 300) (355.6 350) (406.4 400) (457.2 450) (508.0 500) (558.8 550) (609.6 600))
      (if (equal v (car p) 0.1) (setq dn (cadr p)))))
  (if dn (strcat "DN" (itoa dn)) s))
(defun ca:dnstr (sys s / p a b)
  (cond
    ((/= (strcase sys) "STEEL") s)
    ((setq p (vl-string-search "X" (strcase s)))
     (setq a (ca:dn1 (substr s 1 p)) b (ca:dn1 (substr s (+ p 2))))
     (if (wcmatch b "DN*") (setq b (substr b 3)))
     (strcat a "x" b))
    (t (ca:dn1 s))))

(defun ca:scan-pipe3 (sp scope_lay / ss i en ed typ lay xd sys cat dir sz riser z len qty
                                     pipes risers fits warns miss_ml bname)
  (regapp "PIPE3_DRAW")
  (setq pipes nil risers nil fits nil warns nil miss_ml 0)
  ;; Quet toan bo doi tuong co XDATA PIPE3_DRAW
  (if (setq ss (ssget "_X" (list (cons 410 sp) '(-3 ("PIPE3_DRAW")))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              ed (entget en) lay (cdr (assoc 8 ed))
              xd (ca:getxd en "PIPE3_DRAW"))
        (if (and xd (or (null scope_lay) (= scope_lay "") (wcmatch (strcase lay) (strcase scope_lay))))
          (progn
            (setq sys   (ca:str (ca:nth 0 xd))
                  cat   (ca:str (ca:nth 1 xd))
                  dir   (ca:str (ca:nth 2 xd))
                  sz    (ca:dnstr sys (ca:str (ca:nth 3 xd)))
                  riser (if (numberp (ca:nth 4 xd)) (float (ca:nth 4 xd)) 0.0)
                  z     (if (numberp (ca:nth 5 xd)) (float (ca:nth 5 xd)) 0.0))
            (if (= cat "PIPE")
              (progn
                (setq len (ca:curve-len en))
                ;; Gom theo (sys size lay z_rounded) de tinh chinh xac ty ren theo tung cao do
                (setq pipes (ca:acc-add pipes (list sys sz lay (fix (+ z 0.5))) len)))
              (progn
                (setq bname (ca:effname en)
                      qty (if (wcmatch (strcase bname) "2-ELB45*") 2 1))
                (setq fits (ca:acc-add fits (list sys cat dir sz lay) qty))
                (if (> riser 0.5)
                  (setq risers (ca:acc-add risers (list sys sz lay) riser))))))))))
  ;; Kiem tra MLINE thieu XDATA PIPE3_DRAW trong layout hien hanh
  (if (setq ss (ssget "_X" (list (cons 410 sp) '(0 . "MLINE"))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              lay (cdr (assoc 8 (entget en))))
        (if (and (or (null scope_lay) (= scope_lay "") (wcmatch (strcase lay) (strcase scope_lay)))
                 (not (ca:getxd en "PIPE3_DRAW")))
          (setq miss_ml (1+ miss_ml)
                warns (cons (list "PIPE3_MISSING_XDATA" (ca:handle en) lay
                                  (ca:dn1 (rtos (abs (cdr (assoc 40 (entget en)))) 2 1))
                                  (ca:curve-len en))
                            warns))))))
  (list pipes risers fits warns))

;;; ==========================================================================
;;; 2. QUET HE THANG / MANG CAP (T4_TRAY)
;;; ==========================================================================
(defun ca:scan-t4 (sp / ss i en ed lay bname xd ti fi elev elev2 syst kind w1 v2 dh
                        straights risers fits warns)
  (regapp "T4_TRAY")
  (setq straights nil risers nil fits nil warns nil)
  (if (setq ss (ssget "_X" (list (cons 410 sp) '(0 . "INSERT"))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              ed (entget en) lay (cdr (assoc 8 ed))
              bname (ca:effname en)
              xd (ca:getxd en "T4_TRAY")
              ti (ca:t4-parse-straight bname)
              fi (if (not ti) (ca:t4-parse-fit bname) nil))
        (cond
          (ti
           (setq elev (if (and xd (numberp (ca:nth 0 xd)))
                        (float (ca:nth 0 xd))
                        (float (caddr (cdr (assoc 10 ed)))))
                 syst (nth 0 ti) w1 (nth 1 ti) v2 (nth 2 ti))
           (setq straights (ca:acc-add straights (list syst (fix (+ w1 0.5)) lay (fix (+ elev 0.5))) v2))
           (if (not xd)
             (setq warns (cons (list "T4_NO_XDATA_FALLBACK" (ca:handle en) lay bname v2) warns))))
          (fi
           (setq elev  (if (and xd (numberp (ca:nth 0 xd)))
                         (float (ca:nth 0 xd))
                         (float (caddr (cdr (assoc 10 ed)))))
                 elev2 (if (and xd (numberp (ca:nth 1 xd)))
                         (float (ca:nth 1 xd))
                         elev)
                 syst  (nth 0 fi) kind (nth 1 fi) w1 (nth 2 fi) v2 (nth 3 fi))
           (setq fits (ca:acc-add fits
                        (list syst kind (fix (+ w1 0.5))
                              (if (/= (fix (+ w1 0.5)) (fix (+ v2 0.5))) (fix (+ v2 0.5)) 0)
                              lay)
                        1))
           (if (and (member kind '("ELBOWUP" "ELBOWDOWN"))
                    (> (setq dh (abs (- elev2 elev))) 1.0))
             (setq risers (ca:acc-add risers (list syst (fix (+ w1 0.5)) lay) dh)))
           (if (not xd)
             (setq warns (cons (list "T4_NO_XDATA_FALLBACK" (ca:handle en) lay bname 0.0) warns))))))))
  (list straights risers fits warns))

;;; ==========================================================================
;;; 3. QUET HE ONG 1 NET (PIPE1_DRAW)
;;; ==========================================================================
(defun ca:scan-ong1 (sp scope_lay / unit zu zf z_to_mm lay_st lay_pl ss i en ed typ lay xd
                                    sz lbl grp mat z_raw z_mm len kind s2 za zb vlen_mm rsz rg rm
                                    pipes risers fits warns xlays ongl)
  (regapp "PIPE1_DRAW")
  (setq unit   (cond ((ca:ld "ONG1NET" "unit")) (t (ca:v '*op:unit* 1000.0)))
        zu     (cond ((ca:ld "ONG1NET" "zu"))   (t (ca:v '*op:zu* "mm")))
        zf     (if (= (strcase zu) "M") 1.0 0.001)
        z_to_mm (if (= (strcase zu) "M") 1000.0 1.0)
        lay_st (strcase (ca:v '*op:lay-steel* "ONG_THEP"))
        lay_pl (strcase (ca:v '*op:lay-plastic* "ONG_NHUA"))
        pipes nil risers nil fits nil warns nil
        ongl (list lay_st lay_pl))
  ;; 1. Quet toan bo doi tuong mang XDATA PIPE1_DRAW
  (if (setq ss (ssget "_X" (list (cons 410 sp) '(-3 ("PIPE1_DRAW")))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              ed (entget en) typ (cdr (assoc 0 ed))
              lay (cdr (assoc 8 ed))
              xd (ca:getxd en "PIPE1_DRAW"))
        (if (and xd (or (null scope_lay) (= scope_lay "") (wcmatch (strcase lay) (strcase scope_lay))))
          (progn
            (if (not (member (strcase lay) ongl)) (setq ongl (cons (strcase lay) ongl)))
            (cond
              ((= typ "LINE")
               (setq len (ca:curve-len en)
                     sz  (ca:str (ca:nth 0 xd))
                     lbl (ca:str (ca:nth 1 xd))
                     grp (ca:str (ca:nth 2 xd))
                     mat (ca:str (ca:nth 3 xd))
                     z_raw (ca:num (ca:nth 4 xd))
                     z_mm  (if z_raw (* z_raw z_to_mm) 0.0))
               (if (= grp "") (setq grp (if (= (strcase lay) lay_pl) "PLASTIC" "STEEL")))
               (if (= mat "") (setq mat "-"))
               (if (= sz "")
                 (setq warns (cons (list "ONG1_MISSING_SIZE" (ca:handle en) lay "LINE" (* (/ len unit) 1000.0)) warns))
                 (setq pipes (ca:acc-add pipes (list grp mat lbl sz lay (fix (+ z_mm 0.5))) (* (/ len unit) 1000.0)))))
              ((= typ "INSERT")
               (setq sz   (ca:str (ca:nth 0 xd))
                     lbl  (ca:str (ca:nth 1 xd))
                     grp  (ca:str (ca:nth 2 xd))
                     mat  (ca:str (ca:nth 3 xd))
                     kind (ca:str (ca:nth 4 xd))
                     s2   (ca:str (ca:nth 5 xd))
                     za   (ca:num (ca:nth 6 xd))
                     zb   (ca:num (ca:nth 7 xd)))
               (if (= grp "") (setq grp (if (= (strcase lay) lay_pl) "PLASTIC" "STEEL")))
               (if (= mat "") (setq mat "-"))
               (if (= kind "")
                 (setq warns (cons (list "ONG1_FIT_NO_KIND" (ca:handle en) lay (ca:effname en) 0.0) warns))
                 (progn
                   (foreach part (ca:p1-parts kind sz s2)
                     (setq fits (ca:acc-add fits
                                  (list grp mat (nth 0 part) (nth 1 part) (nth 2 part) lay)
                                  (nth 3 part))))
                   (if (and za zb (> (abs (- za zb)) 1e-6))
                     (progn
                       (setq vlen_mm (* (abs (- za zb)) zf 1000.0)
                             rsz (if (/= s2 "") s2 sz)
                             rg  (if (member (ca:str (ca:nth 8 xd)) '("STEEL" "PLASTIC")) (ca:str (ca:nth 8 xd)) grp)
                             rm  (if (/= (ca:str (ca:nth 9 xd)) "") (ca:str (ca:nth 9 xd)) mat))
                       (setq risers (ca:acc-add risers (list rg rm lbl rsz lay) vlen_mm)))))))))))))
  ;; 2. Phat hien LINE/PLINE thieu XDATA tren cac layer ong
  (if (setq ss (ssget "_X" (list (cons 410 sp) '(0 . "LINE,LWPOLYLINE"))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              ed (entget en) lay (cdr (assoc 8 ed)))
        (if (and (member (strcase lay) ongl)
                 (or (null scope_lay) (= scope_lay "") (wcmatch (strcase lay) (strcase scope_lay)))
                 (not (ca:getxd en "PIPE1_DRAW")))
          (setq warns (cons (list "ONG1_MISSING_XDATA" (ca:handle en) lay (cdr (assoc 0 ed))
                                  (* (/ (ca:curve-len en) unit) 1000.0))
                            warns))))))
  (list pipes risers fits warns unit zu))

;;; ==========================================================================
;;; 4. QUET HE ONG ISOMETRIC (ISO_DRAW)
;;; ==========================================================================
(defun ca:scan-iso (sp / lay_p lay_f ss i en ed typ lay xd sz lbl len bname pf pipes fits warns)
  (regapp "ISO_DRAW")
  (setq lay_p (ca:v '*iso:lay-pipe* "ISO_ONG")
        lay_f (ca:v '*iso:lay-fit*  "ISO_PHUKIEN")
        pipes nil fits nil warns nil)
  (if (setq ss (ssget "_X" (list (cons 410 sp) '(0 . "LINE") (cons 8 lay_p))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              xd (ca:getxd en "ISO_DRAW")
              len (ca:curve-len en)
              sz (ca:str (ca:nth 0 xd))
              lbl (ca:str (ca:nth 1 xd)))
        (if (= sz "")
          (setq warns (cons (list "ISO_MISSING_SIZE" (ca:handle en) lay_p "LINE" len) warns))
          (setq pipes (ca:acc-add pipes (list lbl sz lay_p) len))))))
  (if (setq ss (ssget "_X" (list (cons 410 sp) '(0 . "INSERT") (cons 8 lay_f))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              bname (ca:effname en)
              pf (ca:iso-parse-blk bname))
        (setq fits (ca:acc-add fits (list (nth 0 pf) (nth 1 pf) lay_f) 1))
        (if (= (nth 0 pf) "OTHER")
          (setq warns (cons (list "ISO_UNKNOWN_FIT" (ca:handle en) lay_f bname 0.0) warns))))))
  (list pipes fits warns))

;;; ==========================================================================
;;; 5. QUET HE ONG DIEN CONDUIT & HOP CHIA (BILL_CONDUIT)
;;; ==========================================================================
(defun ca:scan-conduit (sp / ss i en ed typ lay xd sz len bname pb pipes boxes warns)
  (regapp "BILL_CONDUIT")
  (setq pipes nil boxes nil warns nil)
  ;; Ong dien co XDATA BILL_CONDUIT
  (if (setq ss (ssget "_X" (list (cons 410 sp) '(0 . "LINE,LWPOLYLINE") '(-3 ("BILL_CONDUIT")))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              ed (entget en) lay (cdr (assoc 8 ed))
              xd (ca:getxd en "BILL_CONDUIT")
              sz (ca:str (ca:nth 0 xd))
              len (ca:curve-len en))
        (if (= sz "")
          (setq warns (cons (list "CONDUIT_MISSING_SIZE" (ca:handle en) lay (cdr (assoc 0 ed)) len) warns))
          (setq pipes (ca:acc-add pipes (list (strcat "D" sz) lay) len))))))
  ;; Hop chia dien E-HOPCHIA*
  (if (setq ss (ssget "_X" (list (cons 410 sp) '(0 . "INSERT") '(2 . "E-HOPCHIA*"))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              ed (entget en) lay (cdr (assoc 8 ed))
              bname (ca:effname en)
              pb (ca:parse-ebox bname))
        (setq boxes (ca:acc-add boxes (list (nth 0 pb) (nth 1 pb) lay) 1)))))
  ;; Phat hien ong tren layer E-ONGDIEN-* nhung thieu XDATA BILL_CONDUIT
  (if (setq ss (ssget "_X" (list (cons 410 sp) '(0 . "LINE,LWPOLYLINE") '(8 . "E-ONGDIEN-*"))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              ed (entget en) lay (cdr (assoc 8 ed)))
        (if (not (ca:getxd en "BILL_CONDUIT"))
          (setq warns (cons (list "CONDUIT_MISSING_XDATA" (ca:handle en) lay (cdr (assoc 0 ed)) (ca:curve-len en)) warns))))))
  (list pipes boxes warns))

;;; ==========================================================================
;;; FORMAT JSON & XUAT FILE
;;; ==========================================================================
(defun ca:warn-json (w)
  (strcat "{\"code\":" (ca:jstr (nth 0 w))
          ",\"handle\":" (ca:jstr (nth 1 w))
          ",\"layer\":" (ca:jstr (nth 2 w))
          ",\"detail\":" (ca:jstr (nth 3 w))
          ",\"length_mm\":" (ca:jnum (nth 4 w)) "}"))

(defun ca:export-json (out_path systems scope_lay / sp fp r3 r4 r1 ri rc all_warns
                                                    j3p j3r j3f j4s j4r j4f j1p j1r j1f jip jif jcp jcb jw
                                                    k v it)
  (if (or (null out_path) (= out_path "")) (setq out_path (ca:def-path)))
  (setq sp (ca:space) all_warns nil)
  (setq r3 (if (member "PIPE3" systems)   (ca:scan-pipe3 sp scope_lay) nil)
        r4 (if (member "T4" systems)      (ca:scan-t4 sp) nil)
        r1 (if (member "ONG1" systems)    (ca:scan-ong1 sp scope_lay) nil)
        ri (if (member "ISO" systems)     (ca:scan-iso sp) nil)
        rc (if (member "CONDUIT" systems) (ca:scan-conduit sp) nil))

  ;; Chuyen doi tung he sang chuoi JSON object
  (if r3
    (progn
      (foreach it (nth 0 r3)
        (setq k (car it) v (cdr it))
        (setq j3p (cons (strcat "{\"sys\":" (ca:jstr (nth 0 k)) ",\"size\":" (ca:jstr (nth 1 k))
                                ",\"layer\":" (ca:jstr (nth 2 k)) ",\"z_mm\":" (ca:jnum (nth 3 k))
                                ",\"length_mm\":" (ca:jnum v) "}") j3p)))
      (foreach it (nth 1 r3)
        (setq k (car it) v (cdr it))
        (setq j3r (cons (strcat "{\"sys\":" (ca:jstr (nth 0 k)) ",\"size\":" (ca:jstr (nth 1 k))
                                ",\"layer\":" (ca:jstr (nth 2 k)) ",\"length_mm\":" (ca:jnum v) "}") j3r)))
      (foreach it (nth 2 r3)
        (setq k (car it) v (cdr it))
        (setq j3f (cons (strcat "{\"sys\":" (ca:jstr (nth 0 k)) ",\"cat\":" (ca:jstr (nth 1 k))
                                ",\"dir\":" (ca:jstr (nth 2 k)) ",\"size\":" (ca:jstr (ca:dnstr (nth 0 k) (nth 3 k)))
                                ",\"layer\":" (ca:jstr (nth 4 k)) ",\"qty\":" (ca:jnum v) "}") j3f)))
      (setq all_warns (append (nth 3 r3) all_warns))))

  (if r4
    (progn
      (foreach it (nth 0 r4)
        (setq k (car it) v (cdr it))
        (setq j4s (cons (strcat "{\"syst\":" (ca:jstr (nth 0 k)) ",\"width_mm\":" (ca:jnum (nth 1 k))
                                ",\"layer\":" (ca:jstr (nth 2 k)) ",\"z_mm\":" (ca:jnum (nth 3 k))
                                ",\"length_mm\":" (ca:jnum v) "}") j4s)))
      (foreach it (nth 1 r4)
        (setq k (car it) v (cdr it))
        (setq j4r (cons (strcat "{\"syst\":" (ca:jstr (nth 0 k)) ",\"width_mm\":" (ca:jnum (nth 1 k))
                                ",\"layer\":" (ca:jstr (nth 2 k)) ",\"length_mm\":" (ca:jnum v) "}") j4r)))
      (foreach it (nth 2 r4)
        (setq k (car it) v (cdr it))
        (setq j4f (cons (strcat "{\"syst\":" (ca:jstr (nth 0 k)) ",\"kind\":" (ca:jstr (nth 1 k))
                                ",\"w1_mm\":" (ca:jnum (nth 2 k)) ",\"w2_mm\":" (ca:jnum (nth 3 k))
                                ",\"layer\":" (ca:jstr (nth 4 k)) ",\"qty\":" (ca:jnum v) "}") j4f)))
      (setq all_warns (append (nth 3 r4) all_warns))))

  (if r1
    (progn
      (foreach it (nth 0 r1)
        (setq k (car it) v (cdr it))
        (setq j1p (cons (strcat "{\"grp\":" (ca:jstr (nth 0 k)) ",\"mat\":" (ca:jstr (nth 1 k))
                                ",\"label\":" (ca:jstr (nth 2 k)) ",\"size\":" (ca:jstr (ca:dnstr (nth 0 k) (nth 3 k)))
                                ",\"layer\":" (ca:jstr (nth 4 k)) ",\"z_mm\":" (ca:jnum (nth 5 k))
                                ",\"length_mm\":" (ca:jnum v) "}") j1p)))
      (foreach it (nth 1 r1)
        (setq k (car it) v (cdr it))
        (setq j1r (cons (strcat "{\"grp\":" (ca:jstr (nth 0 k)) ",\"mat\":" (ca:jstr (nth 1 k))
                                ",\"label\":" (ca:jstr (nth 2 k)) ",\"size\":" (ca:jstr (ca:dnstr (nth 0 k) (nth 3 k)))
                                ",\"layer\":" (ca:jstr (nth 4 k)) ",\"length_mm\":" (ca:jnum v) "}") j1r)))
      (foreach it (nth 2 r1)
        (setq k (car it) v (cdr it))
        (setq j1f (cons (strcat "{\"grp\":" (ca:jstr (nth 0 k)) ",\"mat\":" (ca:jstr (nth 1 k))
                                ",\"kind\":" (ca:jstr (nth 2 k)) ",\"s1\":" (ca:jstr (ca:dnstr (nth 0 k) (nth 3 k)))
                                ",\"s2\":" (ca:jstr (ca:dnstr (nth 0 k) (nth 4 k))) ",\"layer\":" (ca:jstr (nth 5 k))
                                ",\"qty\":" (ca:jnum v) "}") j1f)))
      (setq all_warns (append (nth 3 r1) all_warns))))

  (if ri
    (progn
      (foreach it (nth 0 ri)
        (setq k (car it) v (cdr it))
        (setq jip (cons (strcat "{\"label\":" (ca:jstr (nth 0 k)) ",\"size\":" (ca:jstr (nth 1 k))
                                ",\"layer\":" (ca:jstr (nth 2 k)) ",\"length_mm\":" (ca:jnum v) "}") jip)))
      (foreach it (nth 1 ri)
        (setq k (car it) v (cdr it))
        (setq jif (cons (strcat "{\"kind\":" (ca:jstr (nth 0 k)) ",\"size\":" (ca:jstr (nth 1 k))
                                ",\"layer\":" (ca:jstr (nth 2 k)) ",\"qty\":" (ca:jnum v) "}") jif)))
      (setq all_warns (append (nth 2 ri) all_warns))))

  (if rc
    (progn
      (foreach it (nth 0 rc)
        (setq k (car it) v (cdr it))
        (setq jcp (cons (strcat "{\"size\":" (ca:jstr (nth 0 k)) ",\"layer\":" (ca:jstr (nth 1 k))
                                ",\"length_mm\":" (ca:jnum v) "}") jcp)))
      (foreach it (nth 1 rc)
        (setq k (car it) v (cdr it))
        (setq jcb (cons (strcat "{\"kind\":" (ca:jstr (nth 0 k)) ",\"size\":" (ca:jstr (nth 1 k))
                                ",\"layer\":" (ca:jstr (nth 2 k)) ",\"qty\":" (ca:jnum v) "}") jcb)))
      (setq all_warns (append (nth 2 rc) all_warns))))

  (foreach it all_warns (setq jw (cons (ca:warn-json it) jw)))

  (setq fp (open out_path "w"))
  (if fp
    (progn
      (write-line "{" fp)
      (write-line (strcat "  \"meta\": {\"drawing\":" (ca:jstr (getvar "DWGNAME"))
                          ",\"path\":" (ca:jstr (getvar "DWGPREFIX"))
                          ",\"space\":" (ca:jstr sp)
                          ",\"insunits\":" (ca:jnum (getvar "INSUNITS"))
                          ",\"insunits_name\":" (ca:jstr (ca:insunits-name (getvar "INSUNITS")))
                          ",\"clayer\":" (ca:jstr (getvar "CLAYER"))
                          ",\"scope_layer\":" (ca:jstr (if scope_lay scope_lay ""))
                          ",\"systems\":" (ca:jarr-str systems) "},") fp)
      (write-line "  \"pipe3\": {" fp)
      (write-line "    \"pipes\":" fp)    (ca:write-arr fp (reverse j3p)) (write-line "," fp)
      (write-line "    \"risers\":" fp)   (ca:write-arr fp (reverse j3r)) (write-line "," fp)
      (write-line "    \"fittings\":" fp) (ca:write-arr fp (reverse j3f))
      (write-line "  }," fp)
      (write-line "  \"t4_tray\": {" fp)
      (write-line "    \"straights\":" fp) (ca:write-arr fp (reverse j4s)) (write-line "," fp)
      (write-line "    \"risers\":" fp)    (ca:write-arr fp (reverse j4r)) (write-line "," fp)
      (write-line "    \"fittings\":" fp)  (ca:write-arr fp (reverse j4f))
      (write-line "  }," fp)
      (write-line "  \"ong1\": {" fp)
      (write-line "    \"pipes\":" fp)    (ca:write-arr fp (reverse j1p)) (write-line "," fp)
      (write-line "    \"risers\":" fp)   (ca:write-arr fp (reverse j1r)) (write-line "," fp)
      (write-line "    \"fittings\":" fp) (ca:write-arr fp (reverse j1f))
      (write-line "  }," fp)
      (write-line "  \"iso\": {" fp)
      (write-line "    \"pipes\":" fp)    (ca:write-arr fp (reverse jip)) (write-line "," fp)
      (write-line "    \"fittings\":" fp) (ca:write-arr fp (reverse jif))
      (write-line "  }," fp)
      (write-line "  \"conduit\": {" fp)
      (write-line "    \"pipes\":" fp) (ca:write-arr fp (reverse jcp)) (write-line "," fp)
      (write-line "    \"boxes\":" fp) (ca:write-arr fp (reverse jcb))
      (write-line "  }," fp)
      (write-line "  \"warnings\":" fp) (ca:write-arr fp (reverse jw))
      (write-line "}" fp)
      (close fp)
      out_path)
    nil))

;;; ---------------- API CONG KHAI CHO MCP ----------------
(defun cadai:boq-all (out_path scope_lay)
  (ca:export-json out_path '("PIPE3" "T4" "ONG1" "ISO" "CONDUIT") scope_lay))

(defun cadai:boq-pipe3 (out_path scope_lay)
  (ca:export-json out_path '("PIPE3") scope_lay))

(defun cadai:boq-t4 (out_path)
  (ca:export-json out_path '("T4") nil))

(defun cadai:boq-ong1 (out_path scope_lay)
  (ca:export-json out_path '("ONG1") scope_lay))

(defun cadai:boq-iso (out_path)
  (ca:export-json out_path '("ISO") nil))

(defun cadai:boq-conduit (out_path)
  (ca:export-json out_path '("CONDUIT") nil))

;;; ---------------- HIGHLIGHT DOI TUONG THIEU DATA ----------------
(defun cadai:clear-highlights ( / sp ss i)
  (setq sp (ca:space))
  (if (setq ss (ssget "_X" (list '(0 . "CIRCLE,TEXT") (cons 8 *ca:hl-lay*) (cons 410 sp))))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (entdel (ssname ss i))
        (setq i (1+ i)))))
  T)

(defun cadai:highlight-missing (handles color_idx / sp h en ed typ p a b rad cnt)
  (setq sp (ca:space) cnt 0
        color_idx (if (numberp color_idx) color_idx 1)
        rad (max 250.0 (* 0.015 (getvar "VIEWSIZE"))))
  (cadai:clear-highlights)
  (if (not (tblsearch "LAYER" *ca:hl-lay*))
    (entmake (list '(0 . "LAYER") '(100 . "AcDbSymbolTableRecord")
                   '(100 . "AcDbLayerTableRecord")
                   (cons 2 *ca:hl-lay*) '(70 . 0) (cons 62 color_idx)
                   '(6 . "Continuous") '(290 . 0))))
  (foreach h handles
    (if (and (setq en (handent h)) (setq ed (entget en)))
      (progn
        (setq typ (cdr (assoc 0 ed)) p nil)
        (cond
          ((= typ "LINE")
           (setq a (cdr (assoc 10 ed)) b (cdr (assoc 11 ed))
                 p (list (/ (+ (car a) (car b)) 2.0) (/ (+ (cadr a) (cadr b)) 2.0) 0.0)))
          ((= typ "MLINE")
           (setq a (cdr (assoc 11 ed)))
           (if a (setq p (list (car a) (cadr a) 0.0))))
          ((= typ "LWPOLYLINE")
           (setq a (cdr (assoc 10 ed)))
           (if a (setq p (list (car a) (cadr a) 0.0))))
          ((= typ "INSERT")
           (setq a (cdr (assoc 10 ed)))
           (if a (setq p (list (car a) (cadr a) 0.0)))))
        (if p
          (progn
            (entmake (list '(0 . "CIRCLE") (cons 410 sp) (cons 8 *ca:hl-lay*)
                           (cons 10 p) (cons 40 rad)))
            (entmake (list '(0 . "TEXT") (cons 410 sp) (cons 8 *ca:hl-lay*)
                           (cons 10 (list (+ (car p) (* 1.1 rad)) (cadr p) 0.0))
                           (cons 40 (* 0.4 rad)) '(1 . "CAN KIEM TRA (THIEU XDATA)")))
            (setq cnt (1+ cnt)))))))
  cnt)

;;; ---------------- KIEM TRA TRANG THAI NAP BO LISP ----------------
(defun cadai:check-loaded (out_path / fp)
  (if (or (null out_path) (= out_path ""))
    (setq out_path (strcat (getvar "TEMPPREFIX") "cadai_status.json")))
  (setq fp (open out_path "w"))
  (if fp
    (progn
      (write-line
        (strcat "{\"boq_bridge\":true"
                ",\"draw_bridge\":" (ca:jbool (not (null cadai:draw-ong1)))
                ",\"pipe3_xdata\":" (ca:jbool (not (null PX_SET)))
                ",\"pipe_utils\":"  (ca:jbool (not (null FAST_DRAW_MLINE)))
                ",\"qq1_steel\":"   (ca:jbool (not (null C:qq1)))
                ",\"qq2_pvc\":"     (ca:jbool (not (null C:qq2)))
                ",\"qq3_ppr\":"     (ca:jbool (not (null C:qq3)))
                ",\"qq4_hdpe\":"    (ca:jbool (not (null C:qq4)))
                ",\"t4_tray\":"     (ca:jbool (not (null c:t4)))
                ",\"ong1net\":"     (ca:jbool (not (null c:ONG1)))
                ",\"iso_draw\":"    (ca:jbool (not (null c:ISO)))
                ",\"conduit_ee\":"  (ca:jbool (not (null c:EE)))
                ",\"conduit_chb\":" (ca:jbool (not (null c:CHB)))
                "}")
        fp)
      (close fp)
      out_path)
    nil))

;;; ---------------- LENH TEST THU CONG TRONG CAD ----------------
(defun C:CADAI_BOQ_EXPORT ( / p)
  (setq p (cadai:boq-all nil nil))
  (if p
    (princ (strcat "\n[Cad AI Connect] Da xuat JSON BOQ thanh cong: " p))
    (princ "\n[Cad AI Connect] Loi ghi file JSON BOQ."))
  (princ))

(defun C:CADAI_CLEAR_HL ()
  (cadai:clear-highlights)
  (princ "\n[Cad AI Connect] Da xoa danh dau kiem tra tren layer CADAI_AUDIT_HL.")
  (princ))

;;; ==========================================================================
;;; 6. QUET BAN VE THO (KHONG XDATA / KHONG MLINE / KHONG BLOCK)
;;; Xuat LINE, LWPOLYLINE (tach doan), ARC, CIRCLE, TEXT/MTEXT, INSERT thuong
;;; de Python MEP Engine nhan dien ong 1/2/3 net, do be rong, khop nhan & dem PK
;;; ==========================================================================
(defun ca:clean-mtext (s / i n ch out in_fmt)
  ;; Lam sach ma dinh dang co ban cua MTEXT: \P -> space, {\f...;ABC} -> ABC
  (setq s (ca:str s) i 1 n (strlen s) out "" in_fmt nil)
  (while (<= i n)
    (setq ch (substr s i 1))
    (cond
      ((and (= ch "\\") (< i n))
       (setq ch (substr s (1+ i) 1))
       (cond
         ((or (= ch "P") (= ch "p")) (setq out (strcat out " ") i (+ i 2)))
         ((member ch '("f" "F" "C" "c" "H" "h" "W" "w" "Q" "q" "T" "t" "A" "a" "p"))
          (setq in_fmt T i (+ i 2))
          (while (and (<= i n) (/= (substr s i 1) ";")) (setq i (1+ i)))
          (if (<= i n) (setq i (1+ i)))
          (setq in_fmt nil))
         (t (setq i (+ i 2)))))
      ((or (= ch "{") (= ch "}")) (setq i (1+ i)))
      (t (setq out (strcat out ch) i (1+ i)))))
  (vl-string-trim " " out))

(defun ca:layer-lt (lay / tbl)
  (if (and lay (setq tbl (tblsearch "LAYER" lay)))
    (ca:str (cdr (assoc 6 tbl)))
    "Continuous"))

(defun ca:ent-lt (ed / lt)
  (setq lt (cdr (assoc 6 ed)))
  (if (or (null lt) (= (strcase lt) "BYLAYER"))
    (ca:layer-lt (cdr (assoc 8 ed)))
    lt))

(defun ca:ent-col (ed / c lay tbl)
  (setq c (cdr (assoc 62 ed)))
  (if (and c (/= c 256))
    c
    (if (and (setq lay (cdr (assoc 8 ed))) (setq tbl (tblsearch "LAYER" lay)))
      (abs (cdr (assoc 62 tbl)))
      7)))

(defun ca:line-json (h lay lt col p1 p2 src / dx dy l)
  (setq dx (- (car p2) (car p1)) dy (- (cadr p2) (cadr p1))
        l  (sqrt (+ (* dx dx) (* dy dy))))
  (strcat "{\"h\":" (ca:jstr h) ",\"lay\":" (ca:jstr lay) ",\"lt\":" (ca:jstr lt)
          ",\"col\":" (ca:jnum col) ",\"src\":" (ca:jstr src)
          ",\"x1\":" (ca:jnum (car p1)) ",\"y1\":" (ca:jnum (cadr p1))
          ",\"x2\":" (ca:jnum (car p2)) ",\"y2\":" (ca:jnum (cadr p2))
          ",\"len\":" (ca:jnum l) "}"))

(defun ca:bulge-arc-json (h lay p1 p2 b / dx dy chord sgn r_abs ang12 mid_x mid_y
                                          theta dist_c nx ny cx cy a1 a2 tmp)
  ;; Chuyen doan LWPOLYLINE co bulge (cong) sang ARC JSON de nhan dien van 1 net (Solenoid, Butterfly...)
  (setq dx (- (car p2) (car p1))
        dy (- (cadr p2) (cadr p1))
        chord (sqrt (+ (* dx dx) (* dy dy))))
  (if (and (> chord 1e-4) (> (abs b) 0.05))
    (progn
      (setq theta (* 4.0 (atan (abs b)))
            r_abs (/ chord (* 2.0 (sin (* 0.5 theta))))
            sgn   (if (> b 0.0) 1.0 -1.0)
            dist_c (* r_abs (cos (* 0.5 theta)))
            mid_x (* 0.5 (+ (car p1) (car p2)))
            mid_y (* 0.5 (+ (cadr p1) (cadr p2)))
            nx (/ (- dy) chord)
            ny (/ dx chord)
            cx (+ mid_x (* sgn dist_c nx))
            cy (+ mid_y (* sgn dist_c ny))
            a1 (* 180.0 (/ (angle (list cx cy) p1) pi))
            a2 (* 180.0 (/ (angle (list cx cy) p2) pi)))
      (if (< b 0.0)
        (setq tmp a1 a1 a2 a2 tmp))
      (strcat "{\"h\":" (ca:jstr h) ",\"lay\":" (ca:jstr lay)
              ",\"cx\":" (ca:jnum cx) ",\"cy\":" (ca:jnum cy)
              ",\"r\":" (ca:jnum r_abs) ",\"a1\":" (ca:jnum a1) ",\"a2\":" (ca:jnum a2) "}"))))

(defun cadai:scan-raw (out_path scope_lay / sp flt ss i en ed typ lay lt col h p1 p2
                                            pts bls closed is_arc c r a1 a2 txt pt rot th
                                            bname has_xd msc mpts mlen b_arc xd_app
                                            jlines jmlines jarcs jcircs jtexts jblks jxdrefs fp)
  (if (or (null out_path) (= out_path ""))
    (setq out_path (strcat (getvar "TEMPPREFIX") "cadai_raw.json")))
  (setq sp (ca:space)
        jlines nil jmlines nil jarcs nil jcircs nil jtexts nil jblks nil jxdrefs nil)
  (setq flt (list (cons 410 sp) '(0 . "LINE,LWPOLYLINE,MLINE,ARC,CIRCLE,TEXT,MTEXT,INSERT")))
  (if (and scope_lay (/= scope_lay ""))
    (setq flt (append flt (list (cons 8 scope_lay)))))

  (if (setq ss (ssget "_X" flt))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en  (ssname ss i) i (1+ i)
              ed  (entget en '("PIPE3_DRAW" "T4_TRAY" "PIPE1_DRAW" "ISO_DRAW" "BILL_CONDUIT"))
              typ (cdr (assoc 0 ed))
              lay (cdr (assoc 8 ed))
              h   (cdr (assoc 5 ed))
              has_xd (not (null (assoc -3 ed)))
              xd_app (if has_xd (ca:str (caar (cdr (assoc -3 ed)))) ""))
        ;; Bo qua layer danh dau kiem toan cua chinh Cad AI Connect
        (if (and (/= (strcase lay) (strcase *ca:hl-lay*))
                 (/= (strcase lay) "TKONG_THIEU_DATA")
                 (/= (strcase lay) "PX3_THONGKE"))
          (cond
            ((and (= typ "LINE") (not has_xd))
             (setq p1 (cdr (assoc 10 ed)) p2 (cdr (assoc 11 ed)))
             (if (> (distance (list (car p1) (cadr p1)) (list (car p2) (cadr p2))) 0.15)
               (setq jlines (cons (ca:line-json h lay (ca:ent-lt ed) (ca:ent-col ed) p1 p2 "LINE") jlines))))

            ((and (= typ "MLINE") (not has_xd))
             (setq msc (abs (if (assoc 40 ed) (cdr (assoc 40 ed)) 0.0))
                   col (ca:ent-col ed)
                   mpts nil)
             (foreach it ed
               (if (= (car it) 11)
                 (setq mpts (cons (list (cadr it) (caddr it)) mpts))))
             (setq mpts (reverse mpts))
             (while (cadr mpts)
               (setq p1 (car mpts) p2 (cadr mpts)
                     mlen (distance p1 p2))
               (if (> mlen 0.5)
                 (setq jmlines (cons (strcat "{\"h\":" (ca:jstr h) ",\"lay\":" (ca:jstr lay)
                                             ",\"col\":" (ca:jnum col) ",\"scale\":" (ca:jnum msc)
                                             ",\"x1\":" (ca:jnum (car p1)) ",\"y1\":" (ca:jnum (cadr p1))
                                             ",\"x2\":" (ca:jnum (car p2)) ",\"y2\":" (ca:jnum (cadr p2))
                                             ",\"len\":" (ca:jnum mlen) "}")
                                     jmlines)))
               (setq mpts (cdr mpts))))

            ((and (= typ "LWPOLYLINE") (not has_xd))
             (setq lt (ca:ent-lt ed) col (ca:ent-col ed)
                   pts nil bls nil
                   closed (= 1 (logand 1 (if (assoc 70 ed) (cdr (assoc 70 ed)) 0))))
             (foreach it ed
               (cond
                 ((= (car it) 10) (setq pts (cons (list (cadr it) (caddr it)) pts) bls (cons 0.0 bls)))
                 ((= (car it) 42) (if bls (setq bls (cons (cdr it) (cdr bls)))))))
             (setq pts (reverse pts) bls (reverse bls))
             (if (and closed (> (length pts) 2))
               (setq pts (append pts (list (car pts))) bls (append bls (list 0.0))))
             (if (and closed (= (length pts) 3) bls (> (abs (car bls)) 0.9))
               ;; LWPOLYLINE 2 dinh khep kin bulge=1 (hinh tron dac / cham van buom 1 net) -> xuat CIRCLE
               (progn
                 (setq p1 (nth 0 pts) p2 (nth 1 pts)
                       c (list (* 0.5 (+ (car p1) (car p2))) (* 0.5 (+ (cadr p1) (cadr p2))))
                       r (* 0.5 (distance p1 p2)))
                 (if (> r 0.05)
                   (setq jcircs (cons (strcat "{\"h\":" (ca:jstr h) ",\"lay\":" (ca:jstr lay)
                                              ",\"cx\":" (ca:jnum (car c)) ",\"cy\":" (ca:jnum (cadr c))
                                              ",\"r\":" (ca:jnum r) "}")
                                      jcircs))))
               (while (cadr pts)
                 (setq p1 (car pts) p2 (cadr pts)
                       is_arc (and bls (> (abs (car bls)) 0.05)))
                 (cond
                   (is_arc
                    (if (setq b_arc (ca:bulge-arc-json h lay p1 p2 (car bls)))
                      (setq jarcs (cons b_arc jarcs))))
                   ((> (distance p1 p2) 0.15)
                    (setq jlines (cons (ca:line-json h lay lt col p1 p2 "PLINE") jlines))))
                 (setq pts (cdr pts) bls (if bls (cdr bls) nil)))))

            ((= typ "ARC")
             (setq c (cdr (assoc 10 ed)) r (cdr (assoc 40 ed))
                   a1 (* 180.0 (/ (cdr (assoc 50 ed)) pi))
                   a2 (* 180.0 (/ (cdr (assoc 51 ed)) pi)))
             (setq jarcs (cons (strcat "{\"h\":" (ca:jstr h) ",\"lay\":" (ca:jstr lay)
                                       ",\"cx\":" (ca:jnum (car c)) ",\"cy\":" (ca:jnum (cadr c))
                                       ",\"r\":" (ca:jnum r) ",\"a1\":" (ca:jnum a1) ",\"a2\":" (ca:jnum a2) "}")
                               jarcs)))

            ((= typ "CIRCLE")
             (setq c (cdr (assoc 10 ed)) r (cdr (assoc 40 ed)))
             (setq jcircs (cons (strcat "{\"h\":" (ca:jstr h) ",\"lay\":" (ca:jstr lay)
                                        ",\"cx\":" (ca:jnum (car c)) ",\"cy\":" (ca:jnum (cadr c))
                                        ",\"r\":" (ca:jnum r) "}")
                                jcircs)))

            ((member typ '("TEXT" "MTEXT"))
             (setq pt (cdr (assoc 10 ed))
                   th (if (assoc 40 ed) (cdr (assoc 40 ed)) 100.0)
                   rot (if (assoc 50 ed) (* 180.0 (/ (cdr (assoc 50 ed)) pi)) 0.0)
                   txt "")
             (foreach it ed
               (if (or (= (car it) 3) (= (car it) 1))
                 (setq txt (strcat txt (cdr it)))))
             (setq txt (if (= typ "MTEXT") (ca:clean-mtext txt) (vl-string-trim " " txt)))
             (if (/= txt "")
               (setq jtexts (cons (strcat "{\"h\":" (ca:jstr h) ",\"lay\":" (ca:jstr lay)
                                          ",\"x\":" (ca:jnum (car pt)) ",\"y\":" (ca:jnum (cadr pt))
                                          ",\"rot\":" (ca:jnum rot) ",\"th\":" (ca:jnum th) ",\"col\":" (ca:jnum (ca:ent-col ed))
                                          ",\"text\":" (ca:jstr txt) "}")
                                  jtexts))))

            ((and (= typ "INSERT") (not has_xd))
             (setq pt (cdr (assoc 10 ed))
                   rot (if (assoc 50 ed) (* 180.0 (/ (cdr (assoc 50 ed)) pi)) 0.0)
                   bname (ca:effname en))
             (if (and bname (/= bname ""))
               (setq jblks (cons (strcat "{\"h\":" (ca:jstr h) ",\"lay\":" (ca:jstr lay)
                                         ",\"name\":" (ca:jstr bname)
                                         ",\"x\":" (ca:jnum (car pt)) ",\"y\":" (ca:jnum (cadr pt))
                                         ",\"rot\":" (ca:jnum rot) "}")
                                 jblks))))

            ;; Luu hinh hoc cua doi tuong CO XDATA vao xd_refs (KHONG dem trung) de:
            ;;  1) Suy kich thuoc cho van/phu kien khong XDATA nam tren ong co XDATA
            ;;  2) Doi chieu cheo chieu dai & be rong MLINE/LINE do truc tiep vs XDATA
            ((and (= typ "LINE") has_xd)
             (setq p1 (cdr (assoc 10 ed)) p2 (cdr (assoc 11 ed))
                   mlen (distance (list (car p1) (cadr p1)) (list (car p2) (cadr p2))))
             (if (> mlen 0.5)
               (setq jxdrefs (cons (strcat "{\"h\":" (ca:jstr h) ",\"typ\":\"LINE\",\"app\":" (ca:jstr xd_app)
                                           ",\"lay\":" (ca:jstr lay) ",\"scale\":0"
                                           ",\"x1\":" (ca:jnum (car p1)) ",\"y1\":" (ca:jnum (cadr p1))
                                           ",\"x2\":" (ca:jnum (car p2)) ",\"y2\":" (ca:jnum (cadr p2))
                                           ",\"len\":" (ca:jnum mlen) "}")
                                   jxdrefs))))

            ((and (= typ "MLINE") has_xd)
             (setq msc (abs (if (assoc 40 ed) (cdr (assoc 40 ed)) 0.0))
                   mpts nil)
             (foreach it ed
               (if (= (car it) 11)
                 (setq mpts (cons (list (cadr it) (caddr it)) mpts))))
             (setq mpts (reverse mpts))
             (while (cadr mpts)
               (setq p1 (car mpts) p2 (cadr mpts)
                     mlen (distance p1 p2))
               (if (> mlen 0.5)
                 (setq jxdrefs (cons (strcat "{\"h\":" (ca:jstr h) ",\"typ\":\"MLINE\",\"app\":" (ca:jstr xd_app)
                                             ",\"lay\":" (ca:jstr lay) ",\"scale\":" (ca:jnum msc)
                                             ",\"x1\":" (ca:jnum (car p1)) ",\"y1\":" (ca:jnum (cadr p1))
                                             ",\"x2\":" (ca:jnum (car p2)) ",\"y2\":" (ca:jnum (cadr p2))
                                             ",\"len\":" (ca:jnum mlen) "}")
                                     jxdrefs)))
               (setq mpts (cdr mpts))))

            ((and (= typ "INSERT") has_xd)
             (setq pt (cdr (assoc 10 ed))
                   bname (ca:effname en))
             (if (and bname (/= bname ""))
               (setq jxdrefs (cons (strcat "{\"h\":" (ca:jstr h) ",\"typ\":\"INSERT\",\"app\":" (ca:jstr xd_app)
                                           ",\"lay\":" (ca:jstr lay) ",\"name\":" (ca:jstr bname)
                                           ",\"x\":" (ca:jnum (car pt)) ",\"y\":" (ca:jnum (cadr pt)) "}")
                                   jxdrefs)))))))))

  (setq fp (open out_path "w"))
  (if fp
    (progn
      (write-line "{" fp)
      (write-line (strcat "  \"meta\": {\"drawing\":" (ca:jstr (getvar "DWGNAME"))
                          ",\"path\":" (ca:jstr (getvar "DWGPREFIX"))
                          ",\"space\":" (ca:jstr sp)
                          ",\"insunits\":" (ca:jnum (getvar "INSUNITS"))
                          ",\"insunits_name\":" (ca:jstr (ca:insunits-name (getvar "INSUNITS")))
                          ",\"clayer\":" (ca:jstr (getvar "CLAYER"))
                          ",\"scope_layer\":" (ca:jstr (if scope_lay scope_lay "")) "},") fp)
      (write-line "  \"lines\":" fp)   (ca:write-arr fp (reverse jlines)) (write-line "," fp)
      (write-line "  \"mlines\":" fp)  (ca:write-arr fp (reverse jmlines)) (write-line "," fp)
      (write-line "  \"arcs\":" fp)    (ca:write-arr fp (reverse jarcs))  (write-line "," fp)
      (write-line "  \"circles\":" fp) (ca:write-arr fp (reverse jcircs)) (write-line "," fp)
      (write-line "  \"texts\":" fp)   (ca:write-arr fp (reverse jtexts)) (write-line "," fp)
      (write-line "  \"blocks\":" fp)  (ca:write-arr fp (reverse jblks)) (write-line "," fp)
      (write-line "  \"xd_refs\":" fp) (ca:write-arr fp (reverse jxdrefs))
      (write-line "}" fp)
      (close fp)
      out_path)
    nil))

(defun C:CADAI_RAW_EXPORT ( / p)
  (setq p (cadai:scan-raw nil nil))
  (if p
    (princ (strcat "\n[Cad AI Connect] Da xuat JSON ban ve tho (khong XDATA): " p))
    (princ "\n[Cad AI Connect] Loi ghi file JSON ban ve tho."))
  (princ))

;;; ==========================================================================
;;; 7. QUET HE LUOI TRUC KET CAU (GRIDS / AXES) CHO AUTOCAD & ZWCAD
;;; Xuat:
;;;   - attrib_blocks: Block co ATTRIB ngan (VD: '축열기호', 'GRID*', 'AXIS*', 'TRUC*')
;;;   - texts        : TEXT/MTEXT ngan (1..6 ky tu) co the la nhan truc
;;;   - circles      : CIRCLE tren layer truc hoac co ban kinh >= 40 chua nhan truc
;;;   - lines        : LINE dai >= 1000 tren layer truc (*AXIS*,*GRID*,*TRUC*,*BUBL*)
;;; ==========================================================================
(defun ca:grid-lay-p (lay / u)
  (setq u (strcase (ca:str lay)))
  (or (wcmatch u "*AXIS*") (wcmatch u "*GRID*") (wcmatch u "*TRUC*") (wcmatch u "*BUBL*")))

(defun ca:read-attribs (en / sub ed typ tag val pt out)
  (setq sub (entnext en) out nil)
  (while (and sub (setq ed (entget sub)) (/= (setq typ (cdr (assoc 0 ed))) "SEQEND"))
    (if (= typ "ATTRIB")
      (progn
        (setq tag (ca:str (cdr (assoc 2 ed)))
              val (vl-string-trim " " (ca:str (cdr (assoc 1 ed))))
              pt  (cdr (assoc 10 ed)))
        (if (/= val "")
          (setq out (cons (list tag val (car pt) (cadr pt)) out)))))
    (setq sub (entnext sub)))
  (reverse out))

(defun cadai:scan-grids (out_path scope_lay / sp flt ss i en ed typ lay h pt rot bname
                                              attrs a_json first_a has_short txt
                                              c r p1 p2 l_len match_t tp
                                              jblks jtexts jcircs jlines tpts fp)
  (if (or (null out_path) (= out_path ""))
    (setq out_path (strcat (getvar "TEMPPREFIX") "cadai_grids.json")))
  (setq sp (ca:space)
        jblks nil jtexts nil jcircs nil jlines nil tpts nil)

  ;; 1. Quet tat ca Block co thuoc tinh (INSERT 66=1)
  (setq flt (list (cons 410 sp) '(0 . "INSERT") '(66 . 1)))
  (if (and scope_lay (/= scope_lay ""))
    (setq flt (append flt (list (cons 8 scope_lay)))))
  (if (setq ss (ssget "_X" flt))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              ed (entget en)
              lay (cdr (assoc 8 ed))
              h (cdr (assoc 5 ed))
              pt (cdr (assoc 10 ed))
              rot (if (assoc 50 ed) (* 180.0 (/ (cdr (assoc 50 ed)) pi)) 0.0)
              bname (ca:effname en)
              attrs (ca:read-attribs en)
              has_short nil)
        (foreach a attrs
          (if (<= (strlen (nth 1 a)) 6) (setq has_short T)))
        (if (and has_short bname (/= bname ""))
          (progn
            (setq a_json "[" first_a T)
            (foreach a attrs
              (setq a_json (strcat a_json (if first_a "" ",")
                                   "{\"tag\":" (ca:jstr (nth 0 a))
                                   ",\"val\":" (ca:jstr (nth 1 a))
                                   ",\"tx\":" (ca:jnum (nth 2 a))
                                   ",\"ty\":" (ca:jnum (nth 3 a)) "}")
                    first_a nil))
            (setq a_json (strcat a_json "]"))
            (setq jblks (cons (strcat "{\"h\":" (ca:jstr h)
                                      ",\"lay\":" (ca:jstr lay)
                                      ",\"name\":" (ca:jstr bname)
                                      ",\"x\":" (ca:jnum (car pt))
                                      ",\"y\":" (ca:jnum (cadr pt))
                                      ",\"rot\":" (ca:jnum rot)
                                      ",\"attrs\":" a_json "}")
                              jblks)))))))

  ;; 2. Quet TEXT/MTEXT ngan (1..6 ky tu)
  (setq flt (list (cons 410 sp) '(0 . "TEXT,MTEXT")))
  (if (and scope_lay (/= scope_lay ""))
    (setq flt (append flt (list (cons 8 scope_lay)))))
  (if (setq ss (ssget "_X" flt))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              ed (entget en)
              typ (cdr (assoc 0 ed))
              lay (cdr (assoc 8 ed))
              h (cdr (assoc 5 ed))
              pt (if (and (= typ "TEXT") (assoc 11 ed)
                          (or (/= (if (assoc 72 ed) (cdr (assoc 72 ed)) 0) 0)
                              (/= (if (assoc 73 ed) (cdr (assoc 73 ed)) 0) 0)))
                   (cdr (assoc 11 ed))
                   (cdr (assoc 10 ed)))
              txt "")
        (foreach it ed
          (if (or (= (car it) 3) (= (car it) 1))
            (setq txt (strcat txt (cdr it)))))
        (setq txt (if (= typ "MTEXT") (ca:clean-mtext txt) (vl-string-trim " " txt)))
        (if (and (>= (strlen txt) 1) (<= (strlen txt) 6))
          (progn
            (setq tpts (cons (list (car pt) (cadr pt)) tpts))
            (setq jtexts (cons (strcat "{\"h\":" (ca:jstr h)
                                       ",\"lay\":" (ca:jstr lay)
                                       ",\"x\":" (ca:jnum (car pt))
                                       ",\"y\":" (ca:jnum (cadr pt))
                                       ",\"text\":" (ca:jstr txt) "}")
                               jtexts)))))))

  ;; 3. Quet CIRCLE (tren layer truc hoac R>=40 chua 1 trong cac TEXT ngan o tren)
  (setq flt (list (cons 410 sp) '(0 . "CIRCLE")))
  (if (and scope_lay (/= scope_lay ""))
    (setq flt (append flt (list (cons 8 scope_lay)))))
  (if (setq ss (ssget "_X" flt))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              ed (entget en)
              lay (cdr (assoc 8 ed))
              h (cdr (assoc 5 ed))
              c (cdr (assoc 10 ed))
              r (cdr (assoc 40 ed))
              match_t (ca:grid-lay-p lay))
        (if (and (not match_t) (>= r 40.0) tpts)
          (foreach tp tpts
            (if (and (not match_t)
                     (<= (distance (list (car c) (cadr c)) tp) (* 1.35 r)))
              (setq match_t T))))
        (if (and match_t (>= r 10.0))
          (setq jcircs (cons (strcat "{\"h\":" (ca:jstr h)
                                     ",\"lay\":" (ca:jstr lay)
                                     ",\"cx\":" (ca:jnum (car c))
                                     ",\"cy\":" (ca:jnum (cadr c))
                                     ",\"r\":" (ca:jnum r) "}")
                             jcircs))))))

  ;; 4. Quet LINE dai tren layer truc de bat chinh xac toa do duong truc
  (setq flt (list (cons 410 sp) '(0 . "LINE")))
  (if (and scope_lay (/= scope_lay ""))
    (setq flt (append flt (list (cons 8 scope_lay)))))
  (if (setq ss (ssget "_X" flt))
    (progn
      (setq i 0)
      (while (< i (sslength ss))
        (setq en (ssname ss i) i (1+ i)
              ed (entget en)
              lay (cdr (assoc 8 ed)))
        (if (or (ca:grid-lay-p lay) (and scope_lay (/= scope_lay "")))
          (progn
            (setq p1 (cdr (assoc 10 ed)) p2 (cdr (assoc 11 ed))
                  l_len (distance (list (car p1) (cadr p1)) (list (car p2) (cadr p2))))
            (if (>= l_len 1000.0)
              (setq jlines (cons (strcat "{\"lay\":" (ca:jstr lay)
                                         ",\"x1\":" (ca:jnum (car p1))
                                         ",\"y1\":" (ca:jnum (cadr p1))
                                         ",\"x2\":" (ca:jnum (car p2))
                                         ",\"y2\":" (ca:jnum (cadr p2)) "}")
                                 jlines))))))))

  (setq fp (open out_path "w"))
  (if fp
    (progn
      (write-line "{" fp)
      (write-line (strcat "  \"meta\": {\"drawing\":" (ca:jstr (getvar "DWGNAME"))
                          ",\"path\":" (ca:jstr (getvar "DWGPREFIX"))
                          ",\"space\":" (ca:jstr sp)
                          ",\"insunits\":" (ca:jnum (getvar "INSUNITS"))
                          ",\"insunits_name\":" (ca:jstr (ca:insunits-name (getvar "INSUNITS")))
                          ",\"scope_layer\":" (ca:jstr (if scope_lay scope_lay "")) "},") fp)
      (write-line "  \"attrib_blocks\":" fp) (ca:write-arr fp (reverse jblks))  (write-line "," fp)
      (write-line "  \"texts\":" fp)         (ca:write-arr fp (reverse jtexts)) (write-line "," fp)
      (write-line "  \"circles\":" fp)       (ca:write-arr fp (reverse jcircs)) (write-line "," fp)
      (write-line "  \"lines\":" fp)         (ca:write-arr fp (reverse jlines))
      (write-line "}" fp)
      (close fp)
      out_path)
    nil))

(defun C:CADAI_GRID_SCAN ( / p)
  (setq p (cadai:scan-grids nil nil))
  (if p
    (princ (strcat "\n[Cad AI Connect] Da xuat JSON he luoi truc ket cau: " p))
    (princ "\n[Cad AI Connect] Loi ghi file JSON he luoi truc."))
  (princ))

(princ "\n[Cad AI Connect] cadai_boq_bridge.lsp da nap. Lenh: CADAI_BOQ_EXPORT, CADAI_CLEAR_HL.")
(princ)
