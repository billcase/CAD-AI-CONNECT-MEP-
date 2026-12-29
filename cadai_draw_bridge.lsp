;;; ==========================================================================
;;; cadai_draw_bridge.lsp - Cau noi ve khong hop thoai cho Cad AI Connect
;;; Tuong thich: AutoCAD & ZWCAD. Moi lan goi duoc boc 1 buoc UNDO duy nhat.
;;; Ho tro 5 he MEP va gan day du XDATA de thong ke chinh xac 100%:
;;;   1. (cadai:draw-pipe3 sys dn pts z_mm tee_mode)     -> MLINE + XDATA PIPE3_DRAW
;;;   2. (cadai:draw-t4 syst width_mm elev_mm pts)       -> T4 blocks + XDATA T4_TRAY
;;;   3. (cadai:draw-ong1 pts size label grp mat z_val)  -> ONG1 lines/fittings + XDATA PIPE1_DRAW
;;;   4. (cadai:draw-iso pts size label)                 -> ISO lines/fittings + XDATA ISO_DRAW
;;;   5. (cadai:draw-conduit pts size_int insert_boxes)  -> Conduit PLINE + XDATA BILL_CONDUIT + CHB
;;; ==========================================================================
(vl-load-com)

(defun cd:undo-begin ( / doc)
  (setq doc (vla-get-ActiveDocument (vlax-get-acad-object)))
  (vl-catch-all-apply 'vla-StartUndoMark (list doc))
  doc)

(defun cd:undo-end (doc)
  (if doc (vl-catch-all-apply 'vla-EndUndoMark (list doc))))

(defun cd:write-res (out_path ok msg cnt / fp)
  (if (and out_path (/= out_path ""))
    (if (setq fp (open out_path "w"))
      (progn
        (write-line (strcat "{\"ok\":" (if ok "true" "false")
                            ",\"count\":" (itoa (if (numberp cnt) cnt 0))
                            ",\"message\":\"" msg "\"}") fp)
        (close fp))))
  ok)

;;; ==========================================================================
;;; 1. VE ONG 1 NET (ONG1NET.lsp -> XDATA PIPE1_DRAW)
;;; pts = ((x1 y1) (x2 y2) ...)
;;; ==========================================================================
(defun cadai:draw-ong1 (pts size label grp mat z_val out_path
                        / doc sv prevdir p0 p1 dir cnt e ln)
  (if (not op:setup)
    (cd:write-res out_path nil "Chua nap ONG1NET.lsp" 0)
    (if (< (length pts) 2)
      (cd:write-res out_path nil "Can it nhat 2 diem toa do" 0)
      (progn
        (setq doc (cd:undo-begin) cnt 0 prevdir nil)
        (op:setup)
        ;; Luu trang thai hien tai cua ONG1
        (setq sv (list *op:size* *op:label* *op:grp* *op:mat* *op:z*))
        (setq *op:size*  (if (and size (/= size "")) size *op:size*)
              *op:label* (if label label *op:label*)
              *op:grp*   (if (member (strcase grp) '("STEEL" "PLASTIC")) (strcase grp) *op:grp*)
              *op:mat*   (if (and mat (/= mat "")) (strcase mat) *op:mat*)
              *op:z*     (if (numberp z_val) (float z_val) *op:z*))
        (while (cadr pts)
          (setq p0 (op:flat (car pts))
                p1 (op:flat (cadr pts)))
          (if (> (distance p0 p1) *op:tol*)
            (progn
              (setq dir (op:snapdir (op:rtd (angle p0 p1)))
                    ln  (op:mkline p0 p1)
                    cnt (1+ cnt))
              (if (and *op:text-on* (/= (op:fmt) ""))
                (op:mktext p0 p1 dir))
              (if (and prevdir (not (op:par prevdir dir)))
                (progn
                  (setq e (op:elbow p0 (+ prevdir 180.0) dir *op:size* *op:z* *op:z*))
                  (if e (setq cnt (1+ cnt)))))
              (setq prevdir dir)))
          (setq pts (cdr pts)))
        ;; Khoi phuc bien global
        (setq *op:size* (nth 0 sv) *op:label* (nth 1 sv) *op:grp* (nth 2 sv)
              *op:mat* (nth 3 sv) *op:z* (nth 4 sv))
        (cd:undo-end doc)
        (cd:write-res out_path T "Da ve tuyen ong 1 net (PIPE1_DRAW)" cnt)))))

;;; ==========================================================================
;;; 2. VE THANG / MANG DIEN (dtray_v2.lsp -> XDATA T4_TRAY)
;;; syst = "LADDER" | "TRAY" | "TRUNK"
;;; ==========================================================================
(defun cadai:draw-t4 (syst width_mm elev_mm pts out_path
                      / doc old_e old_f ttype f_pref t_pref src_tray max_len
                        p0 p1 ang prev_ang prev_p1 last_ents elb_info
                        fit_str sb fit_ang draw_p1 draw_p2 cnt e)
  (if (not _draw_run)
    (cd:write-res out_path nil "Chua nap dtray_v2.lsp" 0)
    (if (< (length pts) 2)
      (cd:write-res out_path nil "Can it nhat 2 diem toa do" 0)
      (progn
        (setq doc (cd:undo-begin) cnt 0)
        (_prepare_layers)
        (setq old_e *t4_cur_elev* old_f *t4_filter_elev*
              syst (strcase (if (and syst (/= syst "")) syst "LADDER"))
              ttype (cond ((= syst "TRAY") "tray") ((= syst "TRUNK") "trunk") (t "ladder"))
              f_pref (_get_prefix ttype)
              t_pref (cond ((= ttype "ladder") "LAD") ((= ttype "tray") "TRY") (t "TRK"))
              src_tray (cond ((= ttype "ladder") "laddertemp") ((= ttype "tray") "traytemp") (t "trunkingtemp"))
              max_len (if (and *stdt_len* (> (atof *stdt_len*) 10.0)) (atof *stdt_len*) 300000.0)
              *t4_cur_elev* (float (if (numberp elev_mm) elev_mm 3000.0))
              *t4_filter_elev* *t4_cur_elev*
              width_mm (float (if (and (numberp width_mm) (> width_mm 0.0)) width_mm 500.0))
              prev_ang nil prev_p1 nil last_ents nil)
        (_load_block_silent src_tray (strcat *tray_folder* src_tray ".dwg"))
        (while (cadr pts)
          (setq p0 (_pt_z (car pts) 0.0)
                p1 (_pt_z (cadr pts) 0.0))
          (if (and p0 p1 (> (distance p0 p1) 10.0))
            (progn
              (setq ang (angle p0 p1) draw_p1 p0 draw_p2 p1)
              (if (and prev_ang (setq elb_info (_calc_elbow_info prev_ang ang width_mm)))
                (progn
                  (setq fit_str (car elb_info) sb (cadr elb_info) fit_ang (caddr elb_info))
                  (if (and prev_p1 (> (- (distance prev_p1 p0) sb) 10.0))
                    (progn
                      (foreach e last_ents (if (_ent_alive e) (entdel e)))
                      (_draw_run prev_p1 (polar p0 (+ prev_ang pi) sb) width_mm max_len syst t_pref src_tray 0.0)))
                  (_insert_fitting p0 (strcat f_pref fit_str)
                    (_make_btrname (strcat f_pref fit_str) width_mm width_mm) fit_ang width_mm width_mm)
                  (setq cnt (1+ cnt)
                        draw_p1 (polar p0 ang sb))))
              (if (> (distance draw_p1 draw_p2) 10.0)
                (progn
                  (setq last_ents (_draw_run draw_p1 draw_p2 width_mm max_len syst t_pref src_tray 0.0)
                        cnt (+ cnt (length last_ents))
                        prev_p1 draw_p1 prev_ang ang)))))
          (setq pts (cdr pts)))
        (setq *t4_cur_elev* old_e *t4_filter_elev* old_f)
        (cd:undo-end doc)
        (cd:write-res out_path T "Da ve tuyen thang/mang dien (T4_TRAY)" cnt)))))

;;; ==========================================================================
;;; 3. VE ONG ISOMETRIC (ISO_DRAW.lsp -> XDATA ISO_DRAW)
;;; ==========================================================================
(defun cadai:draw-iso (pts size label out_path
                       / doc sv p0 p1 dir prevdir cnt e)
  (if (not iso:setup)
    (cd:write-res out_path nil "Chua nap ISO_DRAW.lsp" 0)
    (if (< (length pts) 2)
      (cd:write-res out_path nil "Can it nhat 2 diem toa do" 0)
      (progn
        (setq doc (cd:undo-begin) cnt 0 prevdir nil)
        (iso:setup)
        (setq sv (list *iso:size* *iso:label*))
        (if (and size (/= size "")) (setq *iso:size* size))
        (if label (setq *iso:label* label))
        (while (cadr pts)
          (setq p0 (iso:flat (car pts)) p1 (iso:flat (cadr pts)))
          (if (> (distance p0 p1) *iso:tol*)
            (progn
              (setq dir (iso:snapdir12 (iso:rtd (angle p0 p1))))
              (iso:mkline p0 p1)
              (setq cnt (1+ cnt))
              (if (and *iso:text-on* (/= (iso:fmt) "")
                       (>= (distance p0 p1) (* *iso:txt-minf* *iso:txth*)))
                (iso:mktext p0 p1 dir))
              (if (and prevdir (not (iso:par prevdir dir)))
                (progn
                  (setq e (iso:elbow p0 (+ prevdir 180.0) dir *iso:size*))
                  (if e (setq cnt (1+ cnt)))))
              (setq prevdir dir)))
          (setq pts (cdr pts)))
        (setq *iso:size* (nth 0 sv) *iso:label* (nth 1 sv))
        (cd:undo-end doc)
        (cd:write-res out_path T "Da ve tuyen ong Isometric (ISO_DRAW)" cnt)))))

;;; ==========================================================================
;;; 4. VE ONG DIEN CONDUIT (H000097.lsp -> XDATA BILL_CONDUIT)
;;; ==========================================================================
(defun cadai:draw-conduit (pts size_int out_path
                           / doc lay xd ent lst p)
  (if (< (length pts) 2)
    (cd:write-res out_path nil "Can it nhat 2 diem toa do" 0)
    (progn
      (setq doc (cd:undo-begin))
      (regapp "BILL_CONDUIT")
      (setq size_int (if (and (numberp size_int) (> size_int 0)) (fix size_int) 20))
      (setq lay (if ee:layer (ee:layer size_int) (strcat "E-ONGDIEN-" (itoa size_int))))
      (if (not (tblsearch "LAYER" lay))
        (entmake (list '(0 . "LAYER") '(100 . "AcDbSymbolTableRecord")
                       '(100 . "AcDbLayerTableRecord")
                       (cons 2 lay) '(70 . 0) '(62 . 3) '(6 . "Continuous"))))
      (setq xd (list -3 (list "BILL_CONDUIT" (cons 1000 (itoa size_int)))))
      (setq lst (list '(0 . "LWPOLYLINE") '(100 . "AcDbEntity") (cons 8 lay)
                      '(100 . "AcDbPolyline") (cons 90 (length pts)) '(70 . 0)))
      (foreach p pts
        (setq lst (append lst (list (list 10 (float (car p)) (float (cadr p)))))))
      (setq lst (append lst (list xd)))
      (setq ent (entmakex lst))
      (cd:undo-end doc)
      (if ent
        (cd:write-res out_path T (strcat "Da ve ong dien D" (itoa size_int) " (BILL_CONDUIT)") 1)
        (cd:write-res out_path nil "Khong tao duoc LWPOLYLINE ong dien" 0)))))

;;; ==========================================================================
;;; 5. VE TUYEN ONG 3 NET KHONG HOP THOAI (PIPE3_DRAW)
;;; sys = "STEEL" | "PVC" | "PPR" | "HDPE"
;;; Dung truc tiep FAST_DRAW_MLINE + AUTO_INSERT_FIT + PX_SET/PX_TAG
;;; ==========================================================================
(defun cd:p3-elbow-name (sys dn / pfx s)
  (setq s (itoa (fix dn)))
  (cond
    ((= sys "STEEL")
     (setq pfx (if (and *SETTING_REN_THD* (<= dn *SETTING_REN_THD*)) "r" (if *SETTING_TYPE* *SETTING_TYPE* "s")))
     (strcat "elb90_steel_" pfx s "A"))
    ((= sys "PVC")  (strcat "ELB90_PVC_D" s "_TP"))
    ((= sys "PPR")  (strcat "ELB90_PPR_D" s "_TP"))
    ((= sys "HDPE") (strcat "HDPE_ELBOW_D" s "_TP"))
    (t nil)))

(defun cd:p3-trim (sys bname dn dia)
  (cond
    ((= sys "STEEL")
     (* (float dn) (if (and (= *SETTING_TYPE* "l") (> dn (if *SETTING_REN_THD* *SETTING_REN_THD* 0))) 1.5 1.0)))
    ((and (= sys "PVC") PVC_GET_TRIM_DIST)   (PVC_GET_TRIM_DIST bname dia nil))
    ((and (= sys "HDPE") HDPE_GET_TRIM_DIST) (HDPE_GET_TRIM_DIST bname dia nil))
    ((= sys "PPR") (* 0.5 (if (= (type dia) 'STR) (atof dia) (float dia))))
    (t (* 0.5 (float dn)))))

;; Nap thu vien ong 3 net neu chua co (bo qq1..qq4 chi nap khi goi lenh ve)
(defun cd:p3-load (sys)
  (if (not GET_DIA_OUT) (load "PIPE_UTILS" nil))
  (if (not PFR_FIND_ELBOW_AT_PT) (load "PIPE_FIT_REPLACE" nil))
  (if (not PX_ZSTEP) (load "lisp/PIPE3_XDATA" nil))
  (if (not findmlinestyle) (load "mline/mls1" nil))
  (cond
    ((and (= sys "PVC") (not PVC_GET_TRIM_DIST)) (load "lisp/H000091" nil))
    ((and (= sys "HDPE") (not HDPE_GET_TRIM_DIST)) (load "lisp/H000101" nil))))

(defun cadai:draw-pipe3 (sys dn pts z_mm out_path
                         / doc old_z dia i n p0 p1 p2 a1 a2 da diff trim bname
                           seg_s seg_e ml cnt deg mir)
  (cd:p3-load (strcase sys))
  (if (not (and FAST_DRAW_MLINE GET_DIA_OUT PX_BEGIN PX_FLUSH))
    (cd:write-res out_path nil "Chua nap PIPE_UTILS.lsp hoac PIPE3_XDATA.lsp" 0)
    (if (< (length pts) 2)
      (cd:write-res out_path nil "Can it nhat 2 diem toa do" 0)
      (progn
        (setq doc (cd:undo-begin) cnt 0
              sys (strcase sys)
              dn  (fix dn)
              dia (GET_DIA_OUT dn sys)
              old_z *PX_Z*
              *PX_Z* (float (if (numberp z_mm) z_mm 0.0)))
        (if (and findmlinestyle (not *CADAI_ML_LOADED*))
          (progn (findmlinestyle) (setq *CADAI_ML_LOADED* T)))
        (PX_BEGIN sys)
        (setq bname (cd:p3-elbow-name sys dn)
              trim  (cd:p3-trim sys bname dn dia)
              n     (length pts)
              i     0)
        ;; Ve tung doan thang va tu cat lui tai cac goc 90 do
        (while (< i (1- n))
          (setq p0 (nth i pts) p1 (nth (1+ i) pts)
                seg_s p0 seg_e p1)
          ;; Neu dinh truoc co cua 90 do -> lui dau seg_s
          (if (> i 0)
            (progn
              (setq a1 (angle (nth (1- i) pts) p0)
                    a2 (angle p0 p1)
                    da (- a2 a1))
              (while (> da pi) (setq da (- da (* 2.0 pi))))
              (while (< da (- pi)) (setq da (+ da (* 2.0 pi))))
              (setq diff (abs da))
              (if (and (> diff (* pi 0.44)) (< diff (* pi 0.56)))
                (progn
                  (setq deg (* 180.0 (/ a1 pi))
                        mir (if (< da 0.0) T nil))
                  (if (and bname AUTO_INSERT_FIT)
                    (progn
                      (AUTO_INSERT_FIT bname p0 deg mir)
                      (setq cnt (1+ cnt))))
                  (if (> (distance p0 p1) (+ trim 1.0))
                    (setq seg_s (polar p0 a2 trim)))))))
          ;; Neu dinh sau co cua 90 do -> lui cuoi seg_e
          (if (< (+ i 2) n)
            (progn
              (setq p2 (nth (+ i 2) pts)
                    a1 (angle p0 p1)
                    a2 (angle p1 p2)
                    da (- a2 a1))
              (while (> da pi) (setq da (- da (* 2.0 pi))))
              (while (< da (- pi)) (setq da (+ da (* 2.0 pi))))
              (setq diff (abs da))
              (if (and (> diff (* pi 0.44)) (< diff (* pi 0.56)) (> (distance seg_s p1) (+ trim 1.0)))
                (setq seg_e (polar p1 (+ a1 pi) trim)))))
          (if (> (distance seg_s seg_e) 1.0)
            (progn
              (setq ml (FAST_DRAW_MLINE (list seg_s seg_e) dia (getvar "CLAYER") (getvar "CMLSTYLE")))
              (if ml (setq cnt (1+ cnt)))))
          (setq i (1+ i)))
        (PX_FLUSH)
        (setq *PX_Z* old_z)
        (cd:undo-end doc)
        (cd:write-res out_path T (strcat "Da ve tuyen ong 3 net " sys " DN/D" (itoa dn) " (PIPE3_DRAW)") cnt)))))

(princ "\n[Cad AI Connect] cadai_draw_bridge.lsp da nap san sang.")
(princ)
