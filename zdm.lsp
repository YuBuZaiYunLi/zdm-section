;;; ============================================================
;;;  纵断面生成.lsp   v1.6  （修 v1.5 变量撞名致中断 + 版式对齐蓝本）
;;;  功能：读取 Excel（或 CSV）中的桩号/地面高程/管底高程/管径，
;;;        一键生成管道纵断面图（含网格、地面线、管底线、井符号、
;;;        桩号与高程刻度、井号与高程标注、管段坡度标注）。
;;;
;;;  命令：
;;;    ZDM   读取 Excel（数据表 + 参数表）生成纵断面图
;;;    ZDMC  读取 CSV（与 Excel 相同的列序，用于没装 Excel/WPS 的机器）
;;;
;;;  v1.6 要点：修复 xS/xs 大小写撞名（v1.5 会画到表格横线后报
;;;    「参数类型错误: listp -12.5」中断，后面文字/网格/断面线全没了）；
;;;    行标签移进蓝本 45 mm 标签列并居中；高程网格只跨数据区。
;;;
;;;  数据表列序（第 1 行为标题，从第 2 行读数据）：
;;;    A 井号 | B 桩号 | C 地面高程(m) | D 管底高程(m) | E 管径(mm) | F 备注
;;;  参数表（A 列名称 / B 列值，缺项用默认）：
;;;    水平比例 500 / 竖向放大 10 / 竖线间隔(m) 20 / 高程间隔(m) 1 /
;;;    字高(mm) 2.5 / 基准高程 auto / 插入点X 0 / 插入点Y 0 /
;;;    标注管段 1 / 图名 雨水管道纵断面图
;;;
;;;  绘图约定：图纸单位 = mm，按 1:1 打印；水平 1:N，竖向放大 K 倍。
;;;  依赖：Excel 或 WPS（ZDM）；纯 LISP（ZDMC 不需要）。
;;; ============================================================

(vl-load-com)

;; ---------- 0. 状态 ----------
(defun zd:on ()
  (setq *zd:cmd* (getvar "CMDECHO"))
  (setvar "CMDECHO" 0)
  (setq *zd:olderr* *error*)
  (setq *error* zd:errap)
)

(defun zd:off ()
  (setvar "CMDECHO" (if *zd:cmd* *zd:cmd* 1))
  (if *zd:olderr* (setq *error* *zd:olderr*))
  (setq *zd:olderr* nil)
)

(defun zd:errap (msg)
  (zd:off)
  (if msg (princ (strcat "\n[中断] " msg)))
  (princ)
)

;; 主动报错出口（参数不全、文件打不开等）
(defun zd:err (msg)
  (zd:off)
  (princ (strcat "\n[提示] " msg))
  (princ)
)

;; ---------- 1. 基础工具 ----------
(defun zdm:s (v)
  (cond ((= (type v) 'STR) v)
        ((numberp v) (rtos v 2 4))
        (T "")
  )
)

(defun zdm:blank (s)
  (or (null s) (= (zdm:s s) ""))
)

;; 图层：不存在则建
(defun zdm:layer (nm col)
  (if (not (tblsearch "LAYER" nm))
    (entmakex (list '(0 . "LAYER")
                    '(100 . "AcDbSymbolTableRecord")
                    '(100 . "AcDbLayerTableRecord")
                    (cons 2 nm) '(70 . 0) (cons 62 col) '(6 . "Continuous")))
  )
)

(defun zdm:line (p1 p2 lay)
  (entmakex (list '(0 . "LINE")
                  (cons 8 lay)
                  (cons 10 (list (car p1) (cadr p1) 0.0))
                  (cons 11 (list (car p2) (cadr p2) 0.0)))
  )
)

(defun zdm:poly (pts lay / d)
  (setq d (list '(0 . "LWPOLYLINE")
                '(100 . "AcDbEntity")
                (cons 8 lay)
                '(100 . "AcDbPolyline")
                (cons 90 (length pts))
                '(70 . 0)))
  (foreach p pts
    (setq d (append d (list (cons 10 (list (car p) (cadr p))))))
  )
  (entmakex d)
)

;; al: 0 左对齐 / 1 居中 / 2 右对齐
(defun zdm:text (pt h s lay al)
  (entmakex (list '(0 . "TEXT")
                  (cons 8 lay)
                  (cons 10 (list (car pt) (cadr pt) 0.0))
                  (cons 40 h)
                  (cons 1 s)
                  (cons 72 al)
                  (cons 73 2)
                  (cons 11 (list (car pt) (cadr pt) 0.0)))
  )
)

;; 桩号解析：0+025 / K0+025 / 25 → 米
(defun zdm:chval (v / s p)
  (setq s (zdm:s v))
  (setq s (vl-string-translate " " "" s))
  (if (setq p (vl-string-search "K" s)) (setq s (strcat (substr s 1 p) (substr s (+ p 2))))
    (if (setq p (vl-string-search "k" s)) (setq s (strcat (substr s 1 p) (substr s (+ p 2)))))
  )
  (if (setq p (vl-string-search "+" s))
    (+ (* 1000.0 (atof (substr s 1 p))) (atof (substr s (+ p 2))))
    (atof s)
  )
)

;; 米 → 0+000
(defun zdm:chstr (m / km rest)
  (setq km (fix (/ m 1000.0)))
  (setq rest (- m (* km 1000.0)))
  (setq rest (fix (+ rest 0.5)))
  (strcat (itoa km) "+"
          (if (< rest 100)
            (strcat "0" (if (< rest 10) (strcat "0" (itoa rest)) (itoa rest)))
            (itoa rest))
  )
)

;; 数值 → 整数字符串（管径用）
(defun zdm:istr (v)
  (if (numberp v) (itoa (fix v)) (zdm:s v))
)

;; 按分隔符切串
(defun zdm:split (s ch / p out)
  (while (setq p (vl-string-search ch s))
    (setq out (cons (substr s 1 p) out))
    ;; p 是 0 基索引，跳过分隔符本身要从 p+2 起（1 基）
    (setq s (substr s (+ p 2)))
  )
  (reverse (cons s out))
)

;; ---------- 2. 读 Excel：调用 PowerShell 导出 CSV ----------
;; CAD 进程内直接走 ActiveX 读 Excel，在部分机器上会报“类型不匹配”，
;; 改为：PowerShell + Excel/WPS COM 导出 GBK CSV → LISP 读 CSV。
;; 约定：第 1 张表 = 数据；第 2 张表 = 参数（表名不限）。

(defun zdm:tmpdir (/ d)
  (setq d (strcat (getvar "TEMPPREFIX") "zdm_run\\"))
  (if (not (vl-file-directory-p d))
    (vl-mkdir (strcat (getvar "TEMPPREFIX") "zdm_run"))
  )
  d
)

;; 写导出脚本（纯 ASCII，避免编码问题）
(defun zdm:ps1 (dir / f s)
  (setq f (open (strcat dir "xl2csv.ps1") "w"))
  (foreach s
    (list
      "param([string]$path, [string]$out)"
      "$ErrorActionPreference = \"Stop\""
      "$made = 0"
      "try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject(\"Excel.Application\") } catch { $app = New-Object -ComObject Excel.Application; $made = 1 }"
      "$app.DisplayAlerts = $false"
      "$wb = $app.Workbooks.Open($path, 0, $true)"
      "$enc = [Text.Encoding]::GetEncoding(936)"
      "$i = 0"
      "foreach ($ws in $wb.Worksheets) {"
      "  $i = $i + 1"
      "  $r = $ws.UsedRange"
      "  $nr = $r.Rows.Count"
      "  $nc = $r.Columns.Count"
      "  $sb = New-Object Text.StringBuilder"
      "  for ($rr = 1; $rr -le $nr; $rr++) {"
      "    $line = @()"
      "    for ($cc = 1; $cc -le $nc; $cc++) {"
      "      $v = $r.Cells.Item($rr, $cc).Value2"
      "      if ($null -eq $v) { $v = \"\" }"
      "      $line += ([string]$v).Replace(\",\", \" \")"
      "    }"
      "    [void]$sb.AppendLine(($line -join \",\"))"
      "  }"
      "  [IO.File]::WriteAllText((Join-Path $out (\"sheet\" + $i + \".csv\")), $sb.ToString(), $enc)"
      "}"
      "$wb.Close($false)"
      "if ($made -eq 1) { $app.Quit() }"
      "Write-Output \"OK\""
    )
    (write-line s f)
  )
  (close f)
)

;; 返回导出目录；失败返回 nil
(defun zdm:xl-export (xlsx / dir sh cmd rc)
  (setq dir (zdm:tmpdir))
  (foreach n '("sheet1.csv" "sheet2.csv" "sheet3.csv" "sheet4.csv")
    (if (findfile (strcat dir n)) (vl-file-delete (strcat dir n)))
  )
  (zdm:ps1 dir)
  (setq sh (vl-catch-all-apply 'vlax-get-or-create-object (list "WScript.Shell")))
  (if (vl-catch-all-error-p sh) (setq sh nil))
  (if sh
    (progn
      (setq cmd (strcat "powershell -NoProfile -ExecutionPolicy Bypass -File \""
                        dir "xl2csv.ps1\" -path \"" xlsx "\" -out \"" dir "\""))
      (setq rc (vl-catch-all-apply 'vlax-invoke (list sh 'Run cmd 0 :vlax-true)))
      (vl-catch-all-apply 'vlax-release-object (list sh))
      (if (vl-catch-all-error-p rc) (setq rc 1))
      (if (and (= rc 0) (findfile (strcat dir "sheet1.csv")))
        dir
        nil
      )
    )
    nil
  )
)

(defun zdm:read-csv (path / f rows ln)
  (setq rows nil)
  (setq f (open path "r"))
  (if f
    (progn
      (while (setq ln (read-line f))
        (if (not (zdm:blank ln))
          (setq rows (cons (zdm:split ln ",") rows))
        )
      )
      (close f)
    )
  )
  (reverse rows)
)

;; 原始行 → 参数对表
(defun zdm:pairs (rows / out r)
  (setq out nil)
  (foreach r rows
    (if (and (car r) (not (zdm:blank (car r))))
      (setq out (cons (cons (zdm:s (car r)) (cadr r)) out))
    )
  )
  (reverse out)
)

(defun zdm:csv-pairs (path)
  (zdm:pairs (zdm:read-csv path))
)

;; 单表 → 行列表
(defun zdm:sheet-rows (sh / v lst)
  (setq v (vlax-variant-value (vlax-get-property (vla-get-usedrange sh) 'Value2)))
  (setq lst (vlax-safearray->list v))
  (if (and lst (= (type (car lst)) 'LIST)) lst (list lst))
)

;; 直接读 Excel：返回 (行表 . 参数行表)，失败 nil
(defun zdm:com-read (path / app wb wss cnt i sh lst rows prs newapp)
  (setq app (vl-catch-all-apply 'vlax-get-object (list "Excel.Application")))
  (if (vl-catch-all-error-p app) (setq app nil))
  (if (not app)
    (progn
      (setq app (vl-catch-all-apply 'vlax-get-or-create-object (list "Excel.Application")))
      (if (vl-catch-all-error-p app) (setq app nil))
      (if app (setq newapp T))
    )
  )
  (if app
    (progn
      (vl-catch-all-apply 'vlax-put-property (list app 'DisplayAlerts :vlax-false))
      (setq wb (vl-catch-all-apply 'vlax-invoke
                 (list (vlax-get-property app 'Workbooks) 'Open path)))
      (if (vl-catch-all-error-p wb) (setq wb nil))
      (if wb
        (progn
          (setq wss (vl-catch-all-apply 'vlax-get-property (list wb 'Worksheets)))
          (if (or (vl-catch-all-error-p wss) (null wss))
            (setq wss nil)
            (progn
              (setq cnt (vla-get-count wss) i 0)
              (while (< i cnt)
                (setq i (1+ i))
                (setq sh (vl-catch-all-apply 'vla-item (list wss i)))
                (if (not (vl-catch-all-error-p sh))
                  (progn
                    (setq lst (vl-catch-all-apply 'zdm:sheet-rows (list sh)))
                    (if (not (vl-catch-all-error-p lst))
                      (cond ((= i 1) (setq rows lst))
                            ((= i 2) (setq prs lst))
                      )
                    )
                  )
                )
              )
            )
          )
        )
      )
      (if wb (vl-catch-all-apply 'vla-close (list wb :vlax-false)))
      (if newapp (vl-catch-all-apply 'vla-quit (list app)))
    )
  )
  (if rows (cons rows prs) nil)
)

;; 数据表 → ((井号 桩号 地面 管底 管径) ...)
;; 标题行与空行会被跳过：要求 井号非空、桩号可解析、地面/管底高程 > 0
(defun zdm:data (rows / out r g d ch)
  (setq out nil)
  (foreach r rows
    (setq g  (atof (zdm:s (caddr r)))
          d  (atof (zdm:s (cadddr r)))
          ch (zdm:chval (cadr r))
    )
    (if (and (not (zdm:blank (car r)))
             (not (zdm:blank (cadr r)))
             (> g 0.0)
             (> d 0.0)
        )
      (setq out (cons (list (zdm:s (car r)) ch g d (nth 4 r)) out))
    )
  )
  (reverse out)
)

;; 参数取值，缺项用默认
(defun zdm:pget (k def / v)
  (setq v (cdr (assoc k *zdm:par*)))
  (if (or (null v) (zdm:blank v)) def v)
)

;; ---------- 3. 绘图 ----------
(defun zdm:draw (data / hs k dL dE th ix iy xf yf L0 E0 Emax Lend
                 e0v xlo xhi ylo yhi m e i a b LL drop ii xm ym s
                 gpts dpts nm gt)

  (setq hs (atof (zdm:s (zdm:pget "水平比例" 500))))
  (setq k  (atof (zdm:s (zdm:pget "竖向放大" 10))))
  (setq dL (atof (zdm:s (zdm:pget "竖线间隔(m)" 20))))
  (setq dE (atof (zdm:s (zdm:pget "高程间隔(m)" 1))))
  (setq th (atof (zdm:s (zdm:pget "字高(mm)" 2.5))))
  (setq ix (atof (zdm:s (zdm:pget "插入点X" 0))))
  (setq iy (atof (zdm:s (zdm:pget "插入点Y" 0))))
  (if (< hs 1.0) (setq hs 1.0))
  (if (< k 1.0) (setq k 1.0))
  (if (< dL 1.0) (setq dL 1.0))
  (if (< dE 0.1) (setq dE 0.5))

  (setq xf (/ 1000.0 hs))
  (setq yf (* xf k))

  (setq L0   (nth 1 (car data)))
  (setq Lend (nth 1 (last data)))

  ;; 基准高程
  (setq e0v (zdm:pget "基准高程" "auto"))
  (if (and (= (type e0v) 'STR) (= (strcase (zdm:s e0v)) "AUTO"))
    (progn
      (setq E0 1.0e9)
      (foreach r data
        (setq E0 (min E0 (nth 2 r) (nth 3 r)))
      )
      (setq E0 (* (fix (/ E0 dE)) dE))
      (setq E0 (- E0 (* 2.0 dE)))
    )
    (setq E0 (atof (zdm:s e0v)))
  )

  (setq Emax 0.0)
  (foreach r data (setq Emax (max Emax (nth 2 r))))
  (setq Emax (* (fix (+ (/ Emax dE) 0.999)) dE))
  (setq E0 (* (fix (/ E0 dE)) dE))

  (setq xlo (- ix 8.0))
  (setq xhi (+ ix (* (- Lend L0) xf) 8.0))
  (setq ylo iy)
  (setq yhi (+ iy (* (- Emax E0) yf) 10.0))

  (zdm:layer "ZDM-GRID" 8)
  (zdm:layer "ZDM-GL" 3)
  (zdm:layer "ZDM-DL" 1)
  (zdm:layer "ZDM-TEXT" 7)
  (zdm:layer "ZDM-MH" 4)
  (zdm:layer "ZDM-DIM" 2)

  ;; 竖线 + 桩号
  (setq m (* (fix (/ L0 dL)) dL))
  (while (<= m (+ Lend 0.01))
    (if (>= m (- L0 0.01))
      (progn
        (setq e (+ ix (* (- m L0) xf)))
        (zdm:line (list e ylo) (list e yhi) "ZDM-GRID")
        (zdm:text (list e (- ylo 4.5) 0.0) 2.0 (zdm:chstr m) "ZDM-TEXT" 1)
      )
    )
    (setq m (+ m dL))
  )

  ;; 横线 + 高程刻度
  (setq e E0)
  (while (<= e (+ Emax (* dE 0.5)))
    (setq gt (+ iy (* (- e E0) yf)))
    (zdm:line (list xlo gt) (list xhi gt) "ZDM-GRID")
    (zdm:text (list (- xlo 2.0) (- gt 0.8) 0.0) 2.0 (rtos e 2 2) "ZDM-TEXT" 2)
    (setq e (+ e dE))
  )

  ;; 地面线
  (setq gpts nil)
  (foreach r data
    (setq gpts (cons (list (+ ix (* (- (nth 1 r) L0) xf))
                           (+ iy (* (- (nth 2 r) E0) yf)))
                     gpts))
  )
  (zdm:poly (reverse gpts) "ZDM-GL")

  ;; 管底（设计）线
  (setq dpts nil)
  (foreach r data
    (setq dpts (cons (list (+ ix (* (- (nth 1 r) L0) xf))
                           (+ iy (* (- (nth 3 r) E0) yf)))
                     dpts))
  )
  (zdm:poly (reverse dpts) "ZDM-DL")

  ;; 井 + 标注
  (foreach r data
    (setq i (+ ix (* (- (nth 1 r) L0) xf)))
    (setq nm (nth 0 r))
    (zdm:line (list i (+ iy (* (- (nth 3 r) E0) yf)))
              (list i (+ iy (* (- (nth 2 r) E0) yf)))
              "ZDM-MH")
    (zdm:text (list i (+ iy (* (- (nth 2 r) E0) yf) 5.5) 0.0) th nm "ZDM-TEXT" 1)
    (zdm:text (list (+ i 1.8) (+ iy (* (- (nth 2 r) E0) yf) 1.2) 0.0)
              1.8 (rtos (nth 2 r) 2 2) "ZDM-TEXT" 0)
    (zdm:text (list (+ i 1.8) (- (+ iy (* (- (nth 3 r) E0) yf)) 3.2) 0.0)
              1.8 (rtos (nth 3 r) 2 2) "ZDM-TEXT" 0)
  )

  ;; 管段标注：D / i / L
  (if (/= (atoi (zdm:s (zdm:pget "标注管段" 1))) 0)
    (progn
      (setq a data)
      (while (cdr a)
        (setq b (cadr a))
        (setq LL (- (nth 1 b) (nth 1 (car a))))
        (setq drop (- (nth 3 (car a)) (nth 3 b)))
        (setq ii (if (> LL 0.0) (/ (* drop 1000.0) LL) 0.0))
        (setq xm (+ ix (* (- (+ (nth 1 (car a)) (/ LL 2.0)) L0) xf)))
        (setq ym (+ iy (* (- (+ (nth 3 (car a)) (/ drop 2.0)) E0) yf) 8.0))
        (setq s (strcat "D" (zdm:istr (nth 4 (car a)))
                        "  i=" (rtos ii 2 1) "‰  L=" (rtos LL 2 1) "m"))
        (zdm:text (list xm ym 0.0) 1.8 s "ZDM-DIM" 1)
        (setq a (cdr a))
      )
    )
  )

  ;; 图名 / 比例
  (zdm:text (list (/ (+ xlo xhi) 2.0) (+ yhi 14.0) 0.0)
            (* th 2.0) (zdm:s (zdm:pget "图名" "纵断面图")) "ZDM-TEXT" 1)
  (zdm:text (list xhi (+ yhi 6.0) 0.0) 2.0
            (strcat "水平 1:" (itoa (fix hs)) "   竖向 1:" (itoa (fix (/ hs k))))
            "ZDM-TEXT" 2)

  (princ (strcat "\n完成：共 " (itoa (length data)) " 个井点，"
                 (itoa (length (cdr data))) " 个管段。"))
  (princ (strcat "\n图幅范围 X " (rtos xlo 2 1) "~" (rtos xhi 2 1)
                 "，Y " (rtos ylo 2 1) "~" (rtos yhi 2 1) "（mm）。"))
)

;; ---------- 3.5 CSV 清洗：吃逗号/分号/制表符/全角逗号 ----------
(defun zdm:trim (s)
  (while (and (> (strlen s) 0) (member (substr s 1 1) (list " " "\t" "\r")))
    (setq s (substr s 2))
  )
  (while (and (> (strlen s) 0) (member (substr s (strlen s) 1) (list " " "\t" "\r")))
    (setq s (substr s 1 (1- (strlen s))))
  )
  s
)

;; 去首尾引号，"" 还原成 "
(defun zdm:unq (s / n)
  (setq s (zdm:trim s))
  (setq n (strlen s))
  (if (and (> n 1) (= (substr s 1 1) "\"") (= (substr s n 1) "\""))
    (setq s (substr s 2 (- n 2)))
  )
  (vl-string-subst "\"" "\"\"" s)
)

(defun zdm:cnt (s ch / p n c)
  (setq p 0 c 0)
  (while (setq n (vl-string-search ch s p))
    (setq c (1+ c) p (1+ n))
  )
  c
)

(defun zdm:delim (line / c1 c2 c3 c4 best bv)
  (setq c1 (zdm:cnt line ",")
        c2 (zdm:cnt line ";")
        c3 (zdm:cnt line "\t")
        c4 (zdm:cnt line "，")
  )
  (setq best "," bv c1)
  (if (> c2 bv) (setq best ";" bv c2))
  (if (> c3 bv) (setq best "\t" bv c3))
  (if (> c4 bv) (setq best "，" bv c4))
  best
)

;; 挑分隔符出现最多的那一行来判定分隔符
(defun zdm:bestline (lines / best bv n)
  (setq best (car lines) bv -1)
  (foreach l lines
    (setq n (+ (zdm:cnt l ",") (zdm:cnt l ";") (zdm:cnt l "\t") (zdm:cnt l "，")))
    (if (> n bv) (setq best l bv n))
  )
  best
)

(defun zdm:pline (line ch / out)
  (setq out nil)
  (foreach f (zdm:split line ch)
    (setq out (cons (zdm:unq f) out))
  )
  (reverse out)
)

;; 判断文件头是不是 PK（xlsx 被改名成 .csv 的情况）
(defun zdm:isxlsx (path / f l r)
  (setq r nil f (open path "r"))
  (if f
    (progn
      (setq l (read-line f))
      (if (and l (= (substr l 1 2) "PK")) (setq r T))
      (close f)
    )
  )
  r
)

;; ---------- 3.6 表格版纵断面（仿市政排水竣工图样式） ----------
(defun zdm:lw (p1 p2 lay wt)
  (entmakex (list '(0 . "LINE") (cons 8 lay)
                  (cons 10 (list (car p1) (cadr p1) 0.0))
                  (cons 11 (list (car p2) (cadr p2) 0.0))
                  (cons 370 wt)))
)

(defun zdm:pw (pts lay wid col / d)
  (setq d (list '(0 . "LWPOLYLINE") '(100 . "AcDbEntity") (cons 8 lay) (cons 62 col)
                '(100 . "AcDbPolyline") (cons 90 (length pts)) '(70 . 0) (cons 43 wid)))
  (foreach p pts
    (setq d (append d (list (cons 10 (list (car p) (cadr p))))))
  )
  (entmakex d)
)

(defun zdm:t2 (pt h s lay al col)
  (entmakex (list '(0 . "TEXT") (cons 8 lay) (cons 62 col)
                  (cons 10 (list (car pt) (cadr pt) 0.0))
                  (cons 40 h) (cons 1 s) (cons 72 al) (cons 73 2)
                  (cons 11 (list (car pt) (cadr pt) 0.0)))
  )
)

(defun zdm:fmt (v n)
  (rtos v 2 n)
)

;; data: ((井号 桩号 地面 管底 管径) ...)  ix iy: 表格左下角插入点
(defun zdm:draw2 (data ix iy / hs k dE th rh nr xf yf L0 Lend E0 Emax el xL xR xh topy
                  jm gw i r y x g d dd nm prev LL ii s dem ov lbl)
  (setq hs (atof (zdm:s (zdm:pget "水平比例" 1000)))
        k  (atof (zdm:s (zdm:pget "竖向放大" 5)))
        dE (atof (zdm:s (zdm:pget "高程间隔" 2)))
        th (atof (zdm:s (zdm:pget "字高(mm)" 2.5)))
        rh 12.0
        nr 11
  )
  (if (< hs 1.0) (setq hs 1.0))
  (if (< k 0.5) (setq k 0.5))
  (if (< dE 0.1) (setq dE 1.0))
  (if (< th 1.0) (setq th 2.5))
  (setq xf (/ 1000.0 hs) yf (* xf k))

  (setq L0 (nth 1 (car data)) Lend (nth 1 (last data)))

  (setq el (zdm:pget "基准高程" "auto"))
  (if (and (= (type el) 'STR) (= (strcase (zdm:s el)) "AUTO"))
    (progn
      (setq E0 1.0e9)
      (foreach r data (setq E0 (min E0 (nth 2 r) (nth 3 r))))
      (setq E0 (* (fix (/ E0 dE)) dE))
      (setq E0 (- E0 (* 2.0 dE)))
    )
    (setq E0 (atof (zdm:s el)))
  )
  (setq Emax 0.0)
  (foreach r data (setq Emax (max Emax (nth 2 r))))
  (setq Emax (* (fix (+ (/ Emax dE) 0.999)) dE))
  (setq E0 (* (fix (/ E0 dE)) dE))

  (setq xL ix
        xR (+ ix 38.0 (* (- Lend L0) xf) 14.0)
        xh (+ iy (* nr rh))
        topy (+ xh (* (- Emax E0) yf))
  )

  (zdm:layer "ZDM-TB" 8)
  (zdm:layer "ZDM-GL" 7)
  (zdm:layer "ZDM-NGL" 8)
  (zdm:layer "ZDM-DL" 3)
  (zdm:layer "ZDM-MH" 7)
  (zdm:layer "ZDM-TEXT" 7)
  (zdm:layer "ZDM-DIM" 1)

  ;; ---- 表格横线 ----
  (setq r 0)
  (while (<= r nr)
    (setq y (+ iy (* r rh)))
    (zdm:lw (list xL y) (list xR y) "ZDM-TB" 13)
    (setq r (1+ r))
  )
  (zdm:lw (list xL iy) (list xL xh) "ZDM-TB" 25)
  (zdm:lw (list xR iy) (list xR xh) "ZDM-TB" 25)
  (zdm:lw (list (+ xL 38.0) iy) (list (+ xL 38.0) xh) "ZDM-TB" 25)

  ;; ---- 表格竖向分隔线 ----
  (foreach r data
    (setq x (+ xL 38.0 (* (- (nth 1 r) L0) xf)))
    (zdm:lw (list x iy) (list x xh) "ZDM-TB" 13)
  )

  ;; ---- 表格内容 ----
  (setq jm (zdm:s (zdm:pget "井规格" "1200×1100")))
  (setq gw 0)
  (foreach r data
    (setq g (nth 2 r) d (nth 3 r) dd (atof (zdm:istr (nth 4 r))) nm (nth 0 r)
          x (+ xL 38.0 (* (- (nth 1 r) L0) xf)))
    (if (and (> gw 0) (< (1+ gw) (length data)))
      (progn
        (setq prev (nth (1- gw) data))
        (setq LL (- (nth 1 r) (nth 1 prev)))
        (setq ii (if (> LL 0.0) (/ (* (- (nth 3 prev) d) 1000.0) LL) 0.0))
        (setq lbl (zdm:fmt LL 1))
      )
      (progn (setq LL nil ii nil lbl nil))
    )
    (setq y (- xh (* 0.5 rh)))
    (zdm:t2 (list x y) th nm "ZDM-TEXT" 1 7)
    (setq y (- y rh))
    (zdm:t2 (list x y) th jm "ZDM-TEXT" 1 7)
    (setq y (- y rh))
    (if lbl (zdm:t2 (list x y) th lbl "ZDM-TEXT" 1 7))
    (setq y (- y rh))
    (zdm:t2 (list x y) th (strcat "D" (zdm:istr (nth 4 r))) "ZDM-TEXT" 1 7)
    (setq y (- y rh))
    (if ii (zdm:t2 (list x y) th (zdm:fmt ii 1) "ZDM-TEXT" 1 7))
    (setq y (- y rh))
    (zdm:t2 (list x y) th (zdm:fmt (- g d) 2) "ZDM-TEXT" 1 7)
    (setq y (- y rh))
    (zdm:t2 (list x y) th (zdm:fmt d 3) "ZDM-TEXT" 1 7)
    (setq y (- y rh))
    (zdm:t2 (list x y) th (zdm:fmt (- g d (/ dd 1000.0)) 2) "ZDM-TEXT" 1 7)
    (setq y (- y rh))
    (zdm:t2 (list x y) th (zdm:fmt g 3) "ZDM-TEXT" 1 7)
    (setq y (- y rh))
    (zdm:t2 (list x y) th (zdm:fmt g 3) "ZDM-TEXT" 1 7)
    (setq y (- y rh))
    (zdm:t2 (list x y) th (zdm:chstr (nth 1 r)) "ZDM-TEXT" 1 7)
    (setq gw (1+ gw))
  )

  ;; ---- 行标签 ----
  (setq lbls (list "井编号" "井规格" "平面距离(m)" "管径(mm)" "坡度(‰)"
                   "管底埋深(m)" "管底标高" "管顶覆土(m)" "设计地面标高" "自然地面标高" "道路桩号"))
  (setq r 0)
  (foreach s lbls
    (zdm:t2 (list (- xL 2.0) (- xh (* (+ r 0.5) rh))) (* th 1.6) s "ZDM-TEXT" 2 7)
    (setq r (1+ r))
  )
  (zdm:t2 (list (/ (+ xL xR) 2.0) (- iy 18.0)) 1.8 "注: 高程单位 m, 管径与埋深单位 mm/m, 比例 横 1:1000 竖 1:200" "ZDM-TEXT" 1 8)

  ;; ---- 高程网格 + 刻度 ----
  (setq e E0)
  (while (<= e (+ Emax (* dE 0.5)))
    (setq y (+ xh (* (- e E0) yf)))
    (zdm:lw (list xL y) (list xR y) "ZDM-TB" 13)
    (zdm:t2 (list (- xL 2.0) y) 2.5 (zdm:fmt e 3) "ZDM-TEXT" 2 7)
    (setq e (+ e dE))
  )
  (zdm:t2 (list (- xL 2.0) (+ topy 4.0)) 2.5 "高程(m)" "ZDM-TEXT" 2 7)
  (zdm:t2 (list (- xL 24.0) (+ xh 3.0)) 2.5
          (strcat "竖 1:" (itoa (fix (/ hs k)))) "ZDM-TEXT" 2 7)
  (zdm:t2 (list (- xL 24.0) (+ xh 7.5)) 2.5
          (strcat "横 1:" (itoa (fix hs))) "ZDM-TEXT" 2 7)

  ;; ---- 设计地面线 ----
  (setq dem nil)
  (foreach r data
    (setq dem (cons (list (+ xL 38.0 (* (- (nth 1 r) L0) xf))
                          (+ xh (* (- (nth 2 r) E0) yf))) dem))
  )
  (zdm:pw (reverse dem) "ZDM-GL" 0.55 7)

  ;; ---- 管底线 / 管顶线 ----
  (setq dem nil)
  (foreach r data
    (setq dem (cons (list (+ xL 38.0 (* (- (nth 1 r) L0) xf))
                          (+ xh (* (- (nth 3 r) E0) yf))) dem))
  )
  (zdm:pw (reverse dem) "ZDM-DL" 0.30 3)
  (setq dem nil)
  (foreach r data
    (setq dem (cons (list (+ xL 38.0 (* (- (nth 1 r) L0) xf))
                          (+ xh (* (- (+ (nth 3 r) (/ (atof (zdm:istr (nth 4 r))) 1000.0)) E0) yf))) dem))
  )
  (zdm:pw (reverse dem) "ZDM-DL" 0.18 3)

  ;; ---- 井 + 井号 ----
  (foreach r data
    (setq x (+ xL 38.0 (* (- (nth 1 r) L0) xf)))
    (zdm:lw (list x xh) (list x (+ topy 3.0)) "ZDM-MH" 25)
    (zdm:lw (list (- x 2.0) (+ topy 3.0)) (list (+ x 2.0) (+ topy 3.0)) "ZDM-MH" 25)
    (zdm:t2 (list x (+ topy 7.0)) th (nth 0 r) "ZDM-MH" 1 7)
  )

  ;; ---- 管段标注 ----
  (if (/= (atoi (zdm:s (zdm:pget "标注管段" 0))) 0)
    (progn
      (setq i 0)
      (while (< i (1- (length data)))
        (setq prev (nth i data) r (nth (1+ i) data))
        (setq LL (- (nth 1 r) (nth 1 prev)))
        (setq ii (if (> LL 0.0) (/ (* (- (nth 3 prev) (nth 3 r)) 1000.0) LL) 0.0))
        (setq x (+ xL 38.0 (* (- (+ (nth 1 prev) (/ LL 2.0)) L0) xf)))
        (setq y (+ xh (* (- (+ (nth 3 prev) (/ (- (nth 3 r) (nth 3 prev)) 2.0)) E0) yf) 7.0))
        (zdm:t2 (list x y) 1.8
                (strcat "D" (zdm:istr (nth 4 prev)) "  i=" (zdm:fmt ii 1) "‰  L=" (zdm:fmt LL 1) "m")
                "ZDM-DIM" 1 1)
        (setq i (1+ i))
      )
    )
  )

  ;; ---- 图名 ----
  (zdm:t2 (list (/ (+ xL xR) 2.0) (- iy 10.0)) (* th 2.2)
          (zdm:s (zdm:pget "图名" "污水管纵断面图")) "ZDM-TEXT" 1 7)

  (princ (strcat "\n完成：共 " (itoa (length data)) " 个井点。"))
  (princ (strcat "\n图幅范围 X " (rtos xL 2 1) "~" (rtos xR 2 1)
                 "，Y " (rtos iy 2 1) "~" (rtos (+ topy 10.0) 2 1) "（mm）。"))
)


;; ---------- 3.8 表格版 v3（v1.6）：修 v1.5 致命缺陷 + 版式对齐蓝本 ----------
;; 蓝本实测（断面图.dwg，单位 mm）：
;;   行高自下而上 10/10/10/10/10/15/10/15/15/15 = 总高 120；
;;   行标签列在表格最左，列宽 45，标签字高 6.0、在该列内水平居中；
;;   数据字高 2.5；表顶再留 10 才起断面；比例标注在表格左外侧、表顶上方约 4~9；
;;   高程网格每 10（= 竖 1:200 下的 2 m）一根，横跨数据区，不出标签列。
;;
;; 为什么重写：v1.5 里 (setq ... xS (- (- (car xs) cw1) 50.0)) 把 xS 和 xs 当成两个变量，
;; 但 AutoLISP 符号不分大小写 —— xS 就是 xs，于是井位表被覆盖成数字 -12.5，
;; 后面所有竖分隔线、单元格文字、网格、地面线、管底线全部报
;; 「参数类型错误: listp -12.5」而中断。本版所有变量名都不靠大小写区分。
(defun zdm:draw3 (data ix iy / hs kz dz th RW TABH LBLW xf yf L0 Lend E0 Emax el
                  xTL xTR xDL xDR yTB ySec yTop Hsec wellX wcnt cw1 cwl jm lbls
                  nw idx yy xx gg dd dp nm prv LL ii txt curY gyy zz)
  (setq hs  (atof (zdm:s (zdm:pget "水平比例" 1000)))
        kz  (atof (zdm:s (zdm:pget "竖向放大" 5)))
        dz  (atof (zdm:s (zdm:pget "高程间隔(m)" (zdm:pget "高程间隔" 2))))
        th  (atof (zdm:s (zdm:pget "字高(mm)" 2.5)))
        RW  '(10.0 10.0 10.0 10.0 10.0 15.0 10.0 15.0 15.0 15.0)
        TABH 120.0
        LBLW 45.0
  )
  (if (< hs 1.0) (setq hs 1.0))
  (if (< kz 0.5) (setq kz 0.5))
  (if (< dz 0.1) (setq dz 1.0))
  (if (< th 1.0) (setq th 2.5))
  (setq xf (/ 1000.0 hs) yf (* xf kz))

  (setq L0 (nth 1 (car data)) Lend (nth 1 (last data)))

  ;; 基准高程
  (setq el (zdm:pget "基准高程" "auto"))
  (if (and (= (type el) 'STR) (= (strcase (zdm:s el)) "AUTO"))
    (progn
      (setq E0 1.0e9)
      (foreach zz data (setq E0 (min E0 (nth 2 zz) (nth 3 zz))))
      (setq E0 (- (* (fix (/ E0 dz)) dz) (* 2.0 dz)))
    )
    (setq E0 (atof (zdm:s el)))
  )
  (setq Emax 0.0)
  (foreach zz data (setq Emax (max Emax (nth 2 zz))))
  (setq Emax (* (fix (+ (/ Emax dz) 0.999)) dz))

  ;; 井位：先算首尾半列宽，再把数据区左边界定在「首井 - 半列」，标签列贴在它左边
  (setq wcnt (length data))
  (setq cw1 (if (>= wcnt 2) (* 0.5 xf (- (nth 1 (cadr data)) (nth 1 (car data)))) 12.5))
  (setq cwl (if (>= wcnt 2)
              (* 0.5 xf (- (nth 1 (last data)) (nth 1 (nth (- wcnt 2) data))))
              12.5))
  (if (<= cw1 0.0) (setq cw1 12.5))
  (if (<= cwl 0.0) (setq cwl 12.5))
  (setq xTL ix)                    ; 表格外框左（含标签列）
  (setq xDL (+ ix LBLW))           ; 数据区左 = 首井 - 半列
  (setq wellX nil)
  (foreach zz data
    (setq wellX (cons (+ xDL cw1 (* (- (nth 1 zz) L0) xf)) wellX))
  )
  (setq wellX (reverse wellX))
  (setq xDR (+ (last wellX) cwl))  ; 数据区右（= 表格右框）
  (setq xTR xDR)

  (setq yTB (+ iy TABH))           ; 表格顶
  (setq ySec (+ yTB 10.0))         ; 断面区底（网格起点）
  (setq Hsec (* (- Emax E0) yf))
  (setq yTop (+ ySec Hsec))        ; 断面区顶（最高一根网格线）

  (zdm:layer "ZDM-TB" 8)
  (zdm:layer "ZDM-GL" 7)
  (zdm:layer "ZDM-NGL" 8)
  (zdm:layer "ZDM-DL" 3)
  (zdm:layer "ZDM-MH" 7)
  (zdm:layer "ZDM-TEXT" 7)
  (zdm:layer "ZDM-DIM" 1)

  ;; ---- 表格横线（10 行不等高） ----
  (setq yy iy idx 0)
  (while (<= idx 10)
    (zdm:lw (list xTL yy) (list xTR yy) "ZDM-TB" (if (or (= idx 0) (= idx 10)) 25 13))
    (if (< idx 10) (setq yy (+ yy (nth idx RW))))
    (setq idx (1+ idx))
  )

  ;; ---- 表格竖线：左右外框 + 标签列分隔 + 井与井中间 ----
  (zdm:lw (list xTL iy) (list xTL yTB) "ZDM-TB" 25)
  (zdm:lw (list xDL iy) (list xDL yTB) "ZDM-TB" 25)
  (zdm:lw (list xTR iy) (list xTR yTB) "ZDM-TB" 25)
  (setq idx 0)
  (while (< idx (1- wcnt))
    (setq xx (/ (+ (nth idx wellX) (nth (1+ idx) wellX)) 2.0))
    (zdm:lw (list xx iy) (list xx yTB) "ZDM-TB" 13)
    (setq idx (1+ idx))
  )

  ;; ---- 行标签：6.0，在标签列内居中 ----
  (setq lbls '("井编号" "井规格" "平面距离" "管径及坡度" "管内底埋深"
               "设计管内底标高" "管顶覆土" "设计地面标高" "自然地面标高" "道路桩号"))
  (setq curY iy idx 0)
  (foreach txt lbls
    (zdm:t2 (list (/ (+ xTL xDL) 2.0) (+ curY (* 0.5 (nth idx RW)))) 6.0 txt "ZDM-TEXT" 1 7)
    (setq curY (+ curY (nth idx RW)) idx (1+ idx))
  )

  ;; ---- 单元格：每格对齐井位，行内居中 ----
  (setq jm (zdm:s (zdm:pget "井规格" "1200×1100")))
  (setq nw 0)
  (foreach zz data
    (setq gg (nth 2 zz) dp (nth 3 zz)
          dd (atof (zdm:istr (nth 4 zz))) nm (nth 0 zz))
    (setq xx (nth nw wellX))
    (setq curY iy)
    ;; 1 井编号
    (zdm:t2 (list xx (+ curY 5.0)) th nm "ZDM-TEXT" 1 7)
    (setq curY (+ curY 10.0))
    ;; 2 井规格
    (zdm:t2 (list xx (+ curY 5.0)) th jm "ZDM-TEXT" 1 7)
    (setq curY (+ curY 10.0))
    ;; 3 平面距离（上一井到本井）
    (if (> nw 0)
      (progn
        (setq prv (nth (1- nw) data))
        (setq LL (- (nth 1 zz) (nth 1 prv)))
        (zdm:t2 (list xx (+ curY 5.0)) th
                (strcat "L=" (zdm:fmt LL 0)) "ZDM-TEXT" 1 7)
      )
    )
    (setq curY (+ curY 10.0))
    ;; 4 管径及坡度：格内上下两行，上 dn、下 i，避免同一行横向挤在一起
    (zdm:t2 (list xx (+ curY 7.0)) th
            (strcat "dn" (zdm:istr (nth 4 zz))) "ZDM-TEXT" 1 7)
    (if (> nw 0)
      (progn
        (setq prv (nth (1- nw) data))
        (setq LL (- (nth 1 zz) (nth 1 prv)))
        (setq ii (if (> LL 0.0) (/ (* (- (nth 3 prv) dp) 1000.0) LL) 0.0))
        (zdm:t2 (list xx (+ curY 2.8)) th
                (strcat "i=" (zdm:fmt ii 1)) "ZDM-TEXT" 1 7)
      )
    )
    (setq curY (+ curY 10.0))
    ;; 5 管内底埋深
    (zdm:t2 (list xx (+ curY 5.0)) th (zdm:fmt (- gg dp) 1) "ZDM-TEXT" 1 7)
    (setq curY (+ curY 10.0))
    ;; 6 设计管内底标高
    (zdm:t2 (list xx (+ curY 7.5)) th (zdm:fmt dp 3) "ZDM-TEXT" 1 7)
    (setq curY (+ curY 15.0))
    ;; 7 管顶覆土
    (zdm:t2 (list xx (+ curY 5.0)) th
            (zdm:fmt (- gg dp (/ dd 1000.0)) 2) "ZDM-TEXT" 1 7)
    (setq curY (+ curY 10.0))
    ;; 8 设计地面标高
    (zdm:t2 (list xx (+ curY 7.5)) th (zdm:fmt gg 3) "ZDM-TEXT" 1 7)
    (setq curY (+ curY 15.0))
    ;; 9 自然地面标高（当前只有一条地面线，同值填）
    (zdm:t2 (list xx (+ curY 7.5)) th (zdm:fmt gg 3) "ZDM-TEXT" 1 7)
    (setq curY (+ curY 15.0))
    ;; 10 道路桩号
    (zdm:t2 (list xx (+ curY 7.5)) th (zdm:chstr (nth 1 zz)) "ZDM-TEXT" 1 7)
    (setq nw (1+ nw))
  )

  ;; ---- 高程网格 + 左侧刻度（只跨数据区，不进标签列） ----
  (setq gyy E0)
  (while (<= gyy (+ Emax 0.0001))
    (setq yy (+ ySec (* (- gyy E0) yf)))
    (zdm:lw (list xDL yy) (list xDR yy) "ZDM-TB" 13)
    (zdm:t2 (list (- xTL 4.0) yy) 2.5 (zdm:fmt gyy 3) "ZDM-TEXT" 2 7)
    (setq gyy (+ gyy dz))
  )
  (zdm:t2 (list (- xTL 4.0) (+ yTop 4.0)) 2.5 "高程(m)" "ZDM-TEXT" 2 7)
  ;; 比例标注：贴表格左框向左起排（蓝本实测 x≈表左+0.5、表顶上方 3.5 / 8），
  ;; 不要右对齐到 xTL-4 —— 那会压到最下一根高程刻度的数字上。
  (zdm:t2 (list (+ xTL 1.0) (+ yTB 3.5)) 2.5
          (strcat "横  1:" (itoa (fix hs))) "ZDM-TEXT" 0 7)
  (zdm:t2 (list (+ xTL 1.0) (+ yTB 8.0)) 2.5
          (strcat "竖  1:" (itoa (fix (/ hs kz)))) "ZDM-TEXT" 0 7)

  ;; ---- 设计地面线 ----
  (setq nw 0)
  (setq txt nil)
  (foreach zz data
    (setq txt (cons (list (nth nw wellX)
                          (+ ySec (* (- (nth 2 zz) E0) yf))) txt))
    (setq nw (1+ nw))
  )
  (zdm:pw (reverse txt) "ZDM-GL" 0.60 7)

  ;; ---- 管底线 / 管顶线 ----
  (setq nw 0)
  (setq txt nil)
  (foreach zz data
    (setq txt (cons (list (nth nw wellX)
                          (+ ySec (* (- (nth 3 zz) E0) yf))) txt))
    (setq nw (1+ nw))
  )
  (zdm:pw (reverse txt) "ZDM-DL" 0.20 3)
  (setq nw 0)
  (setq txt nil)
  (foreach zz data
    (setq txt (cons (list (nth nw wellX)
                          (+ ySec (* (- (+ (nth 3 zz) (/ (atof (zdm:istr (nth 4 zz))) 1000.0)) E0) yf)))
                    txt))
    (setq nw (1+ nw))
  )
  (zdm:pw (reverse txt) "ZDM-DL" 0.20 3)

  ;; ---- 井竖线 + 顶部横档 + 井号 ----
  (setq nw 0)
  (foreach zz data
    (setq xx (nth nw wellX))
    (zdm:lw (list xx ySec) (list xx yTop) "ZDM-MH" 25)
    (zdm:lw (list (- xx 2.0) yTop) (list (+ xx 2.0) yTop) "ZDM-MH" 25)
    (zdm:t2 (list xx (+ yTop 8.0)) 2.5 (nth 0 zz) "ZDM-MH" 1 7)
    (setq nw (1+ nw))
  )

  ;; ---- 管段标注（可选） ----
  (if (/= (atoi (zdm:s (zdm:pget "标注管段" 0))) 0)
    (progn
      (setq idx 0)
      (while (< idx (1- wcnt))
        (setq prv (nth idx data) zz (nth (1+ idx) data))
        (setq LL (- (nth 1 zz) (nth 1 prv)))
        (setq ii (if (> LL 0.0) (/ (* (- (nth 3 prv) (nth 3 zz)) 1000.0) LL) 0.0))
        (setq xx (/ (+ (nth idx wellX) (nth (1+ idx) wellX)) 2.0))
        (setq yy (+ ySec (* (- (+ (nth 3 prv) (/ (- (nth 3 zz) (nth 3 prv)) 2.0)) E0) yf) 7.0))
        (zdm:t2 (list xx yy) 1.8
                (strcat "D" (zdm:istr (nth 4 prv))
                        "  i=" (zdm:fmt ii 1) "‰  L=" (zdm:fmt LL 1) "m")
                "ZDM-DIM" 1 1)
        (setq idx (1+ idx))
      )
    )
  )

  ;; ---- 图名 ----
  (zdm:t2 (list (/ (+ xTL xTR) 2.0) (- iy 8.0)) 4.0
          (zdm:s (zdm:pget "图名" "污水管纵断面图")) "ZDM-TEXT" 1 7)

  (princ (strcat "\n完成：共 " (itoa wcnt) " 个井点，表格宽 "
                 (rtos (- xTR xTL) 2 1) " mm，行高合计 " (rtos TABH 2 1) " mm。"))
  (princ (strcat "\n图幅 X " (rtos (- xTL 30.0) 2 1) "~" (rtos xTR 2 1)
                 "，Y " (rtos (- iy 12.0) 2 1) "~" (rtos (+ yTop 12.0) 2 1) "（mm）。"))
  (princ)
)

;; ---------- 4. 命令 ----------
(defun c:ZDM (/ path res rows prs data dir pt)
  (zd:on)
  (setq path (getfiled "选择纵断面数据（Excel）" "" "xlsx" 16))
  (if (zdm:blank path)
    (zd:err "未选择文件。")
    (progn
      ;; 先直接读 Excel；失败则用 PowerShell 把各表导成 CSV 再读
      (setq res (zdm:com-read path))
      (if res
        (setq rows (car res) prs (cdr res))
        (progn
          (setq dir (zdm:xl-export path))
          (if dir
            (setq rows (zdm:read-csv (strcat dir "sheet1.csv"))
                  prs  (zdm:read-csv (strcat dir "sheet2.csv"))
            )
          )
        )
      )
      (if (not rows)
        (zd:err "读 Excel 失败：确认装了 Excel/WPS、文件未被占用；也可另存 CSV 用 ZDMC。")
        (progn
          (setq *zdm:par* (zdm:pairs prs))
          (setq data (zdm:data rows))
          (if (< (length data) 2)
            (zd:err "数据表有效行少于 2 行（第 1 张表应是数据，第 1 行表头）。")
            (progn
              (setq pt (getpoint "\n指定纵断面图插入点(表格左下角) <回车用参数值>:"))
              (if pt
                (zdm:draw3 data (car pt) (cadr pt))
                (zdm:draw3 data (atof (zdm:s (zdm:pget "插入点X" 0)))
                           (atof (zdm:s (zdm:pget "插入点Y" 0)))
                )
              )
            )
          )
        )
      )
    )
  )
  (zd:off)
  (princ)
)

;; CSV 版（列序与 Excel 相同，第 1 行标题；可用记事本另存 ANSI）
(defun c:ZDMC (/ path f line lines ch rows data pt)
  (zd:on)
  (setq path (getfiled "选择 CSV 数据" "" "csv" 16))
  (if (zdm:blank path)
    (zd:err "未选择文件。")
    (progn
      (if (zdm:isxlsx path)
        (zd:err (strcat "这个 .csv 其实是 xlsx 改了扩展名（文件头是 PK，不是文本）。"
                        "\n办法一：Excel 里 文件-另存为-选「CSV (逗号分隔)」；"
                        "\n办法二：直接用 ZDM 读 xlsx。"))
        (progn
          (setq f (open path "r"))
          (if (not f)
            (zd:err "文件打不开（可能正被 Excel 占用）。")
            (progn
              (setq lines nil)
              (while (setq line (read-line f))
                (if (not (zdm:blank line))
                  (setq lines (cons line lines))
                )
              )
              (close f)
              (setq lines (reverse lines))
              (if (not lines)
                (zd:err "文件里没有内容。")
                (progn
                  (setq ch (zdm:delim (zdm:bestline lines)))
                  (setq rows nil)
                  (foreach line lines
                    (setq rows (cons (zdm:pline line ch) rows))
                  )
                  (setq rows (reverse rows))
                  (setq *zdm:par* nil)
                  (setq data (zdm:data rows))
                  (if (< (length data) 2)
                    (zd:err (strcat "CSV 有效行不足 2 行：读到 " (itoa (length lines)) " 行，按分隔符「"
                                    (if (= ch "\t") "制表符" ch) "」切，第 1 行只有 "
                                    (itoa (length (car rows))) " 列。表头应为 井号,桩号,地面高程,管底高程,管径 五列以上。"))
                    (progn
                      (setq pt (getpoint "\n指定纵断面图插入点(表格左下角) <回车用参数值>:"))
                      (if pt
                        (zdm:draw3 data (car pt) (cadr pt))
                        (zdm:draw3 data (atof (zdm:s (zdm:pget "插入点X" 0)))
                                   (atof (zdm:s (zdm:pget "插入点Y" 0)))
                        )
                      )
                    )
                  )
                )
              )
            )
          )
        )
      )
    )
  )
  (zd:off)
  (princ)
)


(princ "\n;; 纵断面插件已加载： ZDM 读Excel生成纵断面 | ZDMC 读CSV")
(princ)
