# -*- coding: utf-8 -*-
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
import pymysql
c = pymysql.connect(host="localhost", user="root", password="morelove2",
                    database="ai database search", cursorclass=pymysql.cursors.DictCursor)
cur = c.cursor()
# 同一立项编码是否可能同时有单一业权和多业权行
cur.execute("""SELECT TRIM(lixiang_code) k, COUNT(DISTINCT TRIM(ownership_attr)) d
  FROM profit_debt_cur WHERE period_month='202610' GROUP BY k HAVING d > 1""")
amb = cur.fetchall()
print("debt_cur 中业权属性不一致的立项编码数:", len(amb), "样例:", [r["k"] for r in amb[:5]])
# 目标月编码能从 debt_cur 借到业权属性的比例
cur.execute("""SELECT COUNT(*) n FROM profit_debt_target t
  WHERE t.period_month='202610' AND EXISTS (
    SELECT 1 FROM profit_debt_cur c WHERE c.period_month='202610' AND TRIM(c.lixiang_code)=TRIM(t.lixiang_code))""")
hit = cur.fetchone()["n"]
cur.execute("SELECT COUNT(*) n FROM profit_debt_target WHERE period_month='202610'")
print(f"目标月编码在 debt_cur 可借到业权属性: {hit}/{cur.fetchone()['n']}")
c.close()
