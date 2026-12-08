# -*- coding: utf-8 -*-
r"""
公共模块: MySQL 连接配置 + 日志
===============================

库: translate (独立库，与 ai search database 分离)
表:
  flow_data   流程大字段表(含 大字段 / 流程说明)
  sample_map  模板id -> 流程说明id 映射表

注意: 本机 secure_file_priv = NULL，LOAD DATA INFILE / SELECT INTO OUTFILE 均不可用，
      导入导出一律走客户端协议(Python 分批 INSERT / 分批 SELECT)。
"""

import os
import codecs
import datetime

import pymysql


# ---------------------------- 连接配置 ----------------------------
DB = dict(
    host="localhost",
    port=3306,
    user="root",
    password="morelove2",
    charset="utf8mb4",
)
DATABASE = "translate"      # 独立库

# ---------------------------- 文件配置 ----------------------------
WORK_DIR = r"D:\临时工作"
CSV_FILE = os.path.join(WORK_DIR, "select数据.csv")
SAMPLE_FILE = os.path.join(WORK_DIR, "sample.xlsx")
OUT_XLSX = os.path.join(WORK_DIR, "select数据_解析结果.xlsx")
OUT_CSV = os.path.join(WORK_DIR, "select数据_解析结果.csv")

TABLE = "flow_data"
SAMPLE_TABLE = "sample_map"

# flow_data 业务列(与 CSV 表头一致)
CSV_COLUMNS = ["流程编码", "流程模板名称", "流程模板ID", "流程标题", "流程实例ID", "大字段"]

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LOG_DIR = os.path.join(BASE_DIR, "logs")


# ---------------------------- CESU-8 解码修复 ----------------------------
def _cesu8_handler(exc):
    """还原 Java CESU-8 写的 emoji。

    现象: 补充平面字符(emoji)被拆成两个代理项各自做 UTF-8 编码,
    得到 ED A0 BC ED B8 B7 这类字节, 标准 utf-8 解码器直接报
    "invalid continuation byte"。这里把 6 字节代理对还原成真正的 emoji。
    """
    obj = exc.object
    start = exc.start
    seg = obj[start:min(start + 6, len(obj))]
    try:
        s = seg.decode("utf-8", "surrogatepass")
    except Exception:
        return "\ufffd", start + 1
    if len(s) >= 2:
        hi, lo = ord(s[0]), ord(s[1])
        if 0xD800 <= hi <= 0xDBFF and 0xDC00 <= lo <= 0xDFFF:
            cp = 0x10000 + ((hi - 0xD800) << 10) + (lo - 0xDC00)
            return chr(cp), start + 6
    return "\ufffd", max(exc.end, start + 3)


def register_cesu8() -> None:
    """注册自定义错误处理器(注册后 open(..., errors='cesu8') 可用)。"""
    codecs.register_error("cesu8", _cesu8_handler)


# ---------------------------- 工具 ----------------------------
def log(msg: str) -> None:
    """控制台 + 日志文件双写。"""
    os.makedirs(LOG_DIR, exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    line = f"[{ts}] {msg}"
    print(line, flush=True)
    with open(os.path.join(LOG_DIR, "run.log"), "a", encoding="utf-8") as f:
        f.write(line + "\n")


def get_conn(use_db: bool = True):
    """建立连接(长超时)，可选切换到目标库。"""
    conn = pymysql.connect(
        host=DB["host"], port=DB["port"], user=DB["user"],
        password=DB["password"], charset=DB["charset"],
        connect_timeout=30, read_timeout=7200, write_timeout=7200,
        autocommit=False,
    )
    cur = conn.cursor()
    cur.execute("SET SESSION wait_timeout = 7200")
    cur.execute("SET SESSION interactive_timeout = 7200")
    cur.execute("SET SESSION net_read_timeout = 7200")
    cur.execute("SET SESSION net_write_timeout = 7200")
    if use_db:
        cur.execute(f"USE `{DATABASE}`")
    return conn, cur


def ensure_database() -> None:
    """建库 + 建表(幂等)。"""
    conn, cur = get_conn(use_db=False)
    try:
        cur.execute(
            f"CREATE DATABASE IF NOT EXISTS `{DATABASE}` "
            f"DEFAULT CHARSET utf8mb4 COLLATE utf8mb4_general_ci"
        )
        conn.commit()
    finally:
        conn.close()


def has_index(table: str, index: str) -> bool:
    """判断索引是否已存在。"""
    conn, cur = get_conn()
    try:
        cur.execute(
            "SELECT COUNT(*) FROM information_schema.STATISTICS "
            "WHERE TABLE_SCHEMA=%s AND TABLE_NAME=%s AND INDEX_NAME=%s",
            (DATABASE, table, index),
        )
        return cur.fetchone()[0] > 0
    finally:
        conn.close()
