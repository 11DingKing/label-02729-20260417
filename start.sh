#!/bin/bash
# -*- coding: utf-8 -*-
# Excel 文件批量合并工具 - 根目录启动脚本
set -e
cd "$(dirname "$0")/frontend-app"
exec ./start.sh
