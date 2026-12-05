# -*- coding: utf-8 -*-
"""
支持三种命令行用法：

    python -m pdf2word 输入.pdf                          # PDF 转 Word
    python -m pdf2word split 输入.pdf --pages 1-3        # PDF 拆分
    python -m pdf2word xlsx 输入.pdf                     # PDF 表格转 Excel
"""

import sys

from .cli.main import main

if __name__ == "__main__":
    argv = sys.argv[1:]
    if argv and argv[0] == "split":
        from .cli.split import main as split_main

        sys.exit(split_main(argv[1:]))
    if argv and argv[0] == "xlsx":
        from .cli.xlsx import main as xlsx_main

        sys.exit(xlsx_main(argv[1:]))
    sys.exit(main())
