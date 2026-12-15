经书申请弹窗｜大字醒目版
基于已测试的 book_application_notice_update.zip，仅修改 app.py 内公告样式、日期强调和关闭按钮文字，不修改资格、截止时间、签到、数据库或 WhatsApp。
安装：备份当前 app.py；本包只需复制 app.py 覆盖此前已经安装公告功能的 app.py。attendance_service.py 保持上次版本。若尚未安装上次更新，请先安装上次的两个文件。
本包另附原有两组测试及未改动的 attendance_service.py（供解压目录中测试使用，不必覆盖项目）。在解压目录执行 python test_book_notice_offline.py 和 python test_book_notice.py。
本次验证：语法编译、12项离线测试通过，Chromium 桌面及两种手机尺寸的独立公告片段测试通过，关闭与到期移除通过。当前环境无 Flask，未重新运行13项Flask测试，未接触正式数据库或部署。完整项目静态样式及实际手机待本地确认。
