BASE_COLUMNS = ["序号", "姓名", "身份证号", "岗位", "单位", "用工性质"]

CERT_COLUMNS = ["证书大类", "证书名称", "证书编号", "证书到期时间", "发证机构", "备注"]

REQUIRED_COLUMNS = BASE_COLUMNS + CERT_COLUMNS[:-1]

CERT_CATEGORIES = ["特种作业证", "特种设备证", "安防证"]

EXPIRING_SOON_DAYS = 90
