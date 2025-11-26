
-- 获取数据库用户信息
SELECT
    row_number() over(
        order by
            dba.USERNAME
    ) as 序号,
    'DAMENG' as 数据库名称,
    'DM前置库-{db_name}' as 数据库所在级别,
    '清洗子系统' as 使用业务,
    'DM' AS 类型,
    '{db_host}' as IP地址,
    null as 授信访问白名单,
    dba.USERNAME AS 源库账号,
    '系统权限' AS 账户权限级别,
    'N/A' AS 权限管控账号,
    'SYSDBA' AS 映射权限管控账号,
    '尚X' as 使用人员,
    LISTAGG(DISTINCT dr.GRANTED_ROLE, ', ') WITHIN GROUP(
        ORDER BY
            dr.GRANTED_ROLE
    ) AS 帐号角色,
    '安全审计' as 安全管控措施,
    CASE
        WHEN dba.ACCOUNT_STATUS = 'OPEN' THEN '启用'
        ELSE '禁用'
    END AS 账号状态,
    LISTAGG(
        DISTINCT pp.PRIVILEGE,
        ', '
    ) WITHIN GROUP(
        ORDER BY
            pp.PRIVILEGE
    ) AS 账户权限,
    '尚X' as 责任人,
    '185XXXXX069' as 电话,
    '数重' as 归属单位
FROM
    DBA_USERS dba
    LEFT JOIN DBA_SYS_PRIVS pp ON dba.USERNAME = pp.GRANTEE
    LEFT JOIN DBA_ROLE_PRIVS dr ON dba.USERNAME = dr.GRANTEE
GROUP BY
    dba.USERNAME,
    dba.ACCOUNT_STATUS,
    dba.CREATED,
    dba.EXPIRY_DATE
ORDER BY
    dba.USERNAME;
