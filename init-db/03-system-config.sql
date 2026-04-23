-- 系统配置表
-- 用于持久化管理后台的系统配置（AI 模型、查询改写、链接等）

CREATE TABLE IF NOT EXISTS t_system_config (
    id              VARCHAR(20)  NOT NULL PRIMARY KEY,
    config_key      VARCHAR(64)  NOT NULL,
    config_value    TEXT         NOT NULL,
    description     VARCHAR(255),
    create_by       VARCHAR(64),
    update_by       VARCHAR(64),
    create_time     TIMESTAMP    DEFAULT CURRENT_TIMESTAMP,
    update_time     TIMESTAMP    DEFAULT CURRENT_TIMESTAMP,
    deleted         SMALLINT     DEFAULT 0,
    CONSTRAINT uk_config_key UNIQUE (config_key)
);

COMMENT ON TABLE t_system_config IS '系统配置表（持久化管理后台配置）';
COMMENT ON COLUMN t_system_config.id IS '主键 ID';
COMMENT ON COLUMN t_system_config.config_key IS '配置键（唯一标识），如 ai_config, query_rewrite_config';
COMMENT ON COLUMN t_system_config.config_value IS '配置值（JSON 格式）';
COMMENT ON COLUMN t_system_config.description IS '配置描述';
COMMENT ON COLUMN t_system_config.create_by IS '创建人';
COMMENT ON COLUMN t_system_config.update_by IS '更新人';
COMMENT ON COLUMN t_system_config.create_time IS '创建时间';
COMMENT ON COLUMN t_system_config.update_time IS '更新时间';
COMMENT ON COLUMN t_system_config.deleted IS '是否删除 0：正常 1：删除';

CREATE INDEX idx_config_key ON t_system_config (config_key);
