/*
 * Licensed to the Apache Software Foundation (ASF) under one or more
 * contributor license agreements.  See the NOTICE file distributed with
 * this work for additional information regarding copyright ownership.
 * The ASF licenses this file to You under the Apache License, Version 2.0
 * (the "License"); you may not use this file except in compliance with
 * the License.  You may obtain a copy of the License at
 *
 *     http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

package com.ragent.ai.ragent.rag.config;

import lombok.Data;
import org.springframework.boot.context.properties.ConfigurationProperties;
import org.springframework.context.annotation.Configuration;



/**
 * 自定义链接配置
 *
 * <p>
 * 管理系统中各入口的跳转链接（GitHub、官方文档、哔哩哔哩），
 * 支持运行时通过管理后台修改。
 * </p>
 *
 * <pre>
 * 示例配置：
 *
 * app:
 *   links:
 *     github: https://github.com/your-org/your-repo
 *     docs: https://your-docs-site.com
 *     bilibili: https://space.bilibili.com/your-id
 * </pre>
 */
@Data
@Configuration
@ConfigurationProperties(prefix = "app.links")
public class LinkProperties {

    /** GitHub 仓库链接 */
    private String github = "";

    /** 官方文档链接 */
    private String docs = "";

    /** 哔哩哔哩链接 */
    private String bilibili = "";
}
