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

package com.ragent.ai.ragent.ingestion.domain.settings;

import lombok.AllArgsConstructor;
import lombok.Builder;
import lombok.Data;
import lombok.NoArgsConstructor;

import java.util.Map;

/**
 * JSON展平节点设置实体类
 * 定义将嵌套JSON结构展平为独立块的配置参数
 */
@Data
@NoArgsConstructor
@AllArgsConstructor
@Builder
public class JsonFlattenSettings {

    /**
     * 目标数组的JSONPath路径
     * 支持嵌套路径，如 "series[*].skus" 或 "products[*].variants[*]"
     */
    private String targetArrayPath;

    /**
     * 需要从父级结构注入的上下文字段
     * key: 注入后的字段名
     * value: JSONPath路径（相对于根节点，如 "/brand", "/categories[*]/category_name"）
     */
    private Map<String, String> contextInject;

    /**
     * 输出分隔符
     * 用于分隔每个展平后的条目
     */
    @Builder.Default
    private String separator = "\n__ITEM_BOUNDARY__\n";

    /**
     * 输出格式
     * - key_value_pairs: 展平为 key: value 格式（默认）
     * - json: 保持JSON格式
     */
    @Builder.Default
    private String outputFormat = "key_value_pairs";

    /**
     * 是否保留原始JSON字段名
     * 设为true时，使用原始字段名；设为false时，使用驼峰命名
     */
    @Builder.Default
    private boolean preserveFieldNames = true;

    /**
     * 数组索引字段名
     * 如果需要记录每个元素在原数组中的索引，设置此字段名
     * 如设为 "index" 则输出中会包含 index: 0, index: 1 等
     */
    private String indexField;
}
