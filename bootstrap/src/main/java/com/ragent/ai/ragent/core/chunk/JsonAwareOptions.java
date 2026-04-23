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

package com.ragent.ai.ragent.core.chunk;

/**
 * JSON 感知分块配置
 */
public record JsonAwareOptions(
        /**
         * 最大块字符数。当单个数组元素超过此值时，强制作为一个块。
         */
        int maxChars
) implements ChunkingOptions {

    /**
     * 获取策略标识
     */
    public String strategy() {
        return "json_aware";
    }

    /**
     * 导出为 JSON 配置字符串
     */
    public String toConfigString() {
        return "{\"maxChars\":" + maxChars + "}";
    }

    @Override
    public java.util.Map<String, Integer> toConfigMap() {
        return java.util.Map.of("maxChars", maxChars);
    }
}
