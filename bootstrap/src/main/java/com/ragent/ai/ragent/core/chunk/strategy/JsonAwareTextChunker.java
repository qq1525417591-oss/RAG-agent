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

package com.ragent.ai.ragent.core.chunk.strategy;

import cn.hutool.core.util.IdUtil;
import com.fasterxml.jackson.core.JsonProcessingException;
import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;
import com.ragent.ai.ragent.core.chunk.ChunkingMode;
import com.ragent.ai.ragent.core.chunk.ChunkingOptions;
import com.ragent.ai.ragent.core.chunk.ChunkingStrategy;
import com.ragent.ai.ragent.core.chunk.JsonAwareOptions;
import com.ragent.ai.ragent.core.chunk.VectorChunk;
import lombok.RequiredArgsConstructor;
import org.springframework.stereotype.Component;

import java.util.ArrayList;
import java.util.List;

/**
 * JSON 感知分块器
 * <p>
 * 核心策略：解析 JSON → 找到第一个数组节点 → 按数组元素切分。
 * 每个数组元素（SKU 对象）作为独立 chunk 单元，保证 SKU 不会被截断。
 * 如果单个元素超过 maxChars，强制作为一个块。
 * 如果元素太小，多个相邻元素合并为一个块。
 */
@Component
@RequiredArgsConstructor
public class JsonAwareTextChunker implements ChunkingStrategy {

    private final ObjectMapper objectMapper;

    @Override
    public ChunkingMode getType() {
        return ChunkingMode.JSON_AWARE;
    }

    @Override
    public List<VectorChunk> chunk(String text, ChunkingOptions config) {
        if (text == null || text.isBlank()) {
            return List.of();
        }

        JsonAwareOptions opts = (JsonAwareOptions) config;
        int maxChars = opts.maxChars();

        // 1. 解析 JSON
        JsonNode root;
        try {
            root = objectMapper.readTree(text);
        } catch (JsonProcessingException e) {
            // JSON 解析失败，降级为固定大小切分（保留原文）
            return fallbackToFixedSize(text, maxChars);
        }

        // 2. 找到第一个数组节点
        JsonNode arrayNode = findFirstArray(root);
        if (arrayNode == null || !arrayNode.isArray() || arrayNode.isEmpty()) {
            // 没有数组，降级为固定大小
            return fallbackToFixedSize(text, maxChars);
        }

        // 3. 按数组元素分块
        List<String> elementTexts = new ArrayList<>();
        for (JsonNode element : arrayNode) {
            try {
                elementTexts.add(objectMapper.writeValueAsString(element));
            } catch (JsonProcessingException e) {
                // 序列化失败，跳过该元素
            }
        }

        if (elementTexts.isEmpty()) {
            return fallbackToFixedSize(text, maxChars);
        }

        // 4. 打包成 chunk（相邻小元素合并，大元素独立）
        List<VectorChunk> chunks = new ArrayList<>();
        StringBuilder currentGroup = new StringBuilder();
        int currentSize = 0;
        int chunkIndex = 0;

        for (int i = 0; i < elementTexts.size(); i++) {
            String element = elementTexts.get(i);
            int elemLen = element.length();

            if (currentGroup.isEmpty()) {
                // 当前组为空，直接放入
                currentGroup.append(element);
                currentSize = elemLen;
            } else if (currentSize + elemLen + 1 <= maxChars) {
                // 合并后不超过 max，追加
                currentGroup.append(",").append(element);
                currentSize += elemLen + 1;
            } else {
                // 超过 max，先保存当前组
                if (currentSize > 0) {
                    chunks.add(buildChunk(currentGroup.toString(), chunkIndex++));
                    currentGroup.setLength(0);
                    currentSize = 0;
                }
                // 当前元素太大，单独成块
                if (elemLen > maxChars) {
                    chunks.add(buildChunk(element, chunkIndex++));
                } else {
                    currentGroup.append(element);
                    currentSize = elemLen;
                }
            }
        }

        // 处理最后一组
        if (currentSize > 0) {
            chunks.add(buildChunk(currentGroup.toString(), chunkIndex++));
        }

        return chunks.isEmpty() ? List.of(buildChunk(text, 0)) : chunks;
    }

    /**
     * 递归查找 JSON 树中第一个非空数组节点
     */
    private JsonNode findFirstArray(JsonNode node) {
        if (node.isArray() && node.size() > 0) {
            // 排除纯字符串/纯数字数组，只返回对象数组
            for (JsonNode element : node) {
                if (element.isObject()) {
                    return node;
                }
            }
            // 数组存在但全是原始值，找子节点的数组
        }

        var it = node.fields();
        while (it.hasNext()) {
            var entry = it.next();
            JsonNode result = findFirstArray(entry.getValue());
            if (result != null) {
                return result;
            }
        }

        // 也检查数组子节点
        for (int i = 0; i < node.size(); i++) {
            JsonNode result = findFirstArray(node.get(i));
            if (result != null) {
                return result;
            }
        }

        return null;
    }

    private VectorChunk buildChunk(String content, int index) {
        return VectorChunk.builder()
                .content(content)
                .index(index)
                .chunkId(IdUtil.getSnowflakeNextIdStr())
                .build();
    }

    /**
     * 降级策略：固定大小切分（按行切，保证 JSON 不被截断）
     */
    private List<VectorChunk> fallbackToFixedSize(String text, int maxChars) {
        List<VectorChunk> chunks = new ArrayList<>();
        String[] lines = text.split("\n", -1);
        StringBuilder current = new StringBuilder();
        int chunkIndex = 0;

        for (String line : lines) {
            if (current.length() + line.length() + 1 > maxChars) {
                if (current.length() > 0) {
                    chunks.add(buildChunk(current.toString(), chunkIndex++));
                    current.setLength(0);
                }
                // 单行超长，保留原文
                if (line.length() > maxChars) {
                    chunks.add(buildChunk(line, chunkIndex++));
                } else {
                    current.append(line);
                }
            } else {
                if (current.length() > 0) {
                    current.append("\n");
                }
                current.append(line);
            }
        }

        if (current.length() > 0) {
            chunks.add(buildChunk(current.toString(), chunkIndex++));
        }

        return chunks.isEmpty() ? List.of(buildChunk(text, 0)) : chunks;
    }
}
