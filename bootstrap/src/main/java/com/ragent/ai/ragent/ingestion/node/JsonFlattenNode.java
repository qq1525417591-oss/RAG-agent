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

package com.ragent.ai.ragent.ingestion.node;

import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;
import com.fasterxml.jackson.databind.node.ObjectNode;
import com.ragent.ai.ragent.ingestion.domain.context.IngestionContext;
import com.ragent.ai.ragent.ingestion.domain.enums.IngestionNodeType;
import com.ragent.ai.ragent.ingestion.domain.pipeline.NodeConfig;
import com.ragent.ai.ragent.ingestion.domain.result.NodeResult;
import com.ragent.ai.ragent.ingestion.domain.settings.JsonFlattenSettings;
import lombok.extern.slf4j.Slf4j;
import org.springframework.stereotype.Component;
import org.springframework.util.StringUtils;

import java.util.*;

/**
 * JSON展平节点
 * 将嵌套的JSON结构展平为独立的文本块，支持上下文注入
 * 适用于品牌报价单、产品目录等嵌套JSON数据的分块处理
 */
@Slf4j
@Component
public class JsonFlattenNode implements IngestionNode {

    private final ObjectMapper objectMapper;

    public JsonFlattenNode(ObjectMapper objectMapper) {
        this.objectMapper = objectMapper;
    }

    @Override
    public String getNodeType() {
        return IngestionNodeType.JSON_FLATTEN.getValue();
    }

    @Override
    public NodeResult execute(IngestionContext context, NodeConfig config) {
        String rawText = context.getRawText();
        log.info("JSON展平节点开始执行，原始文本长度={}", rawText == null ? 0 : rawText.length());

        if (!StringUtils.hasText(rawText)) {
            return NodeResult.fail(new RuntimeException("JSON展平节点缺少原始文本"));
        }

        JsonFlattenSettings settings = parseSettings(config.getSettings());
        if (settings == null) {
            log.warn("JSON展平节点配置为null，使用默认配置");
            settings = JsonFlattenSettings.builder().build();
        }

        try {
            JsonNode rootNode = objectMapper.readTree(rawText);
            List<String> flattenedItems = new ArrayList<>();

            // 解析目标数组路径
            String targetPath = settings.getTargetArrayPath();
            log.info("JSON展平节点配置: targetPath={}, separator={}", targetPath, settings.getSeparator());

            if (!StringUtils.hasText(targetPath)) {
                return NodeResult.fail(new RuntimeException("JSON展平节点未配置targetArrayPath"));
            }

            // 收集上下文字段
            Map<String, JsonNode> contextFields = collectContextFields(rootNode, settings.getContextInject());
            log.info("JSON展平节点收集到 {} 个上下文字段", contextFields.size());

            // 遍历目标数组
            List<JsonNode> targetItems = resolvePath(rootNode, targetPath);
            log.info("JSON展平节点找到 {} 个目标项, path={}", targetItems.size(), targetPath);
            if (targetItems.isEmpty()) {
                log.warn("JSON展平节点未找到任何目标项，打印JSON根节点字段:");
                rootNode.fieldNames().forEachRemaining(name ->
                    log.warn("  根节点字段: {}", name));
                // 返回成功但保留原始文本
                return NodeResult.ok("未找到目标数组元素，保留原始文本");
            }
            log.info("第一个目标项: {}", targetItems.get(0).getNodeType());

            // 处理每个目标项
            for (int i = 0; i < targetItems.size(); i++) {
                JsonNode item = targetItems.get(i);
                String flattened = flattenItem(item, contextFields, settings, i);
                flattenedItems.add(flattened);
            }

            // 按分隔符连接
            String separator = settings.getSeparator();
            if (separator == null) {
                separator = "\n__SKU_BOUNDARY__\n";
            }
            String result = String.join(separator, flattenedItems);

            // 更新上下文
            context.setRawText(result);
            log.info("JSON展平完成，共处理 {} 个元素，输出文本长度={}", flattenedItems.size(), result.length());

            return NodeResult.ok("JSON展平完成，处理 " + flattenedItems.size() + " 个元素");

        } catch (Exception e) {
            log.error("JSON展平失败", e);
            return NodeResult.fail(new RuntimeException("JSON展平失败: " + e.getMessage(), e));
        }
    }

    /**
     * 解析配置
     */
    private JsonFlattenSettings parseSettings(JsonNode node) {
        if (node == null || node.isNull()) {
            return JsonFlattenSettings.builder().build();
        }
        return objectMapper.convertValue(node, JsonFlattenSettings.class);
    }

    /**
     * 收集上下文字段
     */
    private Map<String, JsonNode> collectContextFields(JsonNode root, Map<String, String> contextInject) {
        Map<String, JsonNode> result = new LinkedHashMap<>();
        if (contextInject == null || contextInject.isEmpty()) {
            return result;
        }

        for (Map.Entry<String, String> entry : contextInject.entrySet()) {
            String fieldName = entry.getKey();
            String path = entry.getValue();
            if (!StringUtils.hasText(path)) {
                continue;
            }

            // 移除路径开头的 /
            String cleanPath = path.startsWith("/") ? path.substring(1) : path;

            List<JsonNode> values = resolvePath(root, cleanPath);
            if (!values.isEmpty()) {
                // 如果只有一个值，直接使用；否则用数组
                if (values.size() == 1) {
                    result.put(fieldName, values.get(0));
                } else {
                    result.put(fieldName, objectMapper.valueToTree(values));
                }
            }
        }
        return result;
    }

    /**
     * 解析JSONPath-like路径
     * 支持简单路径如 "categories"、嵌套如 "categories.series"、数组如 "categories[*].series[*].skus"
     */
    @SuppressWarnings("unchecked")
    private List<JsonNode> resolvePath(JsonNode root, String path) {
        List<JsonNode> result = new ArrayList<>();
        resolvePathRecursive(root, path.split("\\."), 0, result);
        return result;
    }

    private void resolvePathRecursive(JsonNode current, String[] parts, int index, List<JsonNode> result) {
        if (index >= parts.length || current == null) {
            if (current != null && index >= parts.length) {
                result.add(current);
            }
            return;
        }

        String part = parts[index];

        // 处理通配符 [*]
        if (part.contains("[*]")) {
            String key = part.replace("[*]", "");
            if (key.isEmpty()) {
                // 纯 [*] 情况，直接遍历数组
                if (current.isArray()) {
                    for (JsonNode element : current) {
                        resolvePathRecursive(element, parts, index + 1, result);
                    }
                }
            } else {
                // 有前缀的 [*] 如 series[*]
                if (current.isArray()) {
                    for (JsonNode element : current) {
                        JsonNode value = element.get(key);
                        if (value != null) {
                            resolvePathRecursive(value, parts, index + 1, result);
                        }
                    }
                } else if (current.isObject()) {
                    JsonNode value = current.get(key);
                    if (value != null) {
                        resolvePathRecursive(value, parts, index + 1, result);
                    }
                }
            }
        } else {
            // 普通字段
            JsonNode value = current.get(part);
            if (value != null) {
                if (value.isArray()) {
                    // 如果是数组，遍历每个元素
                    for (JsonNode element : value) {
                        resolvePathRecursive(element, parts, index + 1, result);
                    }
                } else {
                    resolvePathRecursive(value, parts, index + 1, result);
                }
            }
        }
    }

    /**
     * 展平单个元素
     */
    private String flattenItem(JsonNode item, Map<String, JsonNode> contextFields,
                               JsonFlattenSettings settings, int index) {
        String outputFormat = settings.getOutputFormat();
        if ("json".equalsIgnoreCase(outputFormat)) {
            return flattenToJson(item, contextFields, settings, index);
        } else {
            return flattenToKeyValuePairs(item, contextFields, settings, index);
        }
    }

    /**
     * 展平为JSON格式
     */
    private String flattenToJson(JsonNode item, Map<String, JsonNode> contextFields,
                                JsonFlattenSettings settings, int index) {
        ObjectNode result = objectMapper.createObjectNode();

        // 添加上下文字段
        for (Map.Entry<String, JsonNode> entry : contextFields.entrySet()) {
            result.set(entry.getKey(), entry.getValue());
        }

        // 添加索引字段
        String indexField = settings.getIndexField();
        if (StringUtils.hasText(indexField)) {
            result.put(indexField, index);
        }

        // 合并原始字段
        if (item.isObject()) {
            item.fields().forEachRemaining(field -> {
                result.set(field.getKey(), field.getValue());
            });
        } else {
            result.set("value", item);
        }

        return result.toString();
    }

    /**
     * 展平为 key: value 格式
     */
    private String flattenToKeyValuePairs(JsonNode item, Map<String, JsonNode> contextFields,
                                          JsonFlattenSettings settings, int index) {
        StringBuilder sb = new StringBuilder();

        // 添加上下文字段
        for (Map.Entry<String, JsonNode> entry : contextFields.entrySet()) {
            String value = extractValue(entry.getValue());
            sb.append(entry.getKey()).append(": ").append(value).append("\n");
        }

        // 添加索引字段
        String indexField = settings.getIndexField();
        if (StringUtils.hasText(indexField)) {
            sb.append(indexField).append(": ").append(index).append("\n");
        }

        // 展平原始字段
        flattenNode(item, sb, "");

        return sb.toString().trim();
    }

    /**
     * 递归展平JsonNode为key-value格式
     */
    private void flattenNode(JsonNode node, StringBuilder sb, String prefix) {
        if (node.isObject()) {
            Iterator<Map.Entry<String, JsonNode>> fields = node.fields();
            while (fields.hasNext()) {
                Map.Entry<String, JsonNode> field = fields.next();
                String key = prefix.isEmpty() ? field.getKey() : prefix + "." + field.getKey();
                JsonNode value = field.getValue();

                if (value.isObject() || value.isArray()) {
                    flattenNode(value, sb, key);
                } else {
                    sb.append(key).append(": ").append(extractValue(value)).append("\n");
                }
            }
        } else if (node.isArray()) {
            for (int i = 0; i < node.size(); i++) {
                String key = prefix + "[" + i + "]";
                JsonNode element = node.get(i);
                if (element.isObject() || element.isArray()) {
                    flattenNode(element, sb, key);
                } else {
                    sb.append(key).append(": ").append(extractValue(element)).append("\n");
                }
            }
        } else {
            sb.append(prefix).append(": ").append(extractValue(node)).append("\n");
        }
    }

    /**
     * 从JsonNode提取字符串值
     */
    private String extractValue(JsonNode node) {
        if (node == null || node.isNull()) {
            return "";
        }
        if (node.isTextual()) {
            return node.asText();
        }
        if (node.isNumber()) {
            return node.isIntegralNumber() ? String.valueOf(node.asLong()) : String.valueOf(node.asDouble());
        }
        if (node.isBoolean()) {
            return String.valueOf(node.asBoolean());
        }
        // 对于复杂类型，返回JSON字符串
        return node.toString();
    }
}
