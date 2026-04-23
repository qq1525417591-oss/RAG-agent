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

package com.ragent.ai.ragent.rag.service;

import cn.hutool.core.util.IdUtil;
import cn.hutool.core.util.StrUtil;
import com.baomidou.mybatisplus.core.conditions.query.LambdaQueryWrapper;
import com.google.gson.Gson;
import com.google.gson.reflect.TypeToken;
import com.ragent.ai.ragent.infra.config.AIModelProperties;
import com.ragent.ai.ragent.rag.config.LinkProperties;
import com.ragent.ai.ragent.rag.config.RAGConfigProperties;
import com.ragent.ai.ragent.rag.dao.entity.SystemConfigDO;
import com.ragent.ai.ragent.rag.dao.mapper.SystemConfigMapper;
import lombok.RequiredArgsConstructor;
import lombok.extern.slf4j.Slf4j;
import org.springframework.stereotype.Service;

import jakarta.annotation.PostConstruct;
import org.springframework.transaction.annotation.Transactional;
import java.lang.reflect.Type;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

/**
 * 系统配置持久化服务
 * 负责将管理后台的配置保存到数据库，并在启动时从数据库加载
 */
@Slf4j
@Service
@RequiredArgsConstructor
public class SystemConfigPersistenceService {

    private final SystemConfigMapper systemConfigMapper;
    private final AIModelProperties aiModelProperties;
    private final RAGConfigProperties ragConfigProperties;
    private final LinkProperties linkProperties;
    private final Gson gson = new Gson();

    /**
     * 配置键常量
     */
    private static final String CONFIG_KEY_AI = "ai_config";
    private static final String CONFIG_KEY_QUERY_REWRITE = "query_rewrite_config";
    private static final String CONFIG_KEY_LINK = "link_config";

    /**
     * 启动时从数据库加载配置
     */
    @PostConstruct
    public void loadConfigFromDatabase() {
        log.info("开始从数据库加载系统配置...");
        
        // 加载 AI 配置
        loadAiConfig();
        
        // 加载查询改写配置
        loadQueryRewriteConfig();
        
        // 加载链接配置
        loadLinkConfig();
        
        log.info("系统配置加载完成");
    }

    /**
     * 保存所有配置到数据库
     */
    @Transactional(rollbackFor = Exception.class)
    public void saveAllConfig() {
        try {
            log.info("开始保存配置到数据库...");
            int chatCandidates = (aiModelProperties.getChat() != null && aiModelProperties.getChat().getCandidates() != null)
                    ? aiModelProperties.getChat().getCandidates().size() : 0;
            log.info("当前 Chat 候选模型数量: {}", chatCandidates);
            saveAiConfig();
            saveQueryRewriteConfig();
            saveLinkConfig();
            log.info("所有配置已成功保存到数据库");
        } catch (Exception e) {
            log.error("保存配置到数据库失败！", e);
            throw e;
        }
    }

    // ==================== AI 配置 ====================

    private void loadAiConfig() {
        SystemConfigDO config = getConfigByKey(CONFIG_KEY_AI);
        if (config == null || StrUtil.isBlank(config.getConfigValue())) {
            log.info("数据库无 AI 配置，使用 application.yaml 默认配置");
            return;
        }

        try {
            Type type = new TypeToken<Map<String, Object>>(){}.getType();
            Map<String, Object> configMap = gson.fromJson(config.getConfigValue(), type);
            
            // 更新 providers
            if (configMap.containsKey("providers")) {
                Map<String, Object> providers = (Map<String, Object>) configMap.get("providers");
                providers.forEach((name, providerData) -> {
                    Map<String, Object> providerMap = (Map<String, Object>) providerData;
                    AIModelProperties.ProviderConfig providerConfig = aiModelProperties.getProviders()
                            .computeIfAbsent(name, k -> new AIModelProperties.ProviderConfig());
                    if (providerMap.containsKey("url")) {
                        providerConfig.setUrl((String) providerMap.get("url"));
                    }
                    if (providerMap.containsKey("apiKey")) {
                        providerConfig.setApiKey((String) providerMap.get("apiKey"));
                    }
                    if (providerMap.containsKey("endpoints")) {
                        providerConfig.setEndpoints((Map<String, String>) providerMap.get("endpoints"));
                    }
                });
            }

            // 更新 chat 配置
            if (configMap.containsKey("chat")) {
                Map<String, Object> chatMap = (Map<String, Object>) configMap.get("chat");
                AIModelProperties.ModelGroup chatGroup = aiModelProperties.getChat();
                if (chatGroup == null) {
                    chatGroup = new AIModelProperties.ModelGroup();
                    aiModelProperties.setChat(chatGroup);
                }
                if (chatMap.containsKey("defaultModel")) {
                    chatGroup.setDefaultModel((String) chatMap.get("defaultModel"));
                }
                if (chatMap.containsKey("deepThinkingModel")) {
                    chatGroup.setDeepThinkingModel((String) chatMap.get("deepThinkingModel"));
                }
                if (chatMap.containsKey("candidates")) {
                    List<Map<String, Object>> candidatesList = (List<Map<String, Object>>) chatMap.get("candidates");
                    chatGroup.setCandidates(candidatesList.stream()
                            .map(c -> {
                                AIModelProperties.ModelCandidate candidate = new AIModelProperties.ModelCandidate();
                                candidate.setId((String) c.get("id"));
                                candidate.setProvider((String) c.get("provider"));
                                candidate.setModel((String) c.get("model"));
                                candidate.setUrl((String) c.get("url"));
                                if (c.get("dimension") != null) {
                                    candidate.setDimension(((Number) c.get("dimension")).intValue());
                                }
                                candidate.setPriority(c.get("priority") != null ? ((Number) c.get("priority")).intValue() : 100);
                                candidate.setEnabled(c.get("enabled") != null ? (Boolean) c.get("enabled") : true);
                                candidate.setSupportsThinking(c.get("supportsThinking") != null ? (Boolean) c.get("supportsThinking") : false);
                                return candidate;
                            })
                            .toList());
                }
            }

            log.info("从数据库加载 AI 配置成功");
        } catch (Exception e) {
            log.error("加载 AI 配置失败，使用默认配置", e);
        }
    }

    private void saveAiConfig() {
        Map<String, Object> configMap = new HashMap<>();
        
        // providers
        Map<String, Object> providers = new HashMap<>();
        aiModelProperties.getProviders().forEach((name, provider) -> {
            Map<String, Object> providerMap = new HashMap<>();
            providerMap.put("url", provider.getUrl());
            providerMap.put("apiKey", provider.getApiKey());
            providerMap.put("endpoints", provider.getEndpoints());
            providers.put(name, providerMap);
        });
        configMap.put("providers", providers);

        // chat
        if (aiModelProperties.getChat() != null) {
            Map<String, Object> chatMap = new HashMap<>();
            AIModelProperties.ModelGroup chat = aiModelProperties.getChat();
            chatMap.put("defaultModel", chat.getDefaultModel());
            chatMap.put("deepThinkingModel", chat.getDeepThinkingModel());
            if (chat.getCandidates() != null) {
                chatMap.put("candidates", chat.getCandidates());
            }
            configMap.put("chat", chatMap);
        }

        saveConfig(CONFIG_KEY_AI, gson.toJson(configMap), "AI 模型配置");
    }

    // ==================== 查询改写配置 ====================

    private void loadQueryRewriteConfig() {
        SystemConfigDO config = getConfigByKey(CONFIG_KEY_QUERY_REWRITE);
        if (config == null || StrUtil.isBlank(config.getConfigValue())) {
            log.info("数据库无查询改写配置，使用 application.yaml 默认配置");
            return;
        }

        try {
            Type type = new TypeToken<Map<String, Object>>(){}.getType();
            Map<String, Object> configMap = gson.fromJson(config.getConfigValue(), type);
            
            if (configMap.containsKey("enabled")) {
                ragConfigProperties.setQueryRewriteEnabled((Boolean) configMap.get("enabled"));
            }
            if (configMap.containsKey("maxHistoryMessages")) {
                ragConfigProperties.setQueryRewriteMaxHistoryMessages(((Number) configMap.get("maxHistoryMessages")).intValue());
            }
            if (configMap.containsKey("maxHistoryChars")) {
                ragConfigProperties.setQueryRewriteMaxHistoryChars(((Number) configMap.get("maxHistoryChars")).intValue());
            }

            log.info("从数据库加载查询改写配置成功");
        } catch (Exception e) {
            log.error("加载查询改写配置失败，使用默认配置", e);
        }
    }

    private void saveQueryRewriteConfig() {
        Map<String, Object> configMap = new HashMap<>();
        configMap.put("enabled", ragConfigProperties.getQueryRewriteEnabled());
        configMap.put("maxHistoryMessages", ragConfigProperties.getQueryRewriteMaxHistoryMessages());
        configMap.put("maxHistoryChars", ragConfigProperties.getQueryRewriteMaxHistoryChars());

        saveConfig(CONFIG_KEY_QUERY_REWRITE, gson.toJson(configMap), "查询改写配置");
    }

    // ==================== 链接配置 ====================

    private void loadLinkConfig() {
        SystemConfigDO config = getConfigByKey(CONFIG_KEY_LINK);
        if (config == null || StrUtil.isBlank(config.getConfigValue())) {
            log.info("数据库无链接配置，使用 application.yaml 默认配置");
            return;
        }

        try {
            Type type = new TypeToken<Map<String, String>>(){}.getType();
            Map<String, String> configMap = gson.fromJson(config.getConfigValue(), type);
            
            if (configMap.containsKey("github")) {
                linkProperties.setGithub(configMap.get("github"));
            }
            if (configMap.containsKey("docs")) {
                linkProperties.setDocs(configMap.get("docs"));
            }
            if (configMap.containsKey("bilibili")) {
                linkProperties.setBilibili(configMap.get("bilibili"));
            }

            log.info("从数据库加载链接配置成功");
        } catch (Exception e) {
            log.error("加载链接配置失败，使用默认配置", e);
        }
    }

    private void saveLinkConfig() {
        Map<String, String> configMap = new HashMap<>();
        configMap.put("github", linkProperties.getGithub());
        configMap.put("docs", linkProperties.getDocs());
        configMap.put("bilibili", linkProperties.getBilibili());

        saveConfig(CONFIG_KEY_LINK, gson.toJson(configMap), "链接配置");
    }

    // ==================== 通用方法 ====================

    private SystemConfigDO getConfigByKey(String configKey) {
        LambdaQueryWrapper<SystemConfigDO> wrapper = new LambdaQueryWrapper<>();
        wrapper.eq(SystemConfigDO::getConfigKey, configKey);
        return systemConfigMapper.selectOne(wrapper);
    }

    private void saveConfig(String configKey, String configValue, String description) {
        SystemConfigDO existing = getConfigByKey(configKey);
        
        if (existing != null) {
            existing.setConfigValue(configValue);
            systemConfigMapper.updateById(existing);
            log.info("更新配置到数据库: {}", configKey);
        } else {
            SystemConfigDO config = SystemConfigDO.builder()
                    .id(IdUtil.getSnowflakeNextIdStr())
                    .configKey(configKey)
                    .configValue(configValue)
                    .description(description)
                    .build();
            systemConfigMapper.insert(config);
            log.info("新增配置到数据库: {}", configKey);
        }
    }
}
