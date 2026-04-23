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

package com.ragent.ai.ragent.rag.controller;

import com.ragent.ai.ragent.framework.convention.Result;
import com.ragent.ai.ragent.framework.web.Results;
import com.ragent.ai.ragent.infra.config.AIModelProperties;
import com.ragent.ai.ragent.rag.config.LinkProperties;
import com.ragent.ai.ragent.rag.config.MemoryProperties;
import com.ragent.ai.ragent.rag.config.RAGConfigProperties;
import com.ragent.ai.ragent.rag.config.RAGDefaultProperties;
import com.ragent.ai.ragent.rag.config.RAGRateLimitProperties;
import com.ragent.ai.ragent.rag.controller.vo.SystemSettingsVO;
import com.ragent.ai.ragent.rag.controller.vo.SystemSettingsVO.AISettings;
import com.ragent.ai.ragent.rag.controller.vo.SystemSettingsVO.DefaultSettings;
import com.ragent.ai.ragent.rag.controller.vo.SystemSettingsVO.MemorySettings;
import com.ragent.ai.ragent.rag.controller.vo.UpdateSettingsRequest;
import com.ragent.ai.ragent.rag.service.SystemConfigPersistenceService;
import lombok.RequiredArgsConstructor;
import lombok.extern.slf4j.Slf4j;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.util.unit.DataSize;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.PutMapping;
import org.springframework.web.bind.annotation.RequestBody;
import org.springframework.web.bind.annotation.RestController;

import java.util.HashMap;
import java.util.Map;
import java.util.stream.Collectors;

/**
 * RAG 设置控制器，负责系统 RAG、AI 模型等配置信息的查询与修改
 */
@Slf4j
@RestController
@RequiredArgsConstructor
public class RAGSettingsController {

    private final RAGDefaultProperties ragDefaultProperties;
    private final RAGConfigProperties ragConfigProperties;
    private final RAGRateLimitProperties ragRateLimitProperties;
    private final MemoryProperties memoryProperties;
    private final LinkProperties linkProperties;
    private final AIModelProperties aiModelProperties;
    private final SystemConfigPersistenceService configPersistenceService;

    @Value("${spring.servlet.multipart.max-file-size:50MB}")
    private DataSize maxFileSize;

    @Value("${spring.servlet.multipart.max-request-size:100MB}")
    private DataSize maxRequestSize;

    /**
     * 获取系统 RAG、AI 模型等配置信息
     */
    @GetMapping("/rag/settings")
    public Result<SystemSettingsVO> settings() {
        SystemSettingsVO response = SystemSettingsVO.builder()
                .upload(SystemSettingsVO.UploadSettings.builder()
                        .maxFileSize(maxFileSize.toBytes())
                        .maxRequestSize(maxRequestSize.toBytes())
                        .build())
                .links(SystemSettingsVO.LinkSettings.builder()
                        .github(linkProperties.getGithub())
                        .docs(linkProperties.getDocs())
                        .bilibili(linkProperties.getBilibili())
                        .build())
                .rag(SystemSettingsVO.RagSettings.builder()
                        .defaultConfig(toDefaultSettings(ragDefaultProperties))
                        .queryRewrite(SystemSettingsVO.QueryRewriteSettings.builder()
                                .enabled(ragConfigProperties.getQueryRewriteEnabled())
                                .maxHistoryMessages(ragConfigProperties.getQueryRewriteMaxHistoryMessages())
                                .maxHistoryChars(ragConfigProperties.getQueryRewriteMaxHistoryChars())
                                .build())
                        .rateLimit(SystemSettingsVO.RateLimitSettings.builder()
                                .global(SystemSettingsVO.GlobalRateLimit.builder()
                                        .enabled(ragRateLimitProperties.getGlobalEnabled())
                                        .maxConcurrent(ragRateLimitProperties.getGlobalMaxConcurrent())
                                        .maxWaitSeconds(ragRateLimitProperties.getGlobalMaxWaitSeconds())
                                        .leaseSeconds(ragRateLimitProperties.getGlobalLeaseSeconds())
                                        .pollIntervalMs(ragRateLimitProperties.getGlobalPollIntervalMs())
                                        .build())
                                .build())
                        .memory(toMemorySettings(memoryProperties))
                        .build())
                .ai(toAISettings(aiModelProperties))
                .build();
        return Results.success(response);
    }

    private DefaultSettings toDefaultSettings(RAGDefaultProperties props) {
        return DefaultSettings.builder()
                .collectionName(props.getCollectionName())
                .dimension(props.getDimension())
                .metricType(props.getMetricType())
                .build();
    }

    private MemorySettings toMemorySettings(MemoryProperties props) {
        return MemorySettings.builder()
                .historyKeepTurns(props.getHistoryKeepTurns())
                .ttlMinutes(props.getTtlMinutes())
                .summaryEnabled(props.getSummaryEnabled())
                .summaryStartTurns(props.getSummaryStartTurns())
                .summaryMaxChars(props.getSummaryMaxChars())
                .titleMaxLength(props.getTitleMaxLength())
                .build();
    }

    private AISettings toAISettings(AIModelProperties props) {
        Map<String, AISettings.ProviderConfig> providers = new HashMap<>();
        if (props.getProviders() != null) {
            props.getProviders().forEach((k, v) -> providers.put(k, AISettings.ProviderConfig.builder()
                    .url(v.getUrl())
                    .apiKey(v.getApiKey())
                    .endpoints(v.getEndpoints())
                    .build()));
        }

        return AISettings.builder()
                .providers(providers)
                .chat(toModelGroup(props.getChat()))
                .embedding(toModelGroup(props.getEmbedding()))
                .rerank(toModelGroup(props.getRerank()))
                .selection(props.getSelection() == null ? null : AISettings.Selection.builder()
                        .failureThreshold(props.getSelection().getFailureThreshold())
                        .openDurationMs(props.getSelection().getOpenDurationMs())
                        .build())
                .stream(props.getStream() == null ? null : AISettings.Stream.builder()
                        .messageChunkSize(props.getStream().getMessageChunkSize())
                        .build())
                .build();
    }

    private AISettings.ModelGroup toModelGroup(AIModelProperties.ModelGroup group) {
        if (group == null) {
            return null;
        }
        return AISettings.ModelGroup.builder()
                .defaultModel(group.getDefaultModel())
                .deepThinkingModel(group.getDeepThinkingModel())
                .candidates(group.getCandidates() == null ? null : group.getCandidates().stream()
                        .map(c -> AISettings.ModelCandidate.builder()
                                .id(c.getId())
                                .provider(c.getProvider())
                                .model(c.getModel())
                                .url(c.getUrl())
                                .dimension(c.getDimension())
                                .priority(c.getPriority())
                                .enabled(c.getEnabled())
                                .supportsThinking(c.getSupportsThinking())
                                .build())
                        .collect(Collectors.toList()))
                .build();
    }

    /**
     * 运行时修改系统配置（AI 模型配置、查询改写开关等）
     * 修改后立即生效，无需重启服务
     */
    @PutMapping("/rag/settings")
    public Result<SystemSettingsVO> updateSettings(@RequestBody UpdateSettingsRequest request) {
        // 1. 更新查询改写配置
        if (request.getQueryRewrite() != null) {
            UpdateSettingsRequest.QueryRewriteUpdate qr = request.getQueryRewrite();
            if (qr.getEnabled() != null) {
                ragConfigProperties.setQueryRewriteEnabled(qr.getEnabled());
                log.info("运行时更新: 查询改写 enabled = {}", qr.getEnabled());
            }
            if (qr.getMaxHistoryMessages() != null) {
                ragConfigProperties.setQueryRewriteMaxHistoryMessages(qr.getMaxHistoryMessages());
            }
            if (qr.getMaxHistoryChars() != null) {
                ragConfigProperties.setQueryRewriteMaxHistoryChars(qr.getMaxHistoryChars());
            }
        }

        // 2. 更新 AI 模型配置
        if (request.getAi() != null) {
            UpdateSettingsRequest.AIUpdate aiUpdate = request.getAi();

            // 更新 provider 配置
            if (aiUpdate.getProviders() != null) {
                aiUpdate.getProviders().forEach((name, providerUpdate) -> {
                    AIModelProperties.ProviderConfig config = aiModelProperties.getProviders()
                            .computeIfAbsent(name, k -> new AIModelProperties.ProviderConfig());
                    if (providerUpdate.getUrl() != null) {
                        config.setUrl(providerUpdate.getUrl());
                    }
                    if (providerUpdate.getApiKey() != null) {
                        config.setApiKey(providerUpdate.getApiKey());
                    }
                    if (providerUpdate.getEndpoints() != null) {
                        config.setEndpoints(providerUpdate.getEndpoints());
                    }
                });
                log.info("运行时更新: providers 配置已更新");
            }

            // 更新 Chat 模型组
            if (aiUpdate.getChat() != null) {
                UpdateSettingsRequest.ModelGroupUpdate chatUpdate = aiUpdate.getChat();
                AIModelProperties.ModelGroup chatGroup = aiModelProperties.getChat();
                if (chatGroup == null) {
                    chatGroup = new AIModelProperties.ModelGroup();
                    aiModelProperties.setChat(chatGroup);
                }
                if (chatUpdate.getDefaultModel() != null) {
                    chatGroup.setDefaultModel(chatUpdate.getDefaultModel());
                }
                if (chatUpdate.getDeepThinkingModel() != null) {
                    chatGroup.setDeepThinkingModel(chatUpdate.getDeepThinkingModel());
                }
                if (chatUpdate.getCandidates() != null) {
                    chatGroup.setCandidates(chatUpdate.getCandidates().stream()
                            .map(c -> {
                                AIModelProperties.ModelCandidate candidate = new AIModelProperties.ModelCandidate();
                                candidate.setId(c.getId());
                                candidate.setProvider(c.getProvider());
                                candidate.setModel(c.getModel());
                                candidate.setUrl(c.getUrl());
                                candidate.setDimension(c.getDimension());
                                candidate.setPriority(c.getPriority() != null ? c.getPriority() : 100);
                                candidate.setEnabled(c.getEnabled() != null ? c.getEnabled() : true);
                                candidate.setSupportsThinking(c.getSupportsThinking() != null ? c.getSupportsThinking() : false);
                                return candidate;
                            })
                            .collect(Collectors.toList()));
                }
                log.info("运行时更新: Chat 模型配置已更新, candidates={}", chatGroup.getCandidates().size());
            }
        }

        // 3. 更新链接配置
        if (request.getLinks() != null) {
            if (request.getLinks().getGithub() != null) {
                linkProperties.setGithub(request.getLinks().getGithub());
            }
            if (request.getLinks().getDocs() != null) {
                linkProperties.setDocs(request.getLinks().getDocs());
            }
            if (request.getLinks().getBilibili() != null) {
                linkProperties.setBilibili(request.getLinks().getBilibili());
            }
            log.info("运行时更新: 链接配置已更新");
        }

        // 4. 持久化配置到数据库（重启不丢失）
        configPersistenceService.saveAllConfig();

        // 返回更新后的完整配置
        return settings();
    }
}
