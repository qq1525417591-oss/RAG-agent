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

package com.ragent.ai.ragent.rag.controller.vo;

import lombok.Data;

import java.util.List;
import java.util.Map;

/**
 * 系统配置更新请求体
 * 支持运行时修改 AI 模型配置和 RAG 功能开关
 */
@Data
public class UpdateSettingsRequest {

    private QueryRewriteUpdate queryRewrite;
    private AIUpdate ai;
    private LinkUpdate links;

    @Data
    public static class QueryRewriteUpdate {
        private Boolean enabled;
        private Integer maxHistoryMessages;
        private Integer maxHistoryChars;
    }

    @Data
    public static class AIUpdate {
        private Map<String, ProviderUpdate> providers;
        private ModelGroupUpdate chat;
    }

    @Data
    public static class ProviderUpdate {
        private String url;
        private String apiKey;
        private Map<String, String> endpoints;
    }

    @Data
    public static class ModelGroupUpdate {
        private String defaultModel;
        private String deepThinkingModel;
        private List<CandidateUpdate> candidates;
    }

    @Data
    public static class CandidateUpdate {
        private String id;
        private String provider;
        private String model;
        private String url;
        private Integer dimension;
        private Integer priority;
        private Boolean enabled;
        private Boolean supportsThinking;
    }

    @Data
    public static class LinkUpdate {
        private String github;
        private String docs;
        private String bilibili;
    }
}
