import { useEffect, useState } from "react";
import { toast } from "sonner";
import { Edit3, Eye, EyeOff, Plus, Save, Trash2 } from "lucide-react";

import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card";
import { Input } from "@/components/ui/input";
import { Table, TableBody, TableCell, TableHead, TableHeader, TableRow } from "@/components/ui/table";
import { cn } from "@/lib/utils";
import type { SystemSettings, ModelCandidate } from "@/services/settingsService";
import {
  getSystemSettings,
  updateSystemSettings,
  type UpdateSettingsRequest
} from "@/services/settingsService";
import { getErrorMessage } from "@/utils/error";

type EditableCandidate = ModelCandidate & { _isNew?: boolean };
type EditableProvider = {
  name: string;
  url: string;
  apiKey: string;
  endpoints: Record<string, string>;
  _isNew?: boolean;
  _showKey?: boolean;
};

const emptyCandidate = (): EditableCandidate => ({
  id: "",
  provider: "deepseek",
  model: "",
  url: null,
  dimension: null,
  priority: 100,
  enabled: true,
  supportsThinking: false,
  _isNew: true
});

const emptyProvider = (): EditableProvider => ({
  name: "",
  url: "",
  apiKey: "",
  endpoints: {},
  _isNew: true,
  _showKey: false
});

export function SystemSettingsPage() {
  const [settings, setSettings] = useState<SystemSettings | null>(null);
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);

  // 可编辑状态
  const [queryRewriteEnabled, setQueryRewriteEnabled] = useState(false);
  const [queryRewriteMaxHistoryMessages, setQueryRewriteMaxHistoryMessages] = useState(4);
  const [queryRewriteMaxHistoryChars, setQueryRewriteMaxHistoryChars] = useState(500);
  const [chatCandidates, setChatCandidates] = useState<EditableCandidate[]>([]);
  const [chatDefaultModel, setChatDefaultModel] = useState<string | null>(null);
  const [chatDeepThinkingModel, setChatDeepThinkingModel] = useState<string | null>(null);
  const [providers, setProviders] = useState<EditableProvider[]>([]);
  const [linkGithub, setLinkGithub] = useState("");
  const [linkDocs, setLinkDocs] = useState("");
  const [linkBilibili, setLinkBilibili] = useState("");

  const loadSettings = async () => {
    try {
      setLoading(true);
      const data = await getSystemSettings();
      setSettings(data);
      setQueryRewriteEnabled(data.rag.queryRewrite.enabled);
      setQueryRewriteMaxHistoryMessages(data.rag.queryRewrite.maxHistoryMessages);
      setQueryRewriteMaxHistoryChars(data.rag.queryRewrite.maxHistoryChars);
      setChatCandidates((data.ai?.chat?.candidates || []).map(c => ({ ...c })) as EditableCandidate[]);
      setChatDefaultModel(data.ai?.chat?.defaultModel || null);
      setChatDeepThinkingModel(data.ai?.chat?.deepThinkingModel || null);
      setProviders(
        Object.entries(data.ai?.providers || {}).map(([name, p]) => ({
          name,
          url: p.url || "",
          apiKey: p.apiKey || "",
          endpoints: p.endpoints || {},
          _showKey: false
        }))
      );
      setLinkGithub(data.links?.github || "");
      setLinkDocs(data.links?.docs || "");
      setLinkBilibili(data.links?.bilibili || "");
    } catch (error) {
      toast.error(getErrorMessage(error, "加载系统配置失败"));
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    loadSettings();
  }, []);

  const handleSave = async () => {
    try {
      setSaving(true);

      // 过滤掉未完成的 candidate
      const validCandidates = chatCandidates.filter(c => c.id && c.model && c.provider);
      // 构造 providers map
      const providersMap: Record<string, { url?: string | null; apiKey?: string | null; endpoints?: Record<string, string> | null }> = {};
      providers.forEach(p => {
        if (p.name) {
          providersMap[p.name] = {
            url: p.url || undefined,
            apiKey: p.apiKey || undefined,
            endpoints: Object.keys(p.endpoints).length > 0 ? p.endpoints : undefined
          };
        }
      });

      const request: UpdateSettingsRequest = {
        queryRewrite: {
          enabled: queryRewriteEnabled,
          maxHistoryMessages: queryRewriteMaxHistoryMessages,
          maxHistoryChars: queryRewriteMaxHistoryChars
        },
        ai: {
          providers: providersMap,
          chat: {
            defaultModel: chatDefaultModel || undefined,
            deepThinkingModel: chatDeepThinkingModel || undefined,
            candidates: validCandidates.map(c => ({
              id: c.id,
              provider: c.provider,
              model: c.model,
              url: c.url,
              dimension: c.dimension,
              priority: c.priority,
              enabled: c.enabled,
              supportsThinking: c.supportsThinking
            }))
          }
        },
        links: {
          github: linkGithub || undefined,
          docs: linkDocs || undefined,
          bilibili: linkBilibili || undefined
        }
      };

      const updated = await updateSystemSettings(request);
      setSettings(updated);
      setChatCandidates((updated.ai?.chat?.candidates || []).map(c => ({ ...c })) as EditableCandidate[]);
      setChatDefaultModel(updated.ai?.chat?.defaultModel || null);
      setChatDeepThinkingModel(updated.ai?.chat?.deepThinkingModel || null);
      // 刷新 providers（后端可能新增了）
      setProviders(
        Object.entries(updated.ai?.providers || {}).map(([name, p]) => ({
          name,
          url: p.url || "",
          apiKey: p.apiKey || "",
          endpoints: p.endpoints || {},
          _showKey: false
        }))
      );
      setLinkGithub(updated.links?.github || "");
      setLinkDocs(updated.links?.docs || "");
      setLinkBilibili(updated.links?.bilibili || "");
      toast.success("配置已保存并立即生效");
    } catch (error) {
      toast.error(getErrorMessage(error, "保存配置失败"));
    } finally {
      setSaving(false);
    }
  };

  // --- Candidate CRUD ---
  const updateCandidate = (index: number, field: keyof EditableCandidate, value: string | number | boolean | null) => {
    setChatCandidates(prev => prev.map((c, i) => i === index ? { ...c, [field]: value } : c));
  };
  const removeCandidate = (index: number) => {
    setChatCandidates(prev => prev.filter((_, i) => i !== index));
  };
  const addCandidate = () => {
    setChatCandidates(prev => [...prev, emptyCandidate()]);
  };

  // --- Provider CRUD ---
  const updateProvider = (index: number, field: keyof EditableProvider, value: string) => {
    setProviders(prev => prev.map((p, i) => i === index ? { ...p, [field]: value } : p));
  };
  const updateProviderEndpoint = (index: number, key: string, value: string) => {
    setProviders(prev => prev.map((p, i) => {
      if (i !== index) return p;
      const newEndpoints = { ...p.endpoints };
      if (value) {
        newEndpoints[key] = value;
      } else {
        delete newEndpoints[key];
      }
      return { ...p, endpoints: newEndpoints };
    }));
  };
  const addProviderEndpoint = (index: number) => {
    setProviders(prev => prev.map((p, i) => {
      if (i !== index) return p;
      // 添加一个空行，用临时 key 避免冲突
      const newKey = `new-${Date.now()}`;
      return { ...p, endpoints: { ...p.endpoints, [newKey]: "" } };
    }));
  };
  const removeProviderEndpoint = (providerIndex: number, key: string) => {
    setProviders(prev => prev.map((p, i) => {
      if (i !== providerIndex) return p;
      const newEndpoints = { ...p.endpoints };
      delete newEndpoints[key];
      return { ...p, endpoints: newEndpoints };
    }));
  };
  const renameProviderEndpointKey = (providerIndex: number, oldKey: string, newKey: string) => {
    if (newKey === oldKey) return;
    setProviders(prev => prev.map((p, i) => {
      if (i !== providerIndex) return p;
      const newEndpoints = { ...p.endpoints };
      const value = newEndpoints[oldKey];
      delete newEndpoints[oldKey];
      newEndpoints[newKey] = value || "";
      return { ...p, endpoints: newEndpoints };
    }));
  };
  const removeProvider = (index: number) => {
    setProviders(prev => prev.filter((_, i) => i !== index));
  };
  const addProvider = () => {
    setProviders(prev => [...prev, emptyProvider()]);
  };
  const toggleShowKey = (index: number) => {
    setProviders(prev => prev.map((p, i) => i === index ? { ...p, _showKey: !p._showKey } : p));
  };

  if (loading) {
    return (
      <div className="admin-page">
        <div className="text-sm text-muted-foreground">加载中...</div>
      </div>
    );
  }

  if (!settings) {
    return (
      <div className="admin-page">
        <div className="text-sm text-muted-foreground">暂无可展示的配置</div>
      </div>
    );
  }

  const { rag, ai, upload } = settings;

  return (
    <div className="admin-page">
      <div className="admin-page-header">
        <div>
          <h1 className="admin-page-title">系统配置</h1>
          <p className="admin-page-subtitle">运行时修改配置，保存后立即生效</p>
        </div>
        <Button onClick={handleSave} disabled={saving}>
          <Save className="mr-2 h-4 w-4" />
          {saving ? "保存中..." : "保存配置"}
        </Button>
      </div>

      {/* ===== 查询改写 ===== */}
      <Card>
        <CardHeader>
          <CardTitle>查询改写</CardTitle>
          <CardDescription>历史上下文压缩与改写策略</CardDescription>
        </CardHeader>
        <CardContent className="space-y-4">
          <div className="flex items-center gap-4">
            <span className="text-sm font-medium text-slate-700">启用查询改写</span>
            <button
              type="button"
              onClick={() => setQueryRewriteEnabled(!queryRewriteEnabled)}
              className={cn(
                "relative inline-flex h-6 w-11 items-center rounded-full transition-colors",
                queryRewriteEnabled ? "bg-[#3B82F6]" : "bg-slate-200"
              )}
            >
              <span
                className={cn(
                  "inline-block h-4 w-4 transform rounded-full bg-white transition-transform shadow-sm",
                  queryRewriteEnabled ? "translate-x-6" : "translate-x-1"
                )}
              />
            </button>
            <Badge variant={queryRewriteEnabled ? "default" : "outline"}>
              {queryRewriteEnabled ? "已启用" : "已禁用"}
            </Badge>
          </div>
          <div className="grid gap-4 md:grid-cols-2">
            <div className="rounded-lg border border-slate-200/70 bg-white px-4 py-3">
              <span className="text-xs text-slate-500">Max History Messages</span>
              <Input
                className="mt-1 h-8 text-sm"
                type="number"
                value={queryRewriteMaxHistoryMessages}
                onChange={(e) => setQueryRewriteMaxHistoryMessages(parseInt(e.target.value) || 4)}
                min={0}
                max={20}
              />
            </div>
            <div className="rounded-lg border border-slate-200/70 bg-white px-4 py-3">
              <span className="text-xs text-slate-500">Max History Chars</span>
              <Input
                className="mt-1 h-8 text-sm"
                type="number"
                value={queryRewriteMaxHistoryChars}
                onChange={(e) => setQueryRewriteMaxHistoryChars(parseInt(e.target.value) || 500)}
                min={0}
                max={2000}
              />
            </div>
          </div>
        </CardContent>
      </Card>

      {/* ===== 模型服务提供方 (可编辑) ===== */}
      <Card>
        <CardHeader>
          <div className="flex items-center justify-between">
            <div>
              <CardTitle>模型服务提供方</CardTitle>
              <CardDescription>接入地址、API Key 与端点配置</CardDescription>
            </div>
            <Button variant="outline" size="sm" onClick={addProvider}>
              <Plus className="mr-1 h-4 w-4" />
              添加 Provider
            </Button>
          </div>
        </CardHeader>
        <CardContent>
          <div className="space-y-4">
            {providers.map((provider, index) => (
              <div key={provider.name || `new-${index}`} className="rounded-lg border border-slate-200/70 bg-white p-4 space-y-3">
                <div className="flex items-center gap-3">
                  <Input
                    className="h-8 text-sm font-medium w-[160px]"
                    value={provider.name}
                    onChange={(e) => updateProvider(index, "name", e.target.value)}
                    placeholder="provider 名称"
                  />
                  <Input
                    className="h-8 text-sm flex-1"
                    value={provider.url}
                    onChange={(e) => updateProvider(index, "url", e.target.value)}
                    placeholder="API Base URL"
                  />
                  <div className="relative flex-1">
                    <Input
                      className="h-8 text-sm pr-8"
                      type={provider._showKey ? "text" : "password"}
                      value={provider.apiKey}
                      onChange={(e) => updateProvider(index, "apiKey", e.target.value)}
                      placeholder="API Key"
                    />
                    <button
                      type="button"
                      onClick={() => toggleShowKey(index)}
                      className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                    >
                      {provider._showKey ? <EyeOff className="h-3.5 w-3.5" /> : <Eye className="h-3.5 w-3.5" />}
                    </button>
                  </div>
                  <Button
                    variant="ghost"
                    size="icon"
                    className="h-8 w-8 text-slate-400 hover:text-red-500 shrink-0"
                    onClick={() => removeProvider(index)}
                  >
                    <Trash2 className="h-4 w-4" />
                  </Button>
                </div>
                {/* Endpoints 配置 */}
                <div className="pl-2 space-y-1">
                  {Object.entries(provider.endpoints).map(([key, value]) => (
                    <div key={key} className="flex items-center gap-2">
                      <Input
                        className="h-7 text-xs w-[100px] shrink-0 font-medium text-slate-600"
                        value={key}
                        onChange={(e) => renameProviderEndpointKey(index, key, e.target.value)}
                        placeholder="类型名"
                      />
                      <span className="text-xs text-slate-400">:</span>
                      <Input
                        className="h-7 text-xs flex-1"
                        value={value}
                        onChange={(e) => updateProviderEndpoint(index, key, e.target.value)}
                        placeholder="/api/path"
                      />
                      <Button
                        variant="ghost"
                        size="icon"
                        className="h-6 w-6 text-slate-400 hover:text-red-500 shrink-0"
                        onClick={() => removeProviderEndpoint(index, key)}
                      >
                        <Trash2 className="h-3 w-3" />
                      </Button>
                    </div>
                  ))}
                  <button
                    type="button"
                    onClick={() => addProviderEndpoint(index)}
                    className="flex items-center gap-1 text-xs text-blue-500 hover:text-blue-600 mt-1"
                  >
                    <Plus className="h-3 w-3" />
                    添加端点
                  </button>
                </div>
              </div>
            ))}
            {providers.length === 0 && (
              <div className="text-center text-sm text-muted-foreground py-6">
                暂无 Provider 配置，点击上方"添加 Provider"按钮新增
              </div>
            )}
          </div>
        </CardContent>
      </Card>

      {/* ===== Chat 模型配置 (可编辑) ===== */}
      <Card>
        <CardHeader>
          <div className="flex items-center justify-between">
            <div>
              <CardTitle>Chat 模型配置</CardTitle>
              <CardDescription>默认模型与候选列表，支持新增/删除/修改</CardDescription>
            </div>
            <Button variant="outline" size="sm" onClick={addCandidate}>
              <Plus className="mr-1 h-4 w-4" />
              添加模型
            </Button>
          </div>
        </CardHeader>
        <CardContent className="space-y-4">
          <div className="grid gap-4 md:grid-cols-2">
            <div className="rounded-lg border border-slate-200/70 bg-white px-4 py-3">
              <span className="text-xs text-slate-500">Default Model</span>
              <Input
                className="mt-1 h-8 text-sm"
                value={chatDefaultModel || ""}
                onChange={(e) => setChatDefaultModel(e.target.value || null)}
                placeholder="例如 deepseek-chat"
              />
            </div>
            <div className="rounded-lg border border-slate-200/70 bg-white px-4 py-3">
              <span className="text-xs text-slate-500">Deep Thinking Model</span>
              <Input
                className="mt-1 h-8 text-sm"
                value={chatDeepThinkingModel || ""}
                onChange={(e) => setChatDeepThinkingModel(e.target.value || null)}
                placeholder="例如 deepseek-reasoner"
              />
            </div>
          </div>
          <div className="overflow-x-auto">
            <Table className="min-w-[900px]">
              <TableHeader>
                <TableRow>
                  <TableHead className="w-[160px]">ID</TableHead>
                  <TableHead className="w-[100px]">Provider</TableHead>
                  <TableHead className="w-[160px]">Model</TableHead>
                  <TableHead className="w-[80px]">Priority</TableHead>
                  <TableHead className="w-[70px]">启用</TableHead>
                  <TableHead className="w-[90px]">Thinking</TableHead>
                  <TableHead className="w-[60px]" />
                </TableRow>
              </TableHeader>
              <TableBody>
                {chatCandidates.map((candidate, index) => (
                  <TableRow key={candidate.id || `new-${index}`}>
                    <TableCell>
                      <Input
                        className="h-8 text-xs"
                        value={candidate.id}
                        onChange={(e) => updateCandidate(index, "id", e.target.value)}
                        placeholder="模型ID"
                      />
                    </TableCell>
                    <TableCell>
                      <Input
                        className="h-8 text-xs"
                        value={candidate.provider}
                        onChange={(e) => updateCandidate(index, "provider", e.target.value)}
                        placeholder="provider"
                      />
                    </TableCell>
                    <TableCell>
                      <Input
                        className="h-8 text-xs"
                        value={candidate.model}
                        onChange={(e) => updateCandidate(index, "model", e.target.value)}
                        placeholder="模型名"
                      />
                    </TableCell>
                    <TableCell>
                      <Input
                        className="h-8 text-xs w-[70px]"
                        type="number"
                        value={candidate.priority ?? 100}
                        onChange={(e) => updateCandidate(index, "priority", parseInt(e.target.value) || 100)}
                      />
                    </TableCell>
                    <TableCell>
                      <ToggleSmall checked={!!candidate.enabled} onChange={() => updateCandidate(index, "enabled", !candidate.enabled)} color="blue" />
                    </TableCell>
                    <TableCell>
                      <ToggleSmall checked={!!candidate.supportsThinking} onChange={() => updateCandidate(index, "supportsThinking", !candidate.supportsThinking)} color="purple" />
                    </TableCell>
                    <TableCell>
                      <Button
                        variant="ghost"
                        size="icon"
                        className="h-8 w-8 text-slate-400 hover:text-red-500"
                        onClick={() => removeCandidate(index)}
                      >
                        <Trash2 className="h-4 w-4" />
                      </Button>
                    </TableCell>
                  </TableRow>
                ))}
                {chatCandidates.length === 0 && (
                  <TableRow>
                    <TableCell colSpan={7} className="text-center text-sm text-muted-foreground py-6">
                      暂无 Chat 模型配置，点击上方"添加模型"按钮新增
                    </TableCell>
                  </TableRow>
                )}
              </TableBody>
            </Table>
          </div>
        </CardContent>
      </Card>

      {/* ===== Embedding 模型 (只读) ===== */}
      {ai.embedding && (
        <Card>
          <CardHeader>
            <CardTitle>Embedding 模型</CardTitle>
            <CardDescription>向量化模型配置（只读）</CardDescription>
          </CardHeader>
          <CardContent className="space-y-4">
            <div className="grid gap-4 md:grid-cols-2">
              <InfoItem label="Default Model" value={ai.embedding.defaultModel || "-"} />
              <InfoItem label="Candidates" value={ai.embedding.candidates?.length ?? 0} />
            </div>
            {ai.embedding.candidates && ai.embedding.candidates.length > 0 && (
              <div className="overflow-x-auto">
                <Table className="min-w-[700px]">
                  <TableHeader>
                    <TableRow>
                      <TableHead>ID</TableHead>
                      <TableHead>Provider</TableHead>
                      <TableHead>Model</TableHead>
                      <TableHead>Dimension</TableHead>
                      <TableHead>Priority</TableHead>
                    </TableRow>
                  </TableHeader>
                  <TableBody>
                    {ai.embedding.candidates.map(c => (
                      <TableRow key={c.id}>
                        <TableCell className="font-medium">{c.id}</TableCell>
                        <TableCell>{c.provider}</TableCell>
                        <TableCell>{c.model}</TableCell>
                        <TableCell>{c.dimension ?? "-"}</TableCell>
                        <TableCell>{c.priority ?? "-"}</TableCell>
                      </TableRow>
                    ))}
                  </TableBody>
                </Table>
              </div>
            )}
          </CardContent>
        </Card>
      )}

      {/* ===== Rerank 模型 (只读) ===== */}
      {ai.rerank && ai.rerank.candidates && ai.rerank.candidates.length > 0 && (
        <Card>
          <CardHeader>
            <CardTitle>Rerank 模型</CardTitle>
            <CardDescription>重排序模型配置（只读）</CardDescription>
          </CardHeader>
          <CardContent>
            <div className="overflow-x-auto">
              <Table className="min-w-[700px]">
                <TableHeader>
                  <TableRow>
                    <TableHead>ID</TableHead>
                    <TableHead>Provider</TableHead>
                    <TableHead>Model</TableHead>
                    <TableHead>Priority</TableHead>
                  </TableRow>
                </TableHeader>
                <TableBody>
                  {ai.rerank.candidates.map(c => (
                    <TableRow key={c.id}>
                      <TableCell className="font-medium">{c.id}</TableCell>
                      <TableCell>{c.provider}</TableCell>
                      <TableCell>{c.model}</TableCell>
                      <TableCell>{c.priority ?? "-"}</TableCell>
                    </TableRow>
                  ))}
                </TableBody>
              </Table>
            </div>
          </CardContent>
        </Card>
      )}

      {/* ===== AI Selection / Stream (只读) ===== */}
      <Card>
        <CardHeader>
          <CardTitle>AI 运行参数</CardTitle>
          <CardDescription>模型选择与流式输出配置（只读）</CardDescription>
        </CardHeader>
        <CardContent className="grid gap-4 md:grid-cols-3">
          <InfoItem label="Failure Threshold" value={ai.selection?.failureThreshold ?? "-"} />
          <InfoItem label="Open Duration (ms)" value={ai.selection?.openDurationMs ?? "-"} />
          <InfoItem label="Message Chunk Size" value={ai.stream?.messageChunkSize ?? "-"} />
        </CardContent>
      </Card>

      {/* ===== RAG 默认配置 (只读) ===== */}
      <Card>
        <CardHeader>
          <CardTitle>RAG 默认配置</CardTitle>
          <CardDescription>向量空间与检索基础参数（只读）</CardDescription>
        </CardHeader>
        <CardContent className="grid gap-4 md:grid-cols-3">
          <InfoItem label="Collection" value={rag.default.collectionName} />
          <InfoItem label="Dimension" value={rag.default.dimension} />
          <InfoItem label="Metric Type" value={rag.default.metricType} />
        </CardContent>
      </Card>

      {/* ===== 全局限流 (只读) ===== */}
      <Card>
        <CardHeader>
          <CardTitle>全局限流</CardTitle>
          <CardDescription>并发与租约控制（只读）</CardDescription>
        </CardHeader>
        <CardContent className="grid gap-4 md:grid-cols-3">
          <InfoItem label="Enabled" value={<BoolBadge value={rag.rateLimit.global.enabled} />} />
          <InfoItem label="Max Concurrent" value={rag.rateLimit.global.maxConcurrent} />
          <InfoItem label="Max Wait Seconds" value={rag.rateLimit.global.maxWaitSeconds} />
          <InfoItem label="Lease Seconds" value={rag.rateLimit.global.leaseSeconds} />
          <InfoItem label="Poll Interval (ms)" value={rag.rateLimit.global.pollIntervalMs} />
        </CardContent>
      </Card>

      {/* ===== 记忆管理 (只读) ===== */}
      <Card>
        <CardHeader>
          <CardTitle>记忆管理</CardTitle>
          <CardDescription>摘要与上下文保留策略（只读）</CardDescription>
        </CardHeader>
        <CardContent className="grid gap-4 md:grid-cols-3">
          <InfoItem label="History Keep Turns" value={rag.memory.historyKeepTurns} />
          <InfoItem label="Summary Enabled" value={<BoolBadge value={rag.memory.summaryEnabled} />} />
          <InfoItem label="TTL Minutes" value={rag.memory.ttlMinutes} />
          <InfoItem label="Summary Start Turns" value={rag.memory.summaryStartTurns} />
          <InfoItem label="Summary Max Chars" value={rag.memory.summaryMaxChars} />
          <InfoItem label="Title Max Length" value={rag.memory.titleMaxLength} />
        </CardContent>
      </Card>

      {/* ===== 链接管理 (可编辑) ===== */}
      <Card>
        <CardHeader>
          <CardTitle>链接管理</CardTitle>
          <CardDescription>配置 GitHub、官方文档、哔哩哔哩跳转链接，未填写的链接点击时将提示未配置</CardDescription>
        </CardHeader>
        <CardContent className="space-y-4">
          <div className="rounded-lg border border-slate-200/70 bg-white px-4 py-3">
            <span className="text-xs text-slate-500">GitHub</span>
            <Input
              className="mt-1 h-8 text-sm"
              value={linkGithub}
              onChange={(e) => setLinkGithub(e.target.value)}
              placeholder="https://github.com/your-org/your-repo"
            />
          </div>
          <div className="rounded-lg border border-slate-200/70 bg-white px-4 py-3">
            <span className="text-xs text-slate-500">官方文档 (Docs)</span>
            <Input
              className="mt-1 h-8 text-sm"
              value={linkDocs}
              onChange={(e) => setLinkDocs(e.target.value)}
              placeholder="https://your-docs-site.com"
            />
          </div>
          <div className="rounded-lg border border-slate-200/70 bg-white px-4 py-3">
            <span className="text-xs text-slate-500">哔哩哔哩 (Bilibili)</span>
            <Input
              className="mt-1 h-8 text-sm"
              value={linkBilibili}
              onChange={(e) => setLinkBilibili(e.target.value)}
              placeholder="https://space.bilibili.com/your-id"
            />
          </div>
        </CardContent>
      </Card>

      {/* ===== 上传配置 (只读) ===== */}
      {upload && (
        <Card>
          <CardHeader>
            <CardTitle>上传配置</CardTitle>
            <CardDescription>文件上传大小限制（只读）</CardDescription>
          </CardHeader>
          <CardContent className="grid gap-4 md:grid-cols-2">
            <InfoItem label="Max File Size" value={upload.maxFileSize ?? "-"} />
            <InfoItem label="Max Request Size" value={upload.maxRequestSize ?? "-"} />
          </CardContent>
        </Card>
      )}
    </div>
  );
}

/* ========== 子组件 ========== */

function InfoItem({ label, value }: { label: string; value: React.ReactNode }) {
  return (
    <div className="flex flex-col gap-1 rounded-lg border border-slate-200/70 bg-white px-4 py-3">
      <span className="text-xs text-slate-500">{label}</span>
      <div className="text-sm font-medium text-slate-800">{value}</div>
    </div>
  );
}

function BoolBadge({ value }: { value: boolean }) {
  return <Badge variant={value ? "default" : "outline"}>{value ? "启用" : "禁用"}</Badge>;
}

function ToggleSmall({ checked, onChange, color }: { checked: boolean; onChange: () => void; color: "blue" | "purple" }) {
  const activeColor = color === "purple" ? "bg-[#8B5CF6]" : "bg-[#3B82F6]";
  return (
    <button
      type="button"
      onClick={onChange}
      className={cn(
        "relative inline-flex h-5 w-9 items-center rounded-full transition-colors",
        checked ? activeColor : "bg-slate-200"
      )}
    >
      <span
        className={cn(
          "inline-block h-3 w-3 transform rounded-full bg-white transition-transform shadow-sm",
          checked ? "translate-x-5" : "translate-x-1"
        )}
      />
    </button>
  );
}
