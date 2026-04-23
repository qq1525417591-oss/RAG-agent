import * as React from "react";
import { ExternalLink, Github, Menu } from "lucide-react";

import { Button } from "@/components/ui/button";
import { useChatStore } from "@/stores/chatStore";
import { getSystemSettings } from "@/services/settingsService";

interface HeaderProps {
  onToggleSidebar: () => void;
}

export function Header({ onToggleSidebar }: HeaderProps) {
  const { currentSessionId, sessions } = useChatStore();
  const [githubUrl, setGithubUrl] = React.useState<string | null>(null);
  const currentSession = React.useMemo(
    () => sessions.find((session) => session.id === currentSessionId),
    [sessions, currentSessionId]
  );

  React.useEffect(() => {
    getSystemSettings()
      .then((settings) => {
        setGithubUrl(settings.links?.github || null);
      })
      .catch(() => null);
  }, []);

  const handleGithubClick = () => {
    if (!githubUrl) {
      alert("GitHub 链接未配置，请在管理后台「系统设置 → 链接管理」中配置");
      return;
    }
    window.open(githubUrl, "_blank", "noreferrer");
  };

  return (
    <header className="sticky top-0 z-20 bg-white">
      <div className="flex h-16 items-center justify-between px-6">
        <div className="flex items-center gap-2">
          <Button
            variant="ghost"
            size="icon"
            onClick={onToggleSidebar}
            aria-label="切换侧边栏"
            className="text-gray-500 hover:bg-gray-100 lg:hidden"
          >
            <Menu className="h-5 w-5" />
          </Button>
          <p className="text-base font-medium text-gray-900">
            {currentSession?.title || "新对话"}
          </p>
        </div>
        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={handleGithubClick}
            className={githubUrl
              ? "flex items-center gap-2 rounded-xl border border-gray-200 px-3 py-1.5 text-sm text-gray-600 transition hover:bg-gray-100 hover:text-gray-900"
              : "flex items-center gap-2 rounded-xl border border-gray-200 px-3 py-1.5 text-sm text-gray-400 cursor-default"
            }
            aria-label="打开 GitHub 仓库"
          >
            <Github className="h-4 w-4" />
            <span className="font-medium">Star</span>
          </button>
        </div>
      </div>
    </header>
  );
}
