# 快速开始指南

## 5分钟快速上手

### 1. 安装依赖
```powershell
.\install.ps1
```

### 2. 配置工具
```powershell
Copy-Item config.example.json config.json
notepad config.json
```

在 `config.json` 中填入你的语雀账号信息：
```json
{
  "yuque": {
    "username": "你的语雀用户名",
    "password": "你的语雀密码"
  }
}
```

### 3. 运行工具
```powershell
.\run.ps1
```

就这么简单！🎉

## 常用命令

```powershell
# 完整流程
.\run.ps1

# 只导出语雀文档
.\run.ps1 -Mode export

# 只转换文档
.\run.ps1 -Mode convert

# 只部署 Hexo
.\run.ps1 -Mode deploy
```

## 遇到问题？

查看 [README.md](README.md) 获取详细说明和故障排除指南。
