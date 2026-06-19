```
// 365User
pac code add-data-source -a "shared_office365users" -c "642e49e7de7c459f97e7f8333d1b3617"
```

```
// 申請リスト
pac code add-data-source `
-a "shared_sharepointonline" `
-c "5d7b67c790144fc7bbee6cf780adad93" `
-t "ApplicationList" `
-d "https://hearbest.sharepoint.com/sites/ResourceManagement"
```

```
// 承認流れ
pac code add-data-source `
-a "shared_sharepointonline" `
-c "5d7b67c790144fc7bbee6cf780adad93" `
-t "ApprovalHistory" `
-d "https://hearbest.sharepoint.com/sites/ResourceManagement"
```