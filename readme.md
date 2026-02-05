pnpm/node24  批量处理xlsx文件数据聚合
{
  "input_dir": "input_dir", // 批量处理当前目录下的xlsx
  "out_dir":"handles", // 输出目录
  "group_by": ["TARGET_DOC_ID","desc"],       // 分类字段，排序方式   
  "agg": {
    "CREDIT_AMOUNT": "sum", // 聚合字段，聚合方式
    "DEBIT_AMOUNT": "sum"
  }
}