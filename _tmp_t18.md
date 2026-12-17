**表 18　主要数据表与索引**

| 表             | 主键                           | 关键索引                                     | 用途        |
| ------------- | ---------------------------- | ---------------------------------------- | --------- |
| report_set    | set_id                       | (station_code, report_no, round) 唯一      | 报告集与轮次    |
| document      | doc_id                       | set_id；doc_type                          | 单据与版式路由   |
| vehicle       | vehicle_id                   | set_id                                   | 车型与限值档位选择 |
| item_record   | record_id                    | doc_id；item_code                         | 项目记录与判定输入 |
| evidence      | evidence_id                  | record_id；clause_no                      | 证据定位      |
| clause_index  | (std_no, version, clause_no) | 向量列 HNSW；item_code                       | 条款索引与召回   |
| rule          | rule_id                      | (item_code, std_version, condition_hash) | 规则库       |
| output_record | output_id                    | set_id；model_version                     | 生成结果与版本   |
| quality       | quality_id                   | set_id                                   | 校验结果与缺陷记录 |