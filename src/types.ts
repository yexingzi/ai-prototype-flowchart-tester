export type Priority = '低' | '中' | '高' | '紧急';

export interface GeneratedTestCase {
  id: string;
  title: string;
  description: string;
  steps: string[];
  expectedResult: string;
  priority: Priority;
}
