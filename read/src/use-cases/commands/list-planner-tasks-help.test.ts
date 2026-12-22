import { describe, expect, it } from 'bun:test';
import { meta } from './list-planner-tasks.ts';

// An agent that read only this help said that a card with no assignee does not exist.
describe('the help of list-planner-tasks', () => {
  it('says that a task with no assignee can be absent, and names the command that gives each task of one plan', () => {
    expect(meta.summary).toContain('A task with no assignee can be absent');
    expect(meta.summary).toContain('for each task of one plan, with or without an assignee, use `list-plan-tasks`');
  });
});
