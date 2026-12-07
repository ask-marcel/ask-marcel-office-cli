import { describe, expect, it } from 'bun:test';
import type { PlannerStoreFake } from '../../test-helpers/planner-store-fake.ts';
import { ANN, createPlannerStoreFake, GROUP, ME } from '../../test-helpers/planner-store-fake.ts';
import { runWrite } from '../../test-helpers/run-write.ts';

/*
 * The check of the people that create-planner-task and update-planner-task
 * assign: a person who cannot open the plan is refused before any write, in
 * the dry-run and in the run, and the dry-run names the kind of the plan.
 * When no read proves the right of a person, the dry-run says so.
 */

const ANN_NOT_SHARED =
  '--assign: Ann Lee cannot be an assignee of the plan "Launch": it is a personal plan shared with nobody, and Planner assigns a task only to a person that the plan is shared with. Share the plan with Ann Lee in Planner, or give no assignee for this person.';
const ANN_NOT_MEMBER =
  '--assign: Ann Lee cannot be an assignee of the plan "Team": Ann Lee is not a member of the group of the plan, and Planner assigns a task only to a member. Add Ann Lee to the group of the plan, or give no assignee for this person.';
const UNREADABLE = (what: string): string => `Graph gave ${what} in a shape that this CLI cannot read.`;
const MEMBERS = `GET /groups/${GROUP.id}/members`;

const writes = (planner: PlannerStoreFake): ReadonlyArray<string> => planner.calls.filter((call) => !call.startsWith('GET'));

const sharedWithNobody = (): PlannerStoreFake => {
  const planner = createPlannerStoreFake();
  planner.edit('/planner/plans/plan-1/details', {
    sharedWith: { [ME.id]: true },
  });
  return planner;
};

const withGroupItems = (): PlannerStoreFake => {
  const planner = createPlannerStoreFake();
  planner.items.set('/planner/buckets/bucket-g', {
    id: 'bucket-g',
    name: 'Ideas',
    planId: 'plan-g',
    orderHint: 'a',
    '@odata.etag': 'W/"bg"',
  });
  planner.items.set('/planner/tasks/task-g', {
    id: 'task-g',
    planId: 'plan-g',
    bucketId: 'bucket-g',
    title: 'Team task',
    assignments: {},
    '@odata.etag': 'W/"tg"',
  });
  return planner;
};

const create = async (planner: PlannerStoreFake, plan: string, assign: string, dryRun = true): Promise<Record<string, unknown>> =>
  runWrite(
    planner.graph,
    'create-planner-task',
    {
      plan,
      bucket: plan === 'plan-g' ? 'bucket-g' : 'bucket-a',
      title: 'Book the room',
      assign,
      notifyOthers: 'true',
    },
    { dryRun }
  );

const update = async (planner: PlannerStoreFake, taskId: string, assign: string, dryRun = true): Promise<Record<string, unknown>> =>
  runWrite(planner.graph, 'update-planner-task', { taskId, assign, notifyOthers: 'true' }, { dryRun });

// The words of the dry-run of create-planner-task on a plan: the kind of the plan and the check of the people.
const checkOf = async (planner: PlannerStoreFake, plan: string, assign = 'ann@example.com'): Promise<unknown> => {
  const dry = (await create(planner, plan, assign)) as {
    changes?: Array<{ before: Record<string, string> }>;
    error?: unknown;
  };
  const before = dry.changes?.[0]?.before ?? {
    error: JSON.stringify(dry.error),
  };
  return {
    planKind: before['planKind'],
    assigneeCheck: before['assigneeCheck'],
  };
};

describe('the assignee of a personal plan', () => {
  it('refuses Ann on a plan shared with nobody, in the dry-run and in the run of both commands, before any write', async () => {
    const planner = sharedWithNobody();
    const refusal = {
      error: {
        code: 'planner_assignee_not_in_plan',
        source: 'validation',
        message: ANN_NOT_SHARED,
      },
    };
    expect(await create(planner, 'plan-1', 'ann@example.com')).toMatchObject(refusal);
    expect(await create(planner, 'plan-1', 'me, ann@example.com', false)).toMatchObject(refusal);
    expect(await update(planner, 'task-1', ANN.id)).toMatchObject(refusal);
    expect(await update(planner, 'task-1', ANN.id, false)).toMatchObject(refusal);
    expect(writes(planner)).toEqual([]);
  });

  it('passes --assign me on a plan shared with nobody, and names the kind of the plan', async () => {
    const planner = sharedWithNobody();
    const dry = await runWrite(planner.graph, 'create-planner-task', { plan: 'Launch', bucket: 'To do', title: 'Book the room', assign: 'me' }, { dryRun: true });
    expect(dry).toMatchObject({
      changes: [
        {
          before: {
            assign: 'Robin Doe (you)',
            planKind: 'personal plan shared with nobody',
          },
        },
      ],
    });
    expect(await checkOf(planner, 'plan-1', 'me')).toEqual({
      planKind: 'personal plan shared with nobody',
      assigneeCheck: undefined,
    });
  });

  it('passes a person that the plan is shared with, and the owner of a plan that is shared with the user', async () => {
    const planner = createPlannerStoreFake();
    expect(await checkOf(planner, 'plan-1')).toEqual({
      planKind: 'personal plan shared with 1 person(s)',
      assigneeCheck: 'each person can be an assignee of the plan',
    });
    planner.edit('/planner/plans/plan-1', {
      container: { type: 'user', containerId: ANN.id },
    });
    planner.edit('/planner/plans/plan-1/details', {
      sharedWith: { [ME.id]: true },
    });
    expect(await checkOf(planner, 'plan-1')).toEqual({
      planKind: 'personal plan shared with 1 person(s)',
      assigneeCheck: 'each person can be an assignee of the plan',
    });
  });

  it('does not count a person whose entry of sharedWith is false', async () => {
    const planner = createPlannerStoreFake();
    planner.edit('/planner/plans/plan-1/details', {
      sharedWith: { [ME.id]: true, [ANN.id]: false },
    });
    expect(await create(planner, 'plan-1', 'ann@example.com')).toMatchObject({
      error: { message: ANN_NOT_SHARED },
    });
  });
});

describe('the assignee of a group plan', () => {
  it('passes a member of the group and names the kind of the plan', async () => {
    const planner = withGroupItems();
    expect(await checkOf(planner, 'plan-g')).toEqual({
      planKind: 'group plan',
      assigneeCheck: 'each person can be an assignee of the plan',
    });
    expect(await update(planner, 'task-g', 'ann@example.com')).toMatchObject({
      changes: [{ before: { assign: 'Ann Lee', planKind: 'group plan' } }],
    });
    expect(planner.calls).toContain(MEMBERS);
  });

  it('refuses a person who is not a member of the group, in both commands, before any write', async () => {
    const planner = withGroupItems();
    planner.answers.set(MEMBERS, { value: [{ id: ME.id }] });
    const refusal = {
      error: {
        code: 'planner_assignee_not_in_plan',
        source: 'validation',
        message: ANN_NOT_MEMBER,
      },
    };
    expect(await create(planner, 'plan-g', 'ann@example.com', false)).toMatchObject(refusal);
    expect(await update(planner, 'task-g', 'ann@example.com', false)).toMatchObject(refusal);
    expect(writes(planner)).toEqual([]);
  });
});

describe('an assignee that no read can check', () => {
  it('says that the assignee was not checked when the members of the group cannot be read or are too many', async () => {
    const planner = withGroupItems();
    planner.failures.set(MEMBERS, {
      type: 'api_error',
      status: 403,
      message: 'Missing scope',
    });
    expect(await checkOf(planner, 'plan-g')).toEqual({
      planKind: 'group plan',
      assigneeCheck: 'the assignee was not checked: the members of the group cannot be read (Missing scope)',
    });
    planner.failures.clear();
    planner.answers.set(MEMBERS, {
      value: [{ id: ME.id }],
      '@odata.nextLink': 'https://graph.microsoft.com/v1.0/next',
    });
    expect(await checkOf(planner, 'plan-g')).toEqual({
      planKind: 'group plan',
      assigneeCheck: 'the assignee was not checked: the group has more than 999 members',
    });
  });

  it('says that the assignee was not checked when the group plan gives no group id that this CLI can read', async () => {
    const planner = withGroupItems();
    const unchecked = {
      planKind: 'group plan',
      assigneeCheck: 'the assignee was not checked: the plan does not give the id of its group',
    };
    planner.edit('/planner/plans/plan-g', { container: { type: 'group' } });
    expect(await checkOf(planner, 'plan-g')).toEqual(unchecked);
    planner.edit('/planner/plans/plan-g', {
      container: { type: 'group', containerId: 'a/b' },
    });
    expect(await checkOf(planner, 'plan-g')).toEqual(unchecked);
  });

  it('says that the assignee was not checked on a roster plan and on a plan with no container, and shows only the kind for the user', async () => {
    const planner = createPlannerStoreFake();
    planner.edit('/planner/plans/plan-1', {
      container: { type: 'roster', containerId: 'roster-1' },
    });
    expect(await checkOf(planner, 'plan-1')).toEqual({
      planKind: 'roster plan',
      assigneeCheck: 'the assignee was not checked: this CLI cannot read who can be an assignee of a roster plan',
    });
    expect(await checkOf(planner, 'plan-1', 'me')).toEqual({
      planKind: 'roster plan',
      assigneeCheck: undefined,
    });
    planner.edit('/planner/plans/plan-1', { container: null });
    expect(await checkOf(planner, 'plan-1')).toEqual({
      planKind: 'plan of a kind that Graph does not give',
      assigneeCheck: 'the assignee was not checked: this CLI cannot read who can be an assignee of a plan of a kind that Graph does not give',
    });
  });
});

describe('the reads of the assignee check', () => {
  it('reads no plan for a change that assigns nobody', async () => {
    const planner = createPlannerStoreFake();
    await runWrite(planner.graph, 'update-planner-task', { taskId: 'task-1', unassign: 'me', assign: ME.id }, { dryRun: true });
    await runWrite(planner.graph, 'update-planner-task', { taskId: 'task-1', unassign: 'me' }, { dryRun: true });
    expect(planner.calls.filter((call) => call.startsWith('GET /planner/plans/'))).toEqual([]);
  });

  it('gives the error of a failed read of the plan or of its details', async () => {
    const planner = createPlannerStoreFake();
    const later = {
      type: 'api_error' as const,
      status: 503,
      message: 'Try again later.',
    };
    planner.failures.set('GET /planner/plans/plan-1', later);
    expect(await update(planner, 'task-1', ANN.id)).toMatchObject({
      error: { message: 'Try again later.' },
    });
    planner.failures.clear();
    planner.failures.set('GET /planner/plans/plan-1/details', later);
    expect(await update(planner, 'task-1', ANN.id)).toMatchObject({
      error: { message: 'Try again later.' },
    });
  });

  it('refuses a plan, a list of members or plan details in a shape that this CLI cannot read', async () => {
    const planner = withGroupItems();
    planner.answers.set('GET /planner/plans/plan-1', {
      '@odata.etag': 'W/"p"',
      container: { type: 5 },
    });
    expect(await update(planner, 'task-1', ANN.id)).toMatchObject({
      error: { message: UNREADABLE('a Planner plan') },
    });
    planner.answers.clear();
    planner.answers.set(MEMBERS, { value: 'nobody' });
    expect(await update(planner, 'task-g', ANN.id)).toMatchObject({
      error: { message: UNREADABLE('the members of a group') },
    });
    planner.edit('/planner/plans/plan-1/details', { sharedWith: 'nobody' });
    expect(await update(planner, 'task-1', ANN.id)).toMatchObject({
      error: { message: UNREADABLE('the details of a Planner plan') },
    });
  });
});
