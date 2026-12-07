import { z } from 'zod';
import type { GraphError } from '@ask-marcel/office-core/domain/graph-error.ts';
import type { Result } from '@ask-marcel/office-core/domain/result.ts';
import { err, ok } from '@ask-marcel/office-core/domain/result.ts';
import type { GraphReads } from '@ask-marcel/office-core/use-cases/commands/write-plan.ts';
import type { GraphId } from '../../domain/graph-id.ts';
import { isGraphId } from '../../domain/graph-id.ts';
import type { PlannerPerson } from './planner-people.ts';
import { readPlannerItem, refused } from './planner-reader.ts';
import { unreadable } from './todo-reader.ts';

/*
 * Who can be an assignee of a plan. Planner refuses a task for a person who
 * cannot open the plan: for a group plan, a person who is not a member of the
 * group; for a personal plan, a person that the plan is not shared with
 * (`sharedWith` of the plan details). The check reads the container of the
 * plan with `Prefer: include-unknown-enum-members`, so Graph gives `user` and
 * `roster`, not `unknownFutureValue`. The user is not checked. When no read
 * proves the right of a person, the dry-run says so: no silent pass.
 */

const PREFER = { Prefer: 'include-unknown-enum-members' };
const MEMBERS_PAGE = 999;

const containerSchema = z.object({ type: z.string(), containerId: z.string().nullable().optional() }).loose();
const planSchema = z.object({ title: z.string().optional(), container: containerSchema.nullable().optional() }).loose();
const membersSchema = z.object({ value: z.array(z.object({ id: z.string() }).loose()), '@odata.nextLink': z.string().optional() }).loose();
const sharedSchema = z.object({ sharedWith: z.record(z.string(), z.boolean()).nullable().optional() }).loose();

type PlanOfPeople = { readonly title: string; readonly type: string | undefined; readonly containerId: string | undefined };

// The people who can be assignees, with the words of a refusal; or the reason that no read proves it.
type Access =
  | { readonly kind: string; readonly members: ReadonlySet<string>; readonly why: (name: string) => string; readonly remedy: (name: string) => string }
  | { readonly kind: string; readonly unchecked: string };

const readPlan = async (reads: GraphReads, planId: GraphId): Promise<Result<PlanOfPeople, GraphError>> => {
  const read = await reads.get(`/planner/plans/${planId}`, PREFER);
  if (!read.ok) return read;
  const plan = planSchema.safeParse(read.value);
  if (!plan.success) return err(unreadable('a Planner plan'));
  return ok({ title: plan.data.title ?? '', type: plan.data.container?.type, containerId: plan.data.container?.containerId ?? undefined });
};

const groupWords = {
  kind: 'group plan',
  why: (name: string): string => `${name} is not a member of the group of the plan, and Planner assigns a task only to a member`,
  remedy: (name: string): string => `Add ${name} to the group of the plan`,
};

const groupAccess = async (reads: GraphReads, groupId: string | undefined): Promise<Result<Access, GraphError>> => {
  if (groupId === undefined || !isGraphId(groupId)) return ok({ kind: groupWords.kind, unchecked: 'the plan does not give the id of its group' });
  const read = await reads.get(`/groups/${groupId}/members?$select=id&$top=${MEMBERS_PAGE}`);
  if (!read.ok) return ok({ kind: groupWords.kind, unchecked: `the members of the group cannot be read (${read.error.message})` });
  const page = membersSchema.safeParse(read.value);
  if (!page.success) return err(unreadable('the members of a group'));
  if (page.data['@odata.nextLink'] !== undefined) return ok({ kind: groupWords.kind, unchecked: `the group has more than ${MEMBERS_PAGE} members` });
  return ok({ ...groupWords, members: new Set(page.data.value.map((member) => member.id)) });
};

const sharedKind = (others: number): string => (others === 0 ? 'personal plan shared with nobody' : `personal plan shared with ${others} person(s)`);

const personalAccess = async (reads: GraphReads, planId: GraphId, ownerId: string | undefined): Promise<Result<Access, GraphError>> => {
  const details = await readPlannerItem(reads, 'planDetails', planId);
  if (!details.ok) return details;
  const parsed = sharedSchema.safeParse(details.value.fields);
  if (!parsed.success) return err(unreadable('the details of a Planner plan'));
  const shared = Object.entries(parsed.data.sharedWith ?? {}).flatMap(([id, on]) => (on ? [id] : []));
  const kind = sharedKind(shared.filter((id) => id !== ownerId).length);
  return ok({
    kind,
    members: new Set([...shared, ...(ownerId === undefined ? [] : [ownerId])]),
    why: () => `it is a ${kind}, and Planner assigns a task only to a person that the plan is shared with`,
    remedy: (name) => `Share the plan with ${name} in Planner`,
  });
};

const otherAccess = (type: string | undefined): Access => {
  const kind = type === undefined ? 'plan of a kind that Graph does not give' : `${type} plan`;
  return { kind, unchecked: `this CLI cannot read who can be an assignee of a ${kind}` };
};

const accessOf = async (reads: GraphReads, planId: GraphId, plan: PlanOfPeople): Promise<Result<Access, GraphError>> => {
  if (plan.type === 'group') return groupAccess(reads, plan.containerId);
  if (plan.type === 'user') return personalAccess(reads, planId, plan.containerId);
  return ok(otherAccess(plan.type));
};

const verdictOf = (title: string, access: Access, others: ReadonlyArray<PlannerPerson>): Result<Readonly<Record<string, string>>, GraphError> => {
  const kind = { planKind: access.kind };
  if (others.length === 0) return ok(kind);
  if ('unchecked' in access) return ok({ ...kind, assigneeCheck: `the assignee was not checked: ${access.unchecked}` });
  const outside = others.find((person) => !access.members.has(person.id));
  if (outside === undefined) return ok({ ...kind, assigneeCheck: 'each person can be an assignee of the plan' });
  const { name } = outside;
  return refused(
    'planner_assignee_not_in_plan',
    `--assign: ${name} cannot be an assignee of the plan "${title}": ${access.why(name)}. ${access.remedy(name)}, or give no assignee for this person.`
  );
};

/**
 * The kind of the plan and the check of the people that a run assigns, as the
 * dry-run shows them; or the refusal of a person who cannot be an assignee.
 * No person: no read.
 */
export const checkAssignees = async (reads: GraphReads, planId: GraphId, people: ReadonlyArray<PlannerPerson>): Promise<Result<Readonly<Record<string, string>>, GraphError>> => {
  if (people.length === 0) return ok({});
  const plan = await readPlan(reads, planId);
  if (!plan.ok) return plan;
  const access = await accessOf(reads, planId, plan.value);
  if (!access.ok) return access;
  return verdictOf(
    plan.value.title,
    access.value,
    people.filter((person) => !person.isMe)
  );
};
