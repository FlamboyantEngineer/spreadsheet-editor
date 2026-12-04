import type { Writable } from '../model/writable.js';
import type { EditorPerson } from './adapters.js';
import type { LocalPresence, PresenceAdapter, SpreadsheetPeer } from './presence-adapters.js';
import { notifyRegistered } from './subscriptions.js';

/** People who share presence in memory, such as two editors on one lab page. */
export interface MemoryPresenceRoom {
  /** The presence adapter of one person, who publishes as themselves and sees everyone else. */
  join(person: EditorPerson): PresenceAdapter;
}

type Listener = { person: string; onPeers: (peers: readonly SpreadsheetPeer[]) => void };

/** Presence kept in memory and shared by everyone who joins (SE-ADAPTERS-4.2). */
export function createMemoryPresenceRoom(): MemoryPresenceRoom {
  const published = new Map<string, Map<string, SpreadsheetPeer>>();
  const listeners = new Map<string, Set<Listener>>();
  const sortedPeers = new WeakMap<Map<string, SpreadsheetPeer>, SpreadsheetPeer[]>();
  function peersFor(workbookId: string, person: string) {
    const people = published.get(workbookId);
    if (!people) return [];
    let sorted = sortedPeers.get(people);
    if (!sorted) {
      sorted = [...people.values()].sort(
        (a, b) => a.name.localeCompare(b.name) || a.id.localeCompare(b.id),
      );
      sortedPeers.set(people, sorted);
    }
    return structuredClone(sorted.filter((peer) => peer.id !== person));
  }
  function notify(workbookId: string) {
    const set = listeners.get(workbookId);
    if (set)
      notifyRegistered(set, (listener) => listener.onPeers(peersFor(workbookId, listener.person)));
  }
  return {
    join({ id, name, avatarUrl }) {
      const mine = new WeakSet<SpreadsheetPeer>();
      return {
        publish(workbookId, presence: LocalPresence | null) {
          const people = published.get(workbookId) ?? new Map<string, SpreadsheetPeer>();
          published.set(workbookId, people);
          if (presence) {
            const { at, editLock, status } = presence;
            const fields: Writable<SpreadsheetPeer> = { id, name, at, status };
            if (editLock !== undefined) fields.editLock = editLock;
            if (avatarUrl !== undefined) fields.avatar = avatarUrl;
            const peer = structuredClone(fields);
            people.set(id, peer);
            mine.add(peer);
          } else {
            const current = people.get(id);
            if (current && !mine.has(current)) return;
            people.delete(id);
            if (!people.size) published.delete(workbookId);
          }
          sortedPeers.delete(people);
          notify(workbookId);
        },
        subscribe(workbookId, onPeers) {
          const listener: Listener = { person: id, onPeers };
          const set = listeners.get(workbookId) ?? new Set<Listener>();
          listeners.set(workbookId, set);
          set.add(listener);
          const stop = () => {
            if (set.delete(listener) && !set.size) listeners.delete(workbookId);
          };
          try {
            onPeers(peersFor(workbookId, id));
            return stop;
          } catch (error) {
            stop();
            throw error;
          }
        },
      };
    },
  };
}
