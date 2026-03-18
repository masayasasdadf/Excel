import { WebClient } from '@slack/web-api';

interface AddMembersResult {
  success: boolean;
  channelId: string;
  addedUsers: string[];
  failedUsers: { userId: string; error: string }[];
}

export async function addChannelMembers(
  token: string,
  channelId: string,
  userIds: string[]
): Promise<AddMembersResult> {
  const client = new WebClient(token);
  const addedUsers: string[] = [];
  const failedUsers: { userId: string; error: string }[] = [];

  for (const userId of userIds) {
    try {
      await client.conversations.invite({
        channel: channelId,
        users: userId,
      });
      addedUsers.push(userId);
      console.log(`Added user ${userId} to channel ${channelId}`);
    } catch (error) {
      const errorMessage = error instanceof Error ? error.message : String(error);

      if (errorMessage.includes('already_in_channel')) {
        console.log(`User ${userId} is already in the channel`);
        addedUsers.push(userId);
      } else {
        console.error(`Failed to add user ${userId}: ${errorMessage}`);
        failedUsers.push({ userId, error: errorMessage });
      }
    }
  }

  return {
    success: failedUsers.length === 0,
    channelId,
    addedUsers,
    failedUsers,
  };
}

export async function getChannelMembers(
  token: string,
  channelId: string
): Promise<string[]> {
  const client = new WebClient(token);
  const members: string[] = [];
  let cursor: string | undefined;

  do {
    const response = await client.conversations.members({
      channel: channelId,
      cursor,
      limit: 200,
    });

    if (response.members) {
      members.push(...response.members);
    }
    cursor = response.response_metadata?.next_cursor;
  } while (cursor);

  return members;
}

export async function addAllWorkspaceMembers(
  token: string,
  channelId: string
): Promise<AddMembersResult> {
  const client = new WebClient(token);
  const userIds: string[] = [];
  let cursor: string | undefined;

  do {
    const response = await client.users.list({
      cursor,
      limit: 200,
    });

    if (response.members) {
      for (const member of response.members) {
        if (member.id && !member.is_bot && !member.deleted) {
          userIds.push(member.id);
        }
      }
    }
    cursor = response.response_metadata?.next_cursor;
  } while (cursor);

  return addChannelMembers(token, channelId, userIds);
}

async function main() {
  const token = process.env.SLACK_TOKEN;
  const channelId = process.env.SLACK_CHANNEL_ID;
  const userIds = process.env.SLACK_USER_IDS?.split(',');

  if (!token) {
    console.error('SLACK_TOKEN environment variable is required');
    process.exit(1);
  }

  if (!channelId) {
    console.error('SLACK_CHANNEL_ID environment variable is required');
    process.exit(1);
  }

  if (!userIds || userIds.length === 0) {
    console.log('No user IDs provided. Fetching current channel members...');
    const members = await getChannelMembers(token, channelId);
    console.log('Current channel members:', members);
    return;
  }

  const result = await addChannelMembers(token, channelId, userIds);
  console.log('Result:', JSON.stringify(result, null, 2));
}

main().catch(console.error);
