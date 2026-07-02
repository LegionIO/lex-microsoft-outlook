# frozen_string_literal: true

module Legion
  module Extensions
    module Outlook
      module Runners
        # Runner module for mail-message operations.
        #
        # Included into Client after all requires are complete so that methods
        # are only registered in the catalog once the full API surface is ready.
        #
        # Log redaction policy: NEVER interpolate body, bodyPreview, subject,
        # content, or recipient data into any log call.  Log only ids, counts,
        # folder names, status codes, and mailbox:<owner>.
        module Messages
          include Helpers::Client

          DEFINITION = {
            list_messages: {
              idempotent: true,
              mcp:        'outlook.messages.list_messages',
              description: 'List mail messages in a mailbox folder via Microsoft Graph'
            }
          }.freeze

          # List messages from a mail folder via Microsoft Graph.
          #
          # @param mailbox [String, nil]  mailbox identifier (nil → resolved via qualifier)
          # @param folder  [String]       folder well-known name or id (default: 'inbox')
          # @param top     [Integer]      max items per page (Graph $top)
          # @param select  [String, nil]  comma-separated field list ($select)
          # @param filter  [String, nil]  OData filter expression ($filter)
          # @param max_pages [Integer]    pagination ceiling
          # @return [Array<Hash>]         array of message objects
          def list_messages(
            mailbox: nil,
            folder: 'inbox',
            top: 50,
            select: nil,
            filter: nil,
            max_pages: 20,
            **_opts
          )
            base      = "#{mailbox_path(mailbox)}/mailFolders/#{folder}/messages"
            params    = { '$top' => top, '$orderby' => 'receivedDateTime desc' }
            params['$select'] = select if select
            params['$filter'] = filter if filter

            owner    = mailbox || 'me'
            messages = graph_paginate(base, params: params, max_pages: max_pages)

            Legion::Logging.debug(
              "list_messages: retrieved #{messages.size} messages " \
              "from folder:#{folder} mailbox:#{owner}"
            )

            messages
          end
        end
      end
    end
  end
end
