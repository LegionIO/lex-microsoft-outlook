# frozen_string_literal: true

require 'legion/extensions/microsoft/outlook/helpers/client'

module Legion
  module Extensions
    module Microsoft
      module Outlook
        module Runners
          # Runner module for mail-folder read operations.
          #
          # Log redaction policy: only ids, counts, folder names, status codes,
          # and mailbox:<owner> — never body/bodyPreview/subject/content/recipient.
          module Folders
            extend Legion::Extensions::Definitions
            include Legion::Extensions::Microsoft::Outlook::Helpers::Client
            include Legion::Extensions::Helpers::Lex if Legion::Extensions.const_defined?(:Helpers, false) &&
                                                        Legion::Extensions::Helpers.const_defined?(:Lex, false)

            def self.trigger_words
              %w[folder folders mailfolder mailfolders]
            end

            definition :list_folders,
                       desc:         'List mail folders in a mailbox via Microsoft Graph',
                       mcp_prefix:   'outlook.list_folders',
                       mcp_category: 'outlook_mail',
                       mcp_tier:     :standard,
                       idempotent:   true,
                       inputs:       { properties: { mailbox:   { type: 'string' },
                                                     top:       { type: 'integer' },
                                                     max_pages: { type: 'integer' } },
                                       required:   [] }

            def list_folders(mailbox: nil, top: 50, max_pages: 20, **)
              folders = graph_paginate("#{mailbox_path(mailbox)}/mailFolders",
                                       params: { '$top' => top }, max_pages: max_pages)
              log.debug("list_folders: retrieved #{folders.size} folders " \
                        "mailbox:#{mailbox || auth_qualifier}")
              { result: folders }
            end

            definition :list_folder_messages,
                       desc:         'List messages in a mail folder (well-known name or id) via Microsoft Graph',
                       mcp_prefix:   'outlook.list_folder_messages',
                       mcp_category: 'outlook_mail',
                       mcp_tier:     :standard,
                       idempotent:   true,
                       inputs:       { properties: { folder:    { type: 'string' },
                                                     mailbox:   { type: 'string' },
                                                     top:       { type: 'integer' },
                                                     select:    { type: 'string' },
                                                     max_pages: { type: 'integer' } },
                                       required:   ['folder'] }

            # `folder` accepts a well-known name (inbox, sentitems, drafts, …)
            # or a raw folder id — Graph resolves both at the same path segment.
            def list_folder_messages(folder:, mailbox: nil, top: 50, select: nil, max_pages: 20, **)
              params = { '$top' => top, '$orderby' => 'receivedDateTime desc' }
              params['$select'] = select if select

              messages = graph_paginate("#{mailbox_path(mailbox)}/mailFolders/#{folder}/messages",
                                        params: params, max_pages: max_pages)
              log.debug("list_folder_messages: retrieved #{messages.size} messages " \
                        "from folder:#{folder} mailbox:#{mailbox || auth_qualifier}")
              { result: messages }
            end
          end
        end
      end
    end
  end
end
