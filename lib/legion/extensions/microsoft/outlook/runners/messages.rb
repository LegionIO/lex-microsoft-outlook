# frozen_string_literal: true

require 'legion/extensions/microsoft/outlook/helpers/client'

module Legion
  module Extensions
    module Microsoft
      module Outlook
        module Runners
          # Runner module for mail-message operations.
          #
          # Log redaction policy: NEVER interpolate body, bodyPreview, subject,
          # content, or recipient data into any log call. Log only ids, counts,
          # folder names, status codes, and mailbox:<owner>.
          module Messages
            extend Legion::Extensions::Definitions
            include Legion::Extensions::Microsoft::Outlook::Helpers::Client
            include Legion::Extensions::Helpers::Lex if Legion::Extensions.const_defined?(:Helpers, false) &&
                                                        Legion::Extensions::Helpers.const_defined?(:Lex, false)

            def self.trigger_words
              %w[outlook email mail inbox message messages]
            end

            # $filter is treated as caller-supplied and untrusted (issue #4):
            # only these fields and operators are ever forwarded to Graph.
            FILTER_FIELDS    = %w[subject from receivedDateTime].freeze
            FILTER_OPERATORS = %w[eq ne gt ge lt le].freeze

            definition :list_messages,
                       desc:         'List mail messages in a mailbox folder via Microsoft Graph',
                       mcp_prefix:   'outlook.list_messages',
                       mcp_category: 'outlook_mail',
                       mcp_tier:     :standard,
                       idempotent:   true,
                       inputs:       { properties: { mailbox:   { type: 'string' },
                                                     folder:    { type: 'string' },
                                                     top:       { type: 'integer' },
                                                     select:    { type: 'string' },
                                                     filter:    { type: 'string' },
                                                     max_pages: { type: 'integer' } },
                                       required:   [] }

            # List messages from a mail folder via Microsoft Graph.
            def list_messages(mailbox: nil, folder: 'inbox', top: 50, select: nil,
                              filter: nil, max_pages: 20, **)
              base   = "#{mailbox_path(mailbox)}/mailFolders/#{folder}/messages"
              params = { '$top' => top, '$orderby' => 'receivedDateTime desc' }
              params['$select'] = select if select
              params['$filter'] = safe_filter(filter) if filter

              messages = graph_paginate(base, params: params, max_pages: max_pages)
              log.debug("list_messages: retrieved #{messages.size} messages " \
                        "from folder:#{folder} mailbox:#{mailbox_owner(mailbox)}")
              { result: messages }
            end

            definition :get_message,
                       desc:         'Get a single mail message by id via Microsoft Graph',
                       mcp_prefix:   'outlook.get_message',
                       mcp_category: 'outlook_mail',
                       mcp_tier:     :standard,
                       idempotent:   true,
                       inputs:       { properties: { id:      { type: 'string' },
                                                     mailbox: { type: 'string' },
                                                     select:  { type: 'string' } },
                                       required:   ['id'] }

            # Fetch one message. Optional $select trims fields (e.g. drop body).
            def get_message(id:, mailbox: nil, select: nil, **)
              params = {}
              params['$select'] = select if select
              message = graph_get("#{mailbox_path(mailbox)}/messages/#{id}", params: params)
              log.debug("get_message: id:#{id} mailbox:#{mailbox_owner(mailbox)} " \
                        "found:#{!message.nil?}")
              { result: message }
            end

            definition :search_messages,
                       desc:         'Search a mailbox with injection-safe $search / whitelisted $filter',
                       mcp_prefix:   'outlook.search_messages',
                       mcp_category: 'outlook_mail',
                       mcp_tier:     :standard,
                       idempotent:   true,
                       inputs:       { properties: { query:     { type: 'string' },
                                                     mailbox:   { type: 'string' },
                                                     field:     { type: 'string' },
                                                     operator:  { type: 'string' },
                                                     value:     { type: 'string' },
                                                     top:       { type: 'integer' },
                                                     max_pages: { type: 'integer' } },
                                       required:   [] }

            # Search messages. The caller/LLM is an UNTRUSTED query author:
            #   - `query` is percent/quote-encoded into a KQL string so it cannot
            #     break out of the quoted $search value.
            #   - $filter is built ONLY from a whitelisted field + operator +
            #     encoded value; a raw operator/field string is rejected, never
            #     forwarded to Graph.
            def search_messages(query: nil, mailbox: nil, field: nil, operator: nil,
                                value: nil, top: 25, max_pages: 5, **)
              params = { '$top' => top }
              params['$search'] = encode_search(query) if query
              params['$filter'] = build_filter(field: field, operator: operator, value: value) if field

              messages = graph_paginate("#{mailbox_path(mailbox)}/messages",
                                        params: params, max_pages: max_pages)
              log.debug("search_messages: retrieved #{messages.size} messages " \
                        "mailbox:#{mailbox_owner(mailbox)} filtered:#{!field.nil?}")
              { result: messages }
            end

            private

            # Encode an untrusted $search term into a safe quoted KQL string.
            # Quotes are the only breakout vector inside "…" — escape them and
            # wrap. The whole value is quoted so operators like `or 1 eq 1`
            # become a literal search string, not query structure.
            def encode_search(query)
              escaped = query.to_s.gsub('"', '\\"')
              "\"#{escaped}\""
            end

            # Build a whitelisted $filter clause. Rejects any field or operator
            # not on the allow-list rather than forwarding caller text to Graph.
            def build_filter(field:, operator:, value:)
              field = field.to_s
              operator = (operator || 'eq').to_s
              raise ArgumentError, "unsupported $filter field: #{field.inspect} (allowed: #{FILTER_FIELDS.join(', ')})" unless FILTER_FIELDS.include?(field)
              unless FILTER_OPERATORS.include?(operator)
                raise ArgumentError, "unsupported $filter operator: #{operator.inspect} (allowed: #{FILTER_OPERATORS.join(', ')})"
              end

              "#{field} #{operator} #{quote_filter_value(value)}"
            end

            # A caller passing a raw $filter string (list_messages) is still
            # untrusted — only accept it if it parses as a single whitelisted
            # `field operator value` clause; otherwise reject.
            def safe_filter(filter)
              parts = filter.to_s.strip.split(/\s+/, 3)
              raise ArgumentError, "malformed $filter: #{filter.inspect}" unless parts.length == 3

              build_filter(field: parts[0], operator: parts[1], value: parts[2].delete_prefix("'").delete_suffix("'"))
            end

            # OData string literals are single-quoted with '' escaping.
            def quote_filter_value(value)
              "'#{value.to_s.gsub("'", "''")}'"
            end

            # Log-safe owner label — never the message content.
            def mailbox_owner(mailbox)
              mailbox || auth_qualifier
            end
          end
        end
      end
    end
  end
end
