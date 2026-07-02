# frozen_string_literal: true

require 'base64'
require 'faraday'

require 'legion/extensions/microsoft/outlook/version'
require 'legion/extensions/microsoft/outlook/errors'
require 'legion/extensions/microsoft/outlook/faraday/retry_after'
require 'legion/extensions/microsoft/outlook/faraday/throttle_circuit'
require 'legion/extensions/microsoft/outlook/helpers/graph_client'
require 'legion/extensions/microsoft/outlook/helpers/client'
require 'legion/extensions/microsoft/outlook/helpers/high_water_mark'
require 'legion/extensions/microsoft/outlook/helpers/permission_guard'

# Runners are required before Client (Client includes them) so the catalog
# reflects the full API surface at once.
require 'legion/extensions/microsoft/outlook/runners/auth'
require 'legion/extensions/microsoft/outlook/runners/messages'
require 'legion/extensions/microsoft/outlook/runners/folders'
require 'legion/extensions/microsoft/outlook/runners/send'

require 'legion/extensions/microsoft/outlook/client'

# Phase-2 ingest actor — only load when the Actors framework is present.
if defined?(Legion::Extensions::Actors) &&
   Legion::Extensions::Actors.const_defined?(:Every, false)
  require 'legion/extensions/microsoft/outlook/actors/mailbox_poller'
end

module Legion
  module Extensions
    module Microsoft
      module Outlook
        # Default settings registered with the Legion settings subsystem.
        #
        # outlook.auth.qualifier is read at call-time (never cached), so
        # changing it at runtime switches which token / mailbox path is used.
        def self.default_settings
          {
            auth:   {
              qualifier: :delegated
            },
            ingest: {
              enabled:      false, # OFF BY DEFAULT — gated by HITL-D (issue #12)
              store_traces: false,
              interval:     900,
              folder:       'inbox',
              mailboxes:    []
            },
            client: {
              retry_count:        3,
              retry_wait:         0.5,
              throttle_threshold: 10,
              throttle_window:    60
            }
          }
        end

        # Words that trigger routing of natural-language queries to this extension.
        def self.trigger_words
          %w[outlook email mail inbox]
        end

        # This extension is not remotely invocable (catalog only).
        def self.remote_invocable?
          false
        end

        # Guarded registration — defensive against load-order races.
        # Matches the pattern used by lex-microsoft_teams.
        extend Legion::Extensions::Core if Legion::Extensions.const_defined?(:Core, false)
      end
    end
  end
end
