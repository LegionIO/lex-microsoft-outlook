# frozen_string_literal: true

require 'base64'
require 'faraday'

require 'legion/extensions/outlook/version'
require 'legion/extensions/outlook/graph_client'
require 'legion/extensions/outlook/middleware/retry_after'
require 'legion/extensions/outlook/middleware/throttle_circuit'
require 'legion/extensions/outlook/helpers/client'
# Runners must be required before Client (Client includes them).
require 'legion/extensions/outlook/runners/messages'
# Client is required last — it includes all runner modules so they are only
# registered in the catalog once the full API surface is available.
require 'legion/extensions/outlook/client'

module Legion
  module Extensions
    module Outlook
      # Default settings registered with the Legion settings subsystem.
      #
      # outlook.auth.qualifier is read at call-time (never cached), so changing
      # it at runtime switches which token / mailbox path is used.
      def self.default_settings
        {
          auth: {
            qualifier: :delegated
          },
          ingest: {
            enabled:       false,
            store_traces:  false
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
