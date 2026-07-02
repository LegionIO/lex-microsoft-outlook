# frozen_string_literal: true

# ---------------------------------------------------------------------------
# Minimal Legion framework stubs — lets the gem load and tests run without
# the full legionio runtime being installed.
# ---------------------------------------------------------------------------

# Legion::Extensions namespace + stub Core module
module Legion
  module Extensions
    module Core; end
  end
end

# Settings stub — returns a nested hash for the outlook namespace.
# Tests can override individual values via the OUTLOOK_SETTINGS constant.
module Legion
  module Settings
    DEFAULTS = {
      outlook: {
        auth:   { qualifier: :delegated },
        ingest: { enabled: false, store_traces: false },
        client: { retry_count: 3, retry_wait: 0.5,
                  throttle_threshold: 10, throttle_window: 60 }
      }
    }.freeze

    class << self
      def [](key)
        store[key]
      end

      # Allow tests to override a top-level namespace.
      def stub!(namespace, value)
        @store = store.merge(namespace => value)
      end

      def reset!
        @store = nil
      end

      private

      def store
        @store || DEFAULTS
      end
    end
  end
end

# Logging stub — no-ops; tests can spy if needed.
module Legion
  module Logging
    def self.debug(msg); end
    def self.info(msg);  end
    def self.warn(msg);  end
    def self.error(msg); end
  end
end

# lex-identity-entra stub — token manager
module Legion
  module Extensions
    module IdentityEntra
      module Helpers
        module TokenManager
          def self.load_token(qualifier)
            "stub_token_for_#{qualifier}"
          end
        end
      end
    end
  end
end

# ---------------------------------------------------------------------------
# Now load the gem itself (all requires flow from here).
# ---------------------------------------------------------------------------
require 'faraday'
require_relative '../lib/legion/extensions/outlook'

RSpec.configure do |config|
  config.expect_with :rspec do |expectations|
    expectations.include_chain_clauses_in_custom_matcher_descriptions = true
  end

  config.mock_with :rspec do |mocks|
    mocks.verify_partial_doubles = true
  end

  config.shared_context_metadata_behavior = :apply_to_host_groups
  config.filter_run_when_matching :focus
  config.warnings = true
  config.order = :random
  Kernel.srand config.seed

  config.after { Legion::Settings.reset! }
end
