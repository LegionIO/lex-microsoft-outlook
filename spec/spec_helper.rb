# frozen_string_literal: true

# ---------------------------------------------------------------------------
# Minimal Legion framework stubs — lets the gem load and tests run without the
# full LegionIO runtime installed. Mirrors the approach used by
# lex-microsoft_teams' spec_helper (legion-extensions is a core part of the
# LegionIO gem, not a standalone gem, so it is stubbed here).
# ---------------------------------------------------------------------------

require 'faraday'
require 'json'

# --- Logging -----------------------------------------------------------------
module Legion
  module Logging
    def self.debug(*); end
    def self.info(*); end
    def self.warn(*); end
    def self.error(*); end
  end
end

# --- Settings ----------------------------------------------------------------
# Emulates the scoped-settings hash a nested extension resolves to. Tests set
# the outlook section via OutlookSpec.settings=.
module OutlookSpec
  class << self
    attr_writer :settings # rubocop:disable ThreadSafety/ClassAndModuleAttributes

    def settings
      @settings ||= { auth: { qualifier: :delegated }, ingest: { enabled: false, store_traces: false } }
    end

    def reset!
      @settings = nil
    end
  end
end

# --- Extensions framework stubs ---------------------------------------------
module Legion
  module Extensions
    module Core; end

    module Definitions
      def definition(method_name, **opts)
        @_definitions ||= {}
        @_definitions[method_name.to_sym] = opts
      end

      def definitions
        @_definitions || {}
      end
    end

    module Helpers
      # Provides the scoped `settings`, `log`, and cache stubs every runner /
      # helper expects from the real Helpers::Lex mixin.
      module Lex
        def settings
          OutlookSpec.settings
        end

        def log
          Legion::Logging
        end

        def handle_exception(_error, **opts); end

        def cache_connected?
          false
        end
      end
    end

    module Actors
      class Every
        include Legion::Extensions::Helpers::Lex

        def initialize(**); end
      end
    end
  end
end

# Give every module a no-op `definition` so top-level DSL calls resolve even
# before a module extends Definitions (matches teams' spec_helper).
Module.include(Legion::Extensions::Definitions)

# --- lex-identity-entra TokenManager stub -----------------------------------
module Legion
  module Extensions
    module Identity
      module Entra
        module Helpers
          module TokenManager
            class << self
              attr_accessor :stubbed_tokens, :stubbed_authenticated # rubocop:disable ThreadSafety/ClassAndModuleAttributes

              def load_token(qualifier)
                (stubbed_tokens || {}).fetch(qualifier, "stub_token_for_#{qualifier}")
              end

              def authenticated?(qualifier)
                store = stubbed_authenticated
                return true if store.nil?

                store.fetch(qualifier, false)
              end

              def reset!
                @stubbed_tokens = nil
                @stubbed_authenticated = nil
              end
            end
          end
        end
      end
    end
  end
end

# ---------------------------------------------------------------------------
# Load the gem.
# ---------------------------------------------------------------------------
$LOAD_PATH.unshift(File.expand_path('../lib', __dir__))
require 'legion/extensions/microsoft/outlook'

RSpec.configure do |config|
  config.expect_with :rspec do |expectations|
    expectations.include_chain_clauses_in_custom_matcher_descriptions = true
  end
  config.mock_with :rspec do |mocks|
    mocks.verify_partial_doubles = true
  end
  config.shared_context_metadata_behavior = :apply_to_host_groups
  config.filter_run_when_matching :focus
  config.order = :random
  Kernel.srand config.seed

  config.after do
    OutlookSpec.reset!
    Legion::Extensions::Identity::Entra::Helpers::TokenManager.reset!
  end
end
